"""
India Automotives Warehouse Incentive Tracker — FastAPI Backend.

Reuses engine.py, db.py, and export_excel.py 100% with zero duplication.
Serves static/index.html at '/' and blazing-fast cached JSON APIs under '/api/*'.

Run with:
    python -m uvicorn server:app --host 127.0.0.1 --port 8000
"""

from __future__ import annotations

import io
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from contextlib import asynccontextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd
from fastapi import FastAPI, File, HTTPException, Query, UploadFile
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import db
from engine import (
    analyze_unmapped_items,
    build_stock_index,
    clean_num,
    clean_str,
    compute_all,
    compute_floor_lookup,
    find_matching_col,
    norm_key,
    parse_config,
    parse_raw,
)
from export_excel import (
    BINNER_SPLIT_COLS,
    DAY_FLOOR_COLS,
    FLOOR_POOL_COLS,
    NEAR_MISS_COLS,
    ROLE_MONTHLY_COLS,
    build_full_workbook,
    build_single_sheet_excel,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

# ---------------------------------------------------------------------------
# Thread-Safe In-Memory Cache (Huge facts: 30 min | Master: 5 min | Payloads)
# ---------------------------------------------------------------------------

_CACHE_LOCK = threading.Lock()
_CACHE: Dict[str, Any] = {
    "facts": None,
    "facts_ts": 0.0,
    "facts_ver": 0,
    "stock_index": None,
    "master": None,
    "master_ts": 0.0,
    "master_ver": 0,
    "counts": None,
    "counts_ts": 0.0,
    "payloads": {},  # (from_date, to_date, facts_ver, master_ver) -> dict
}

FACTS_TTL = 1800.0   # 30 minutes
MASTER_TTL = 300.0   # 5 minutes (all admin/config edits invalidate immediately)
COUNTS_TTL = 120.0   # 2 minutes


def _invalidate_all() -> None:
    with _CACHE_LOCK:
        _CACHE["facts"] = None
        _CACHE["facts_ts"] = 0.0
        _CACHE["facts_ver"] += 1
        _CACHE["stock_index"] = None
        _CACHE["master"] = None
        _CACHE["master_ts"] = 0.0
        _CACHE["master_ver"] += 1
        _CACHE["counts"] = None
        _CACHE["counts_ts"] = 0.0
        _CACHE["payloads"].clear()


def _invalidate_master() -> None:
    with _CACHE_LOCK:
        _CACHE["master"] = None
        _CACHE["master_ts"] = 0.0
        _CACHE["master_ver"] += 1
        _CACHE["payloads"].clear()


def _filter_active_bill_df(raw_df: pd.DataFrame, bill_df: pd.DataFrame) -> pd.DataFrame:
    """
    Pre-filter 100k+ row bill_data down to ONLY rows whose normalized doc_no
    exists in raw_data. Cuts every recalculation & unmapped scan by ~4x!
    """
    if raw_df.empty or bill_df.empty:
        return bill_df
    c_raw_bill = find_matching_col(list(raw_df.columns), ["bill_no", "BILL NO", "BILL NO."])
    c_doc = find_matching_col(list(bill_df.columns), ["doc_no", "DOC NO.", "DOC NO", "DOCUMENT NUM", "BILL NO"])
    if not c_raw_bill or not c_doc:
        return bill_df

    raw_bills = {norm_key(v) for v in raw_df[c_raw_bill].tolist() if v is not None}
    raw_bills.discard("")
    if not raw_bills:
        return bill_df.iloc[0:0]

    docs = bill_df[c_doc].tolist()
    key_cache: Dict[Any, str] = {}
    keep_mask = []
    for dv in docs:
        if dv is None:
            keep_mask.append(False)
            continue
        k = key_cache.get(dv)
        if k is None:
            k = norm_key(dv)
            key_cache[dv] = k
        keep_mask.append(k in raw_bills)
    return bill_df.loc[keep_mask].reset_index(drop=True)


def _get_facts(force: bool = False) -> Dict[str, Any]:
    now = time.time()
    with _CACHE_LOCK:
        if not force and _CACHE["facts"] is not None and (now - _CACHE["facts_ts"]) < FACTS_TTL:
            return _CACHE["facts"]

    db.get_client()
    # Fetch raw_data, stock_transfer, stock_data first (small), and bill_data alongside
    with ThreadPoolExecutor(max_workers=4) as pool:
        f_raw = pool.submit(db.fetch_dataframe, "raw_data", 1000, True)
        f_bill = pool.submit(db.fetch_dataframe, "bill_data", 1000, True)
        f_trf = pool.submit(db.fetch_dataframe, "stock_transfer", 1000, True)
        f_stk = pool.submit(db.fetch_dataframe, "stock_data", 1000, True)
        raw_df = f_raw.result()
        bill_df = f_bill.result()
        transfer_df = f_trf.result()
        stock_df = f_stk.result()

    # Pre-index stock & pre-filter bill_data ONCE per load!
    active_bill_df = _filter_active_bill_df(raw_df, bill_df)
    stock_idx = build_stock_index(stock_df)

    facts = {
        "raw_df": raw_df,
        "bill_df": active_bill_df,
        "transfer_df": transfer_df,
        "stock_df": stock_df,
    }

    with _CACHE_LOCK:
        _CACHE["facts"] = facts
        _CACHE["facts_ts"] = time.time()
        _CACHE["facts_ver"] += 1
        _CACHE["stock_index"] = stock_idx
        _CACHE["counts"] = {
            "raw_data": int(len(raw_df)),
            "bill_data": int(len(bill_df)),
            "stock_transfer": int(len(transfer_df)),
            "stock_data": int(len(stock_df)),
        }
        _CACHE["counts_ts"] = time.time()
        _CACHE["payloads"].clear()
    return facts


def _get_stock_index() -> Dict[str, str]:
    with _CACHE_LOCK:
        if _CACHE["stock_index"] is not None:
            return _CACHE["stock_index"]
    facts = _get_facts()
    with _CACHE_LOCK:
        if _CACHE["stock_index"] is None:
            _CACHE["stock_index"] = build_stock_index(facts["stock_df"])
        return _CACHE["stock_index"]


def _get_master(force: bool = False) -> Dict[str, Any]:
    now = time.time()
    with _CACHE_LOCK:
        if not force and _CACHE["master"] is not None and (now - _CACHE["master_ts"]) < MASTER_TTL:
            return _CACHE["master"]

    db.get_client()
    with ThreadPoolExecutor(max_workers=4) as pool:
        f_cfg = pool.submit(db.fetch_config)
        f_fc = pool.submit(db.fetch_floor_config)
        f_fm = pool.submit(db.fetch_floor_master)
        f_bw = pool.submit(db.fetch_binner_workforce)
        master = {
            "config_rows": f_cfg.result(),
            "floor_config": f_fc.result(),
            "floor_master": f_fm.result(),
            "binner_workforce": f_bw.result(),
        }
    with _CACHE_LOCK:
        _CACHE["master"] = master
        _CACHE["master_ts"] = time.time()
        _CACHE["master_ver"] += 1
        _CACHE["payloads"].clear()
    return master


def _get_counts() -> Dict[str, int]:
    now = time.time()
    with _CACHE_LOCK:
        if _CACHE["counts"] is not None and (now - _CACHE["counts_ts"]) < COUNTS_TTL:
            return _CACHE["counts"]
    counts = db.get_all_counts()
    with _CACHE_LOCK:
        _CACHE["counts"] = counts
        _CACHE["counts_ts"] = time.time()
    return counts


def _compute_payload(from_date: str = "", to_date: str = "", force: bool = False) -> Dict[str, Any]:
    t0 = time.perf_counter()
    facts = _get_facts(force=force)
    master = _get_master(force=force)

    with _CACHE_LOCK:
        cache_key = (from_date, to_date, _CACHE["facts_ver"], _CACHE["master_ver"])
        if not force and cache_key in _CACHE["payloads"]:
            cached = dict(_CACHE["payloads"][cache_key])
            cached["loadMs"] = max(1, int((time.perf_counter() - t0) * 1000))
            return cached

    stock_idx = _get_stock_index()

    cfg = parse_config(master["config_rows"])
    parsed_rows, dq = parse_raw(
        facts["raw_df"],
        cfg,
        from_date=from_date or None,
        to_date=to_date or None,
    )
    floor_res = compute_floor_lookup(
        parsed_rows=parsed_rows,
        bill_input=facts["bill_df"],
        transfer_input=facts["transfer_df"],
        stock_input=facts["stock_df"],
        cfg=cfg,
        floor_config_rows=master["floor_config"],
        floor_master_rows=master["floor_master"],
        binner_rows=master["binner_workforce"],
        stock_index=stock_idx,
    )
    results = compute_all(parsed_rows, floor_res, cfg)
    unmapped = analyze_unmapped_items(
        parsed_rows=parsed_rows,
        bill_input=facts["bill_df"],
        transfer_input=facts["transfer_df"],
        stock_input=facts["stock_df"],
        cfg=cfg,
        floor_config_rows=master["floor_config"],
        floor_master_rows=master["floor_master"],
        stock_index=stock_idx,
    )
    counts = _get_counts()

    dates = sorted(dt["date"] for dt in results["daily_totals"])
    date_min = dates[0] if dates else ""
    date_max = dates[-1] if dates else ""

    elapsed_ms = int((time.perf_counter() - t0) * 1000)

    payload = {
        "empty": bool(facts["raw_df"].empty),
        "loadMs": elapsed_ms,
        "dateRange": {"from": date_min, "to": date_max},
        "cfg": cfg,
        "dq": dq,
        "kpis": results["kpis"],
        "dailyTotals": results["daily_totals"],
        "monthlyRows": results["monthly_rows"],
        "dailyRows": results["daily_rows"],
        "nearMiss": results["near_miss"],
        "dayFloorStatus": results["day_floor_status"],
        "floorPoolSummary": results["floor_pool_summary"],
        "binnerSplitSummary": results["binner_split_summary"],
        "lookupStats": results["lookup_stats"],
        "unmapped": unmapped,
        "availableMonths": results["available_months"],
        "availableFloors": results["available_floors"],
        "counts": {
            "raw_data": counts.get("raw_data", 0),
            "bill_data": counts.get("bill_data", 0),
            "stock_transfer": counts.get("stock_transfer", 0),
            "stock_data": counts.get("stock_data", 0),
        },
        "floorMaster": master["floor_master"],
        "floorShares": master["floor_config"],
        "binnerWorkforce": master["binner_workforce"],
    }

    with _CACHE_LOCK:
        if len(_CACHE["payloads"]) > 16:
            _CACHE["payloads"].clear()
        _CACHE["payloads"][cache_key] = payload
    return payload


def _warm_cache_bg() -> None:
    try:
        if db.is_configured():
            _compute_payload()
    except Exception:
        pass


@asynccontextmanager
async def lifespan(_app: FastAPI):
    threading.Thread(target=_warm_cache_bg, daemon=True).start()
    yield


app = FastAPI(
    title="India Automotives — Warehouse Incentive Tracker API",
    version="2.0.0",
    lifespan=lifespan,
)
app.add_middleware(GZipMiddleware, minimum_size=1024)


def _apply_api_filters(
    payload: Dict[str, Any],
    month: str = "",
    role: str = "",
    floor: str = "",
    status: str = "",
    q: str = "",
) -> Dict[str, Any]:
    ql = q.strip().lower()

    def _floor_ok(rf: str) -> bool:
        if not floor:
            return True
        if not rf:
            return False
        return floor.lower() in {x.strip().lower() for x in str(rf).split(",") if x.strip()}

    def _stat_ok(elig: bool) -> bool:
        if not status:
            return True
        return elig if status == "Eligible" else not elig

    f_monthly = [
        r for r in payload["monthlyRows"]
        if (not month or r["month"] == month)
        and (not role or r["role"] == role)
        and _floor_ok(r.get("floor", ""))
        and _stat_ok(bool(r.get("eligible")))
        and (not ql or ql in str(r.get("name", "")).lower())
    ]
    f_daily = [
        r for r in payload["dailyRows"]
        if (not month or r["month"] == month)
        and (not role or r["role"] == role)
        and _floor_ok(r.get("floor", ""))
        and _stat_ok(bool(r.get("eligible")))
        and (not ql or ql in str(r.get("name", "")).lower())
    ]
    f_near = [
        r for r in payload["nearMiss"]
        if (not month or r["month"] == month)
        and (not role or role == "Picker")
        and _floor_ok(r.get("floor", ""))
        and (not ql or ql in str(r.get("name", "")).lower())
    ]
    f_df_status = [
        r for r in payload["dayFloorStatus"]
        if (not month or r["month"] == month)
        and _floor_ok(r.get("floor", ""))
        and (not status or (r.get("floor_ok") if status == "Eligible" else not r.get("floor_ok")))
    ]
    f_binner_sum = [
        r for r in payload["binnerSplitSummary"]
        if (not month or r["month"] == month)
        and _floor_ok(r.get("floor", ""))
        and (not ql or ql in str(r.get("binner_name", "")).lower())
        and (not status or ((r.get("status") == "Eligible") if status == "Eligible" else (r.get("status") != "Eligible")))
    ]

    role_by_day: Dict[str, Dict[str, int]] = {}
    for dr in f_daily:
        d = dr["date"]
        if d not in role_by_day:
            role_by_day[d] = {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
        role_by_day[d][dr["role"]] += dr["incentive"]

    f_dt = []
    for dt in payload["dailyTotals"]:
        if month and dt["month"] != month:
            continue
        rd = role_by_day.get(dt["date"], {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0})
        f_dt.append({
            **dt,
            "picker_inr": rd["Picker"],
            "checker_inr": rd["Checker"],
            "helper_inr": rd["Helper"],
            "binner_inr": rd["Binner"],
            "total_inr": sum(rd.values()),
        })

    pools = {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
    names = {"Picker": set(), "Checker": set(), "Helper": set(), "Binner": set()}
    for mr in f_monthly:
        pools[mr["role"]] += mr["incentive"]
        names[mr["role"]].add(mr["name"])

    wms_pick = sum(d["wms_pick"] for d in f_dt)
    wms_billed = sum(d["wms_billed"] for d in f_dt)
    f_kpis = {
        "total_pool": sum(pools.values()),
        "picker_pool": pools["Picker"],
        "checker_pool": pools["Checker"],
        "helper_pool": pools["Helper"],
        "binner_pool": pools["Binner"],
        "wms_pick": wms_pick,
        "wms_billed": wms_billed,
        "ff_ratio": (wms_billed / wms_pick) if wms_pick > 0 else 0.0,
        "working_days": len(f_dt),
        "role_counts": {k: len(v) for k, v in names.items()},
    }

    return {
        "kpis": f_kpis,
        "daily_totals": f_dt,
        "monthly_rows": f_monthly,
        "daily_rows": f_daily,
        "near_miss": f_near,
        "day_floor_status": f_df_status,
        "floor_pool_summary": [r for r in payload["floorPoolSummary"] if _floor_ok(r.get("floor", ""))],
        "binner_split_summary": f_binner_sum,
    }


# ---------------------------------------------------------------------------
# Request Models
# ---------------------------------------------------------------------------

class PrefixMapReq(BaseModel):
    prefix: str
    floor: str


class BinFixItem(BaseModel):
    part_no: str
    bin_location: str


class BinnerItem(BaseModel):
    id: Optional[int] = None
    floor: str
    binner_name: str
    notes: str = ""


# ---------------------------------------------------------------------------
# Routes: Frontend & Health
# ---------------------------------------------------------------------------

@app.get("/")
def serve_index():
    idx = STATIC_DIR / "index.html"
    if not idx.exists():
        raise HTTPException(status_code=404, detail="static/index.html not found")
    return FileResponse(str(idx))


@app.get("/healthz")
def healthz():
    with _CACHE_LOCK:
        warmed = _CACHE["facts"] is not None
    return {"ok": True, "warmed": warmed}


@app.get("/api/health")
def api_health():
    ok, msg = db.check_connection()
    return {"ok": ok, "message": msg, "configured": db.is_configured()}


# ---------------------------------------------------------------------------
# Routes: Data & Refresh
# ---------------------------------------------------------------------------

@app.get("/api/data")
def api_data(
    from_date: str = Query(default=""),
    to_date: str = Query(default=""),
):
    if not db.is_configured():
        raise HTTPException(status_code=503, detail="Supabase credentials not configured in .env")
    try:
        return JSONResponse(_compute_payload(from_date=from_date, to_date=to_date, force=False))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/refresh")
def api_refresh(
    from_date: str = Query(default=""),
    to_date: str = Query(default=""),
):
    _invalidate_all()
    try:
        return JSONResponse(_compute_payload(from_date=from_date, to_date=to_date, force=True))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: Excel Exports (Single Sheet or Full 9-Sheet Workbook)
# ---------------------------------------------------------------------------

@app.get("/api/export")
def api_export(
    from_date: str = Query(default=""),
    to_date: str = Query(default=""),
    month: str = Query(default=""),
    role: str = Query(default=""),
    floor: str = Query(default=""),
    status: str = Query(default=""),
    q: str = Query(default=""),
    sheet: str = Query(default="all"),
):
    try:
        payload = _compute_payload(from_date=from_date, to_date=to_date)
        flt = _apply_api_filters(payload, month=month, role=role, floor=floor, status=status, q=q)

        if month:
            p_label = f"Month {month}"
        elif from_date and to_date:
            p_label = f"{from_date} to {to_date}"
        elif from_date:
            p_label = f"From {from_date}"
        elif to_date:
            p_label = f"Up to {to_date}"
        else:
            p_label = "All Dates"

        if sheet == "all":
            xlsx_bytes = build_full_workbook(
                period_label=p_label,
                kpis=flt["kpis"],
                daily_totals=flt["daily_totals"],
                monthly_rows=flt["monthly_rows"],
                near_miss=flt["near_miss"],
                day_floor_status=flt["day_floor_status"],
                floor_pool_summary=flt["floor_pool_summary"],
                binner_split_summary=flt["binner_split_summary"],
                cfg=payload["cfg"],
            )
            fname = f"IA_Incentive_Report_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet in ("Picker", "Checker", "Helper", "Binner"):
            rows = [r for r in flt["monthly_rows"] if r["role"] == sheet]
            xlsx_bytes = build_single_sheet_excel(
                sheet_name=f"{sheet}s",
                title=f"{sheet.upper()}S — MONTHLY INCENTIVE PAYOUT",
                period_label=p_label,
                col_specs=ROLE_MONTHLY_COLS,
                rows=rows,
            )
            fname = f"IA_{sheet}s_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "near":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Near Miss",
                title="NEAR-MISS COACHING LIST (TOP 40 PICKERS)",
                period_label=p_label,
                col_specs=NEAR_MISS_COLS,
                rows=flt["near_miss"],
                skip_subtotal_keys=("gap_ff_pct",),
            )
            fname = f"IA_Near_Miss_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "floor_days":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Day & Floor Status",
                title="DAY-WISE & FLOOR-WISE POOL STATUS",
                period_label=p_label,
                col_specs=DAY_FLOOR_COLS,
                rows=flt["day_floor_status"],
                skip_subtotal_keys=("rate", "min_qty", "binners_count", "wms_pick", "wms_billed"),
            )
            fname = f"IA_Day_Floor_Status_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "floor_pool":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Floor Pool",
                title="FLOOR-WISE POOL SUMMARY",
                period_label=p_label,
                col_specs=FLOOR_POOL_COLS,
                rows=flt["floor_pool_summary"],
                skip_subtotal_keys=("rate", "min_qty", "share_pct", "working_days", "elig_days"),
            )
            fname = f"IA_Floor_Pool_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "binner_split":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Binner Split",
                title="BINNER FLOOR-WISE EQUAL SPLIT SUMMARY",
                period_label=p_label,
                col_specs=BINNER_SPLIT_COLS,
                rows=flt["binner_split_summary"],
                skip_subtotal_keys=("days", "elig_days"),
            )
            fname = f"IA_Binner_Split_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "unmapped":
            um_cols = [
                ("Part No", "part_no", "text", 22),
                ("Issue", "issue", "text", 24),
                ("Bill Count", "bill_count", "int", 12),
                ("Total Qty", "qty", "int", 12),
                ("New Bin Location", "new_bin", "text", 18),
            ]
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Unmapped Parts",
                title="UNMAPPED PARTS — ASSIGN BIN LOCATIONS",
                period_label=p_label,
                col_specs=um_cols,
                rows=payload["unmapped"]["unmapped_parts"],
                skip_subtotal_keys=("bill_count",),
            )
            fname = f"IA_Unmapped_Parts_{datetime.now().strftime('%Y%m%d')}.xlsx"
        else:
            raise HTTPException(status_code=400, detail=f"Unknown export sheet: {sheet}")

        return Response(
            content=xlsx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: Config & Admin CRUD
# ---------------------------------------------------------------------------

@app.post("/api/config")
def api_save_config(updates: Dict[str, Any]):
    try:
        db.save_config(updates)
        _invalidate_master()
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/floor-master")
def api_save_floor_master(rows: List[Dict[str, Any]]):
    try:
        synced = db.save_floor_master_bulk(rows)
        _invalidate_master()
        return {"ok": True, "synced": synced}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/floor-shares")
def api_save_floor_shares(rows: List[Dict[str, Any]]):
    try:
        db.save_floor_config_bulk(rows)
        _invalidate_master()
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/binners")
def api_upsert_binner(item: BinnerItem):
    try:
        db.upsert_binner_workforce(
            floor=item.floor,
            binner_name=item.binner_name,
            notes=item.notes,
            row_id=item.id,
        )
        _invalidate_master()
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.delete("/api/binners/{row_id}")
def api_delete_binner(row_id: int):
    try:
        db.delete_binner_workforce(int(row_id))
        _invalidate_master()
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: Unmapped Parts & Prefix Fixer
# ---------------------------------------------------------------------------

@app.post("/api/unmapped/prefix")
def api_map_prefix(req: PrefixMapReq):
    try:
        synced = db.assign_prefix_to_floor(req.prefix, req.floor)
        _invalidate_master()
        return {"ok": True, "synced": synced}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/unmapped/bins")
def api_fix_bins(items: List[BinFixItem]):
    try:
        upd, ins = db.upsert_stock_bins_bulk([i.model_dump() for i in items])
        _invalidate_all()
        return {"ok": True, "updated": upd, "inserted": ins}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/unmapped/upload")
async def api_upload_bin_fixes(file: UploadFile = File(...)):
    try:
        content = await file.read()

        class _MemFile:
            def __init__(self, name: str, data: bytes):
                self.name = name
                self._data = data
            def getvalue(self) -> bytes:
                return self._data
            def read(self) -> bytes:
                return self._data

        df = db.read_uploaded_file(_MemFile(file.filename or "fix.xlsx", content))
        cols = list(df.columns)
        c_part = find_matching_col(cols, ["PART NO", "PART NO.", "PART NUM", "part_no", "part_num"])
        c_bin = find_matching_col(cols, ["NEW BIN LOCATION", "BIN LOCATION", "NEW BIN", "BIN", "bin_location", "new_bin"])
        if not c_part or not c_bin:
            raise ValueError(f"Could not detect Part No and Bin Location columns. Found: {cols}")

        updates = []
        for pv, bv in zip(df[c_part].tolist(), df[c_bin].tolist()):
            ps = clean_str(pv)
            bs = clean_str(bv).upper()
            if ps and bs:
                updates.append({"part_no": ps, "bin_location": bs})

        upd, ins = db.upsert_stock_bins_bulk(updates)
        _invalidate_all()
        return {"ok": True, "found": len(updates), "updated": upd, "inserted": ins}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: 4-File Chunked Bulk Uploader
# ---------------------------------------------------------------------------

class UploadChunkReq(BaseModel):
    headers: List[str]
    rows: List[List[Any]]
    is_first: bool = False
    is_last: bool = False


def _map_df_for_table(table_name: str, df: pd.DataFrame):
    warnings: List[str] = []
    if table_name == "raw_data":
        records, _matched, missing_req = db.map_raw_df(df)
        if missing_req:
            warnings.append(f"Missing required WMS columns: {', '.join(missing_req)}")
        if not records:
            raise ValueError("No valid WMS rows detected after mapping headers.")
    elif table_name in ("bill_data", "stock_transfer"):
        records, detected = db.map_bill_df(df)
        if not detected["doc_no"] or not detected["part_no"]:
            raise ValueError(f"Could not detect Doc No / Part No columns. Found: {detected}")
        if not detected["bill_qty"]:
            warnings.append("Qty column not found; defaulting qty to 1 per line.")
    else:
        records, detected = db.map_stock_df(df)
        if not detected["bin_location"] or (not detected["part_num"] and not detected["root_part_num"]):
            raise ValueError(f"Could not detect Part Num & Bin Location columns. Found: {detected}")
    return records, warnings


@app.post("/api/upload-chunk/{table_name}")
def api_upload_chunk(table_name: str, req: UploadChunkReq):
    """
    Fast, timeout-proof chunked upload endpoint.
    Browser parses Excel/CSV via SheetJS and streams 2,000-row JSON chunks here.
    Validates headers BEFORE clearing existing table rows on is_first=True.
    """
    if table_name not in ("raw_data", "bill_data", "stock_transfer", "stock_data"):
        raise HTTPException(status_code=400, detail=f"Invalid table name: {table_name}")
    try:
        df = pd.DataFrame(req.rows, columns=req.headers) if req.rows else pd.DataFrame(columns=req.headers)
        records, warnings = _map_df_for_table(table_name, df)

        if req.is_first:
            db.clear_table(table_name)

        inserted = db.insert_chunk(table_name, records)

        if req.is_last:
            _invalidate_all()

        return {
            "ok": True,
            "table": table_name,
            "inserted": inserted,
            "warnings": warnings,
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/upload/{table_name}")
async def api_upload_table(table_name: str, file: UploadFile = File(...)):
    if table_name not in ("raw_data", "bill_data", "stock_transfer", "stock_data"):
        raise HTTPException(status_code=400, detail=f"Invalid table name: {table_name}")
    try:
        content = await file.read()

        class _MemFile:
            def __init__(self, name: str, data: bytes):
                self.name = name
                self._data = data
            def getvalue(self) -> bytes:
                return self._data
            def read(self) -> bytes:
                return self._data

        df = db.read_uploaded_file(_MemFile(file.filename or "upload.xlsx", content))
        records, warnings = _map_df_for_table(table_name, df)

        inserted = db.replace_table(table_name, records, chunk_size=2000)
        _invalidate_all()
        return {"ok": True, "table": table_name, "inserted": inserted, "warnings": warnings}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
