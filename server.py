"""
India Automotives Warehouse Incentive Tracker — FastAPI Backend.

Reuses engine.py, db.py, and export_excel.py 100% with zero duplication.
Serves static/index.html at '/' and blazing-fast cached JSON APIs under '/api/*'.

Run with:
    python -m uvicorn server:app --host 127.0.0.1 --port 8000
"""

from __future__ import annotations

import base64
import gzip
import io
import json
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from contextlib import asynccontextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from fastapi import FastAPI, File, HTTPException, Query, Request, UploadFile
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
# Thread-Safe Per-Warehouse In-Memory Cache (Facts: 30m | Master: 5m | Payloads)
# ---------------------------------------------------------------------------

_CACHE_LOCK = threading.Lock()
_WH_LIST_CACHE: Dict[str, Any] = {"rows": None, "ts": 0.0}
_WH_CACHES: Dict[str, Dict[str, Any]] = {}

FACTS_TTL = 1800.0   # 30 minutes
MASTER_TTL = 300.0   # 5 minutes (all admin/config edits invalidate immediately)
COUNTS_TTL = 120.0   # 2 minutes
WH_LIST_TTL = 5.0    # 5 seconds (fresh across Vercel serverless instances!)


def _get_wh_bucket(wh: str) -> Dict[str, Any]:
    key = db.norm_warehouse_code(wh)
    bucket = _WH_CACHES.get(key)
    if bucket is None:
        bucket = {
            "facts": None,
            "facts_ts": 0.0,
            "facts_ver": 0,
            "stock_index": None,
            "master": None,
            "master_ts": 0.0,
            "master_ver": 0,
            "counts": None,
            "counts_ts": 0.0,
            "payloads": {},
            "bytes_cache": {},
            "snap_ts": 0.0,
        }
        _WH_CACHES[key] = bucket
    return bucket


def _invalidate_wh_list() -> None:
    with _CACHE_LOCK:
        _WH_LIST_CACHE["rows"] = None
        _WH_LIST_CACHE["ts"] = 0.0
        for c in _WH_CACHES.values():
            c["bytes_cache"] = {}
            c["snap_ts"] = 0.0


def _invalidate_all(warehouse_code: Optional[str] = None, drop_snapshot: bool = True) -> None:
    with _CACHE_LOCK:
        targets = [db.norm_warehouse_code(warehouse_code)] if warehouse_code else list(_WH_CACHES.keys())
        for wh in targets:
            c = _get_wh_bucket(wh)
            c["facts"] = None
            c["facts_ts"] = 0.0
            c["facts_ver"] += 1
            c["stock_index"] = None
            c["master"] = None
            c["master_ts"] = 0.0
            c["master_ver"] += 1
            c["counts"] = None
            c["counts_ts"] = 0.0
            c["payloads"].clear()
            c["bytes_cache"] = {}
            c["snap_ts"] = 0.0
    if drop_snapshot:
        db.delete_snapshot(warehouse_code)


def _invalidate_master(warehouse_code: str, drop_snapshot: bool = True) -> None:
    with _CACHE_LOCK:
        c = _get_wh_bucket(warehouse_code)
        c["master"] = None
        c["master_ts"] = 0.0
        c["master_ver"] += 1
        c["payloads"].clear()
        c["bytes_cache"] = {}
        c["snap_ts"] = 0.0
    if drop_snapshot:
        db.delete_snapshot(warehouse_code)


def _build_bytes_entry(payload: Dict[str, Any]) -> Tuple[bytes, bytes]:
    raw_bytes = json.dumps(payload, separators=(",", ":"), default=str).encode("utf-8")
    gz_bytes = gzip.compress(raw_bytes, compresslevel=6)
    return raw_bytes, gz_bytes


def _save_snapshot_bg(wh: str, gz_bytes: bytes) -> None:
    try:
        b64 = base64.b64encode(gz_bytes).decode("ascii")
        db.write_snapshot(wh, b64)
    except Exception:
        pass


def _json_bytes_response(
    raw_bytes: bytes,
    gz_bytes: bytes,
    request: Optional[Request],
    cache_status: str,
    elapsed_ms: int,
) -> Response:
    accept_enc = (request.headers.get("accept-encoding", "") if request else "").lower()
    headers = {
        "X-Cache": cache_status,
        "X-Load-Ms": str(elapsed_ms),
        "Server-Timing": f"app;dur={elapsed_ms}",
        "Cache-Control": "private, no-store",
    }
    if "gzip" in accept_enc:
        headers["Content-Encoding"] = "gzip"
        return Response(content=gz_bytes, media_type="application/json", headers=headers)
    return Response(content=raw_bytes, media_type="application/json", headers=headers)


def _get_warehouses(force: bool = False) -> List[Dict[str, Any]]:
    now = time.time()
    with _CACHE_LOCK:
        if not force and _WH_LIST_CACHE["rows"] is not None and (now - _WH_LIST_CACHE["ts"]) < WH_LIST_TTL:
            return _WH_LIST_CACHE["rows"]
    try:
        rows = db.fetch_warehouses()
    except Exception:
        rows = [{"id": 1, "code": db.DEFAULT_WAREHOUSE, "name": "Main Warehouse", "location": "", "is_active": True, "notes": ""}]
    with _CACHE_LOCK:
        _WH_LIST_CACHE["rows"] = rows
        _WH_LIST_CACHE["ts"] = time.time()
    return rows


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


def _get_facts(warehouse_code: str = db.DEFAULT_WAREHOUSE, force: bool = False) -> Dict[str, Any]:
    wh = db.norm_warehouse_code(warehouse_code)
    now = time.time()
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        if not force and c["facts"] is not None and (now - c["facts_ts"]) < FACTS_TTL:
            return c["facts"]

    db.get_client()
    with ThreadPoolExecutor(max_workers=4) as pool:
        f_raw = pool.submit(db.fetch_dataframe, "raw_data", 1000, True, wh)
        f_bill = pool.submit(db.fetch_dataframe, "bill_data", 1000, True, wh)
        f_trf = pool.submit(db.fetch_dataframe, "stock_transfer", 1000, True, wh)
        f_stk = pool.submit(db.fetch_dataframe, "stock_data", 1000, True, wh)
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
        c = _get_wh_bucket(wh)
        c["facts"] = facts
        c["facts_ts"] = time.time()
        c["facts_ver"] += 1
        c["stock_index"] = stock_idx
        c["counts"] = {
            "raw_data": int(len(raw_df)),
            "bill_data": int(len(bill_df)),
            "stock_transfer": int(len(transfer_df)),
            "stock_data": int(len(stock_df)),
        }
        c["counts_ts"] = time.time()
        c["payloads"].clear()
    return facts


def _get_stock_index(warehouse_code: str = db.DEFAULT_WAREHOUSE) -> Dict[str, str]:
    wh = db.norm_warehouse_code(warehouse_code)
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        if c["stock_index"] is not None:
            return c["stock_index"]
    facts = _get_facts(wh)
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        if c["stock_index"] is None:
            c["stock_index"] = build_stock_index(facts["stock_df"])
        return c["stock_index"]


def _get_master(warehouse_code: str = db.DEFAULT_WAREHOUSE, force: bool = False) -> Dict[str, Any]:
    wh = db.norm_warehouse_code(warehouse_code)
    now = time.time()
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        if not force and c["master"] is not None and (now - c["master_ts"]) < MASTER_TTL:
            return c["master"]

    db.get_client()
    with ThreadPoolExecutor(max_workers=4) as pool:
        f_cfg = pool.submit(db.fetch_config, wh)
        f_fc = pool.submit(db.fetch_floor_config, wh)
        f_fm = pool.submit(db.fetch_floor_master, wh)
        f_bw = pool.submit(db.fetch_binner_workforce, wh)
        master = {
            "config_rows": f_cfg.result(),
            "floor_config": f_fc.result(),
            "floor_master": f_fm.result(),
            "binner_workforce": f_bw.result(),
        }
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        c["master"] = master
        c["master_ts"] = time.time()
        c["master_ver"] += 1
        c["payloads"].clear()
    return master


def _get_counts(warehouse_code: str = db.DEFAULT_WAREHOUSE) -> Dict[str, int]:
    wh = db.norm_warehouse_code(warehouse_code)
    now = time.time()
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        if c["counts"] is not None and (now - c["counts_ts"]) < COUNTS_TTL:
            return c["counts"]
    counts = db.get_all_counts(wh)
    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        c["counts"] = counts
        c["counts_ts"] = time.time()
    return counts


ALL_WH_CODE = "ALL"


def _is_all_wh(code: Optional[str]) -> bool:
    return str(code or "").strip().upper() == ALL_WH_CODE


def _require_specific_wh(code: Optional[str]) -> str:
    if _is_all_wh(code):
        raise HTTPException(
            status_code=400,
            detail="Please select a specific warehouse (cannot modify data in ALL cumulative view).",
        )
    return db.norm_warehouse_code(code)


def _compute_all_warehouses_payload(
    from_date: str = "",
    to_date: str = "",
    force: bool = False,
) -> Tuple[Dict[str, Any], bytes, bytes, str, int]:
    """
    Compute cumulative executive view across ALL registered warehouses in parallel.
    Each warehouse is calculated with its own rules/floors/binners, then merged accurately.
    """
    t0 = time.perf_counter()
    warehouses = _get_warehouses(force=force)
    active_whs = [w for w in warehouses if w.get("is_active", True) is not False] or warehouses
    if not active_whs:
        active_whs = [{"code": db.DEFAULT_WAREHOUSE, "name": "Main Warehouse", "location": "", "is_active": True, "notes": ""}]

    # Fetch/compute each warehouse in parallel (uses each warehouse's L1/L2 cache!)
    wh_payloads: List[Tuple[Dict[str, Any], Dict[str, Any], str]] = []
    with ThreadPoolExecutor(max_workers=min(8, len(active_whs))) as pool:
        futs = {
            pool.submit(_compute_payload_fast, w["code"], from_date, to_date, force): w
            for w in active_whs
        }
        ordered_map: Dict[str, Tuple[Dict[str, Any], Dict[str, Any], str]] = {}
        for fut, w in futs.items():
            p, _rb, _gb, st, _ms = fut.result()
            ordered_map[w["code"]] = (w, p, st)
        for w in active_whs:
            wh_payloads.append(ordered_map[w["code"]])

    # Aggregate daily totals by date
    dt_map: Dict[str, Dict[str, Any]] = {}
    monthly_rows: List[Dict[str, Any]] = []
    daily_rows: List[Dict[str, Any]] = []
    near_miss: List[Dict[str, Any]] = []
    day_floor_status: List[Dict[str, Any]] = []
    floor_pool_summary: List[Dict[str, Any]] = []
    binner_split_summary: List[Dict[str, Any]] = []
    floor_master_all: List[Dict[str, Any]] = []
    floor_shares_all: List[Dict[str, Any]] = []
    binner_wf_all: List[Dict[str, Any]] = []
    warehouse_breakdown: List[Dict[str, Any]] = []

    um_parts: List[Dict[str, Any]] = []
    um_prefixes: List[Dict[str, Any]] = []
    um_summary = {
        "unmapped_qty": 0,
        "unmapped_parts_count": 0,
        "unconfigured_qty": 0,
        "unconfigured_prefixes_count": 0,
        "total_recoverable_qty": 0,
    }
    lookup_stats = {
        "total_wms_bills": 0,
        "matched_bills": 0,
        "unmatched_bills": 0,
        "stock_keys_loaded": 0,
        "unmapped_qty": 0,
        "unmapped_parts_count": 0,
        "other_floor_qty": {},
    }
    counts = {"raw_data": 0, "bill_data": 0, "stock_transfer": 0, "stock_data": 0}
    pools = {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
    role_names: Dict[str, set] = {"Picker": set(), "Checker": set(), "Helper": set(), "Binner": set()}
    months_set = set()
    floors_set = set()
    any_data = False
    base_cfg = None
    dq_sum = {
        "raw_rows": 0,
        "blank_skipped": 0,
        "dup_removed": 0,
        "bad_date": 0,
        "out_of_range": 0,
        "missing_cols": [],
        "cancelled": 0,
        "assigned": 0,
    }

    for w, p, _st in wh_payloads:
        wc = w["code"]
        wn = w["name"]
        if base_cfg is None:
            base_cfg = p.get("cfg", {})
        if not p.get("empty"):
            any_data = True

        pk = p.get("kpis", {})
        pools["Picker"] += int(pk.get("picker_pool", 0) or 0)
        pools["Checker"] += int(pk.get("checker_pool", 0) or 0)
        pools["Helper"] += int(pk.get("helper_pool", 0) or 0)
        pools["Binner"] += int(pk.get("binner_pool", 0) or 0)

        warehouse_breakdown.append({
            "code": wc,
            "name": wn,
            "location": w.get("location", ""),
            "empty": bool(p.get("empty")),
            "working_days": int(pk.get("working_days", 0) or 0),
            "wms_pick": pk.get("wms_pick", 0) or 0,
            "wms_billed": pk.get("wms_billed", 0) or 0,
            "ff_ratio": pk.get("ff_ratio", 0.0) or 0.0,
            "total_pool": int(pk.get("total_pool", 0) or 0),
            "picker_pool": int(pk.get("picker_pool", 0) or 0),
            "checker_pool": int(pk.get("checker_pool", 0) or 0),
            "helper_pool": int(pk.get("helper_pool", 0) or 0),
            "binner_pool": int(pk.get("binner_pool", 0) or 0),
            "role_counts": pk.get("role_counts", {}),
        })

        for d in p.get("dailyTotals", []):
            dk = d["date"]
            months_set.add(d.get("month") or dk[:7])
            acc = dt_map.get(dk)
            if acc is None:
                acc = {"date": dk, "month": d.get("month") or dk[:7], "wms_pick": 0, "wms_billed": 0, "orders": 0}
                dt_map[dk] = acc
            acc["wms_pick"] += d.get("wms_pick", 0) or 0
            acc["wms_billed"] += d.get("wms_billed", 0) or 0
            acc["orders"] += d.get("orders", 0) or 0

        for r in p.get("monthlyRows", []):
            rc = dict(r)
            rc["warehouse"] = wc
            rc["warehouse_name"] = wn
            # Tag floor so Floor filter & modal stay warehouse-accurate
            if rc.get("floor"):
                rc["floor"] = f"{rc['floor']} ({wc})"
            monthly_rows.append(rc)
            if rc.get("role") in role_names and rc.get("name"):
                role_names[rc["role"]].add(f"{rc['name']}||{wc}")
            if rc.get("month"):
                months_set.add(rc["month"])

        for r in p.get("dailyRows", []):
            rc = dict(r)
            rc["warehouse"] = wc
            if rc.get("floor"):
                rc["floor"] = f"{rc['floor']} ({wc})"
            daily_rows.append(rc)

        for r in p.get("nearMiss", []):
            rc = dict(r)
            rc["warehouse"] = wc
            if rc.get("floor"):
                rc["floor"] = f"{rc['floor']} ({wc})"
            near_miss.append(rc)

        for r in p.get("dayFloorStatus", []):
            rc = dict(r)
            rc["warehouse"] = wc
            rc["floor"] = f"{rc.get('floor', '')} ({wc})"
            floors_set.add(rc["floor"])
            day_floor_status.append(rc)

        for r in p.get("floorPoolSummary", []):
            rc = dict(r)
            rc["warehouse"] = wc
            rc["floor"] = f"{rc.get('floor', '')} ({wc})"
            floors_set.add(rc["floor"])
            floor_pool_summary.append(rc)

        for r in p.get("binnerSplitSummary", []):
            rc = dict(r)
            rc["warehouse"] = wc
            rc["floor"] = f"{rc.get('floor', '')} ({wc})"
            binner_split_summary.append(rc)

        for fm in p.get("floorMaster", []):
            fmc = dict(fm)
            fmc["floor"] = f"{fmc.get('floor', '')} ({wc})"
            floor_master_all.append(fmc)

        for fs in p.get("floorShares", []):
            fsc = dict(fs)
            fsc["floor"] = f"{fsc.get('floor', '')} ({wc})"
            floor_shares_all.append(fsc)

        for bw in p.get("binnerWorkforce", []):
            bwc = dict(bw)
            bwc["floor"] = f"{bwc.get('floor', '')} ({wc})"
            binner_wf_all.append(bwc)

        pc = p.get("counts", {})
        for k in counts:
            counts[k] += int(pc.get(k, 0) or 0)

        pdq = p.get("dq", {})
        for k in ("raw_rows", "blank_skipped", "dup_removed", "bad_date", "out_of_range", "cancelled", "assigned"):
            dq_sum[k] += int(pdq.get(k, 0) or 0)

        pls = p.get("lookupStats", {})
        for k in ("total_wms_bills", "matched_bills", "unmatched_bills", "stock_keys_loaded", "unmapped_qty", "unmapped_parts_count"):
            lookup_stats[k] += int(pls.get(k, 0) or 0)
        for ok, ov in (pls.get("other_floor_qty") or {}).items():
            key = f"{ok} ({wc})"
            lookup_stats["other_floor_qty"][key] = lookup_stats["other_floor_qty"].get(key, 0) + ov

        pum = p.get("unmapped") or {}
        pus = pum.get("summary") or {}
        for k in um_summary:
            um_summary[k] += int(pus.get(k, 0) or 0)
        for pt in pum.get("unmapped_parts") or []:
            ptc = dict(pt)
            ptc["part_no"] = f"{pt.get('part_no', '')} [{wc}]"
            um_parts.append(ptc)
        for pf in pum.get("unconfigured_prefixes") or []:
            pfc = dict(pf)
            pfc["prefix"] = f"{pf.get('prefix', '')} [{wc}]"
            um_prefixes.append(pfc)

    daily_totals = sorted(dt_map.values(), key=lambda x: x["date"])
    total_pick = sum(d["wms_pick"] for d in daily_totals)
    total_billed = sum(d["wms_billed"] for d in daily_totals)
    for d in daily_totals:
        d["ff_ratio"] = (d["wms_billed"] / d["wms_pick"]) if d["wms_pick"] > 0 else 0.0

    # Recompute floor billing_share_pct across ALL warehouses
    tot_fb_all = sum(r.get("billed_qty", 0) or 0 for r in floor_pool_summary)
    for r in floor_pool_summary:
        r["billing_share_pct"] = round(((r.get("billed_qty", 0) or 0) / tot_fb_all) * 100.0, 1) if tot_fb_all > 0 else 0.0
    floor_pool_summary.sort(key=lambda x: (-(x.get("billed_qty", 0) or 0), -(x.get("pool_inr", 0) or 0)))

    near_miss.sort(key=lambda x: -(x.get("billed", 0) or 0))
    near_miss = near_miss[:40]
    um_parts.sort(key=lambda x: -(x.get("qty", 0) or 0))
    um_prefixes.sort(key=lambda x: -(x.get("qty", 0) or 0))

    dates = [d["date"] for d in daily_totals]
    elapsed_ms = max(1, int((time.perf_counter() - t0) * 1000))

    # Determine cache badge
    statuses = [st for _w, _p, st in wh_payloads]
    if all(s == "HIT-MEM" for s in statuses):
        cache_status = "HIT-MEM"
    elif all(s in ("HIT-MEM", "HIT-SNAP") for s in statuses):
        cache_status = "HIT-SNAP"
    else:
        cache_status = "MISS-COMPUTE"

    payload = {
        "warehouse": ALL_WH_CODE,
        "warehouses": warehouses,
        "warehouseBreakdown": warehouse_breakdown,
        "empty": not any_data,
        "loadMs": elapsed_ms,
        "dateRange": {"from": dates[0] if dates else "", "to": dates[-1] if dates else ""},
        "cfg": base_cfg or {},
        "dq": dq_sum,
        "kpis": {
            "total_pool": sum(pools.values()),
            "picker_pool": pools["Picker"],
            "checker_pool": pools["Checker"],
            "helper_pool": pools["Helper"],
            "binner_pool": pools["Binner"],
            "wms_pick": total_pick,
            "wms_billed": total_billed,
            "ff_ratio": (total_billed / total_pick) if total_pick > 0 else 0.0,
            "working_days": len(daily_totals),
            "role_counts": {k: len(v) for k, v in role_names.items()},
        },
        "dailyTotals": daily_totals,
        "monthlyRows": monthly_rows,
        "dailyRows": daily_rows,
        "nearMiss": near_miss,
        "dayFloorStatus": day_floor_status,
        "floorPoolSummary": floor_pool_summary,
        "binnerSplitSummary": binner_split_summary,
        "lookupStats": lookup_stats,
        "unmapped": {
            "unmapped_parts": um_parts[:500],
            "unconfigured_prefixes": um_prefixes,
            "summary": um_summary,
        },
        "availableMonths": sorted(months_set),
        "availableFloors": sorted(floors_set),
        "counts": counts,
        "floorMaster": floor_master_all,
        "floorShares": floor_shares_all,
        "binnerWorkforce": binner_wf_all,
    }
    raw_b, gz_b = _build_bytes_entry(payload)
    return payload, raw_b, gz_b, cache_status, elapsed_ms


def _compute_payload_fast(
    warehouse_code: str = db.DEFAULT_WAREHOUSE,
    from_date: str = "",
    to_date: str = "",
    force: bool = False,
) -> Tuple[Dict[str, Any], bytes, bytes, str, int]:
    """
    3-tier ultra-fast payload loader (also supports warehouse='ALL' cumulative view):
      L1: In-memory pre-compressed bytes cache (~0.5 ms)
      L2: Supabase portal_cache snapshot (~200 ms cold start even on Vercel!)
      L3: Full parallel fetch (warehouses + 4 facts + 4 master concurrently, ~1.8 s)
    """
    if _is_all_wh(warehouse_code):
        return _compute_all_warehouses_payload(from_date=from_date, to_date=to_date, force=force)
    t0 = time.perf_counter()
    wh = db.norm_warehouse_code(warehouse_code)
    is_full = (not from_date and not to_date)

    # --- L1: Ultra-fast in-memory cache check ---
    if not force:
        with _CACHE_LOCK:
            c = _get_wh_bucket(wh)
            mem_key = (from_date, to_date)
            # Check snapshot-loaded entry if full payload is fresh (within 5 min)
            if is_full and c["bytes_cache"].get(mem_key) and (time.time() - c["snap_ts"]) < MASTER_TTL:
                raw_b, gz_b = c["bytes_cache"][mem_key]
                payload = c["payloads"].get(mem_key)
                if payload is not None:
                    return payload, raw_b, gz_b, "HIT-MEM", max(1, int((time.perf_counter() - t0) * 1000))
            # Check computed entry for filtered date ranges
            comp_key = (from_date, to_date, c["facts_ver"], c["master_ver"])
            if c["facts"] is not None and c["master"] is not None and comp_key in c["bytes_cache"]:
                raw_b, gz_b = c["bytes_cache"][comp_key]
                payload = c["payloads"].get(comp_key)
                if payload is not None:
                    return payload, raw_b, gz_b, "HIT-MEM", max(1, int((time.perf_counter() - t0) * 1000))

    # --- L2: Pre-computed Supabase snapshot check (huge win for Vercel cold starts!) ---
    if not force and is_full:
        b64 = db.read_snapshot(wh)
        if b64:
            try:
                gz_b = base64.b64decode(b64)
                raw_b = gzip.decompress(gz_b)
                payload = json.loads(raw_b)
                warehouses = _get_warehouses(force=False)
                payload["warehouses"] = warehouses
                payload["warehouse"] = wh
                elapsed = max(1, int((time.perf_counter() - t0) * 1000))
                payload["loadMs"] = elapsed
                # Re-serialize only if warehouses list differs; otherwise serve original gz bytes
                raw_b, gz_b = _build_bytes_entry(payload)
                with _CACHE_LOCK:
                    c = _get_wh_bucket(wh)
                    c["payloads"][("", "")] = payload
                    c["bytes_cache"][("", "")] = (raw_b, gz_b)
                    c["snap_ts"] = time.time()
                return payload, raw_b, gz_b, "HIT-SNAP", elapsed
            except Exception:
                pass  # Fall through cleanly to L3 compute

    # --- L3: Full parallel cold fetch (warehouses + facts + master ALL concurrently!) ---
    db.get_client()
    with ThreadPoolExecutor(max_workers=3) as pool:
        f_wh = pool.submit(_get_warehouses, force)
        f_facts = pool.submit(_get_facts, wh, force)
        f_master = pool.submit(_get_master, wh, force)
        warehouses = f_wh.result()
        facts = f_facts.result()
        master = f_master.result()

    stock_idx = _get_stock_index(wh)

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
    counts = _get_counts(wh)

    dates = sorted(dt["date"] for dt in results["daily_totals"])
    date_min = dates[0] if dates else ""
    date_max = dates[-1] if dates else ""

    elapsed_ms = int((time.perf_counter() - t0) * 1000)

    payload = {
        "warehouse": wh,
        "warehouses": warehouses,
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

    raw_b, gz_b = _build_bytes_entry(payload)

    with _CACHE_LOCK:
        c = _get_wh_bucket(wh)
        comp_key = (from_date, to_date, c["facts_ver"], c["master_ver"])
        if len(c["payloads"]) > 12:
            c["payloads"].clear()
            c["bytes_cache"].clear()
        c["payloads"][comp_key] = payload
        c["bytes_cache"][comp_key] = (raw_b, gz_b)
        if is_full:
            c["payloads"][("", "")] = payload
            c["bytes_cache"][("", "")] = (raw_b, gz_b)
            c["snap_ts"] = time.time()

    # Persist pre-computed snapshot in background so cold starts take ~200ms!
    if is_full:
        threading.Thread(target=_save_snapshot_bg, args=(wh, gz_b), daemon=True).start()

    return payload, raw_b, gz_b, "MISS-COMPUTE", elapsed_ms


def _compute_payload(
    warehouse_code: str = db.DEFAULT_WAREHOUSE,
    from_date: str = "",
    to_date: str = "",
    force: bool = False,
) -> Dict[str, Any]:
    payload, _raw_b, _gz_b, _status, _ms = _compute_payload_fast(
        warehouse_code=warehouse_code,
        from_date=from_date,
        to_date=to_date,
        force=force,
    )
    return payload


def _warm_cache_bg() -> None:
    try:
        if db.is_configured():
            _compute_payload(db.DEFAULT_WAREHOUSE)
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

class WarehouseCreateReq(BaseModel):
    code: str
    name: str
    location: str = ""
    notes: str = ""


class WarehouseUpdateReq(BaseModel):
    name: str
    location: str = ""
    notes: str = ""
    is_active: bool = True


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
        warmed = any(c["facts"] is not None for c in _WH_CACHES.values())
    return {"ok": True, "warmed": warmed}


@app.get("/api/health")
def api_health():
    ok, msg = db.check_connection()
    return {"ok": ok, "message": msg, "configured": db.is_configured()}


# ---------------------------------------------------------------------------
# Routes: Multi-Warehouse Registry
# ---------------------------------------------------------------------------

@app.get("/api/warehouses")
def api_list_warehouses(force: bool = Query(default=False)):
    try:
        return JSONResponse(
            {"warehouses": _get_warehouses(force=force)},
            headers={"Cache-Control": "no-store"},
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/warehouses")
def api_create_warehouse(req: WarehouseCreateReq):
    try:
        created = db.create_warehouse(
            code=req.code,
            name=req.name,
            location=req.location,
            notes=req.notes,
        )
        _invalidate_wh_list()
        _invalidate_all(created.get("code"))
        return {"ok": True, "warehouse": created, "warehouses": _get_warehouses(force=True)}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.put("/api/warehouses/{code}")
def api_update_warehouse(code: str, req: WarehouseUpdateReq):
    try:
        updated = db.update_warehouse(
            code=code,
            name=req.name,
            location=req.location,
            notes=req.notes,
            is_active=req.is_active,
        )
        _invalidate_wh_list()
        return {"ok": True, "warehouse": updated, "warehouses": _get_warehouses(force=True)}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.delete("/api/warehouses/{code}")
def api_delete_warehouse(code: str):
    try:
        wh = db.norm_warehouse_code(code)
        db.delete_warehouse(wh)
        _invalidate_wh_list()
        with _CACHE_LOCK:
            _WH_CACHES.pop(wh, None)
        return {"ok": True, "warehouses": _get_warehouses(force=True)}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: Data & Refresh
# ---------------------------------------------------------------------------

@app.get("/api/data")
def api_data(
    request: Request,
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
    from_date: str = Query(default=""),
    to_date: str = Query(default=""),
):
    if not db.is_configured():
        raise HTTPException(status_code=503, detail="Supabase credentials not configured in .env")
    try:
        _payload, raw_b, gz_b, cache_status, elapsed_ms = _compute_payload_fast(
            warehouse_code=warehouse,
            from_date=from_date,
            to_date=to_date,
            force=False,
        )
        return _json_bytes_response(raw_b, gz_b, request, cache_status, elapsed_ms)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/api/refresh")
def api_refresh(
    request: Request,
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
    from_date: str = Query(default=""),
    to_date: str = Query(default=""),
):
    if _is_all_wh(warehouse):
        _invalidate_all(drop_snapshot=True)
        _invalidate_wh_list()
        wh_arg = ALL_WH_CODE
    else:
        wh_arg = db.norm_warehouse_code(warehouse)
        _invalidate_all(wh_arg, drop_snapshot=True)
        _invalidate_wh_list()
    try:
        _payload, raw_b, gz_b, cache_status, elapsed_ms = _compute_payload_fast(
            warehouse_code=wh_arg,
            from_date=from_date,
            to_date=to_date,
            force=True,
        )
        return _json_bytes_response(raw_b, gz_b, request, cache_status, elapsed_ms)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: Excel Exports (Single Sheet or Full 9-Sheet Workbook)
# ---------------------------------------------------------------------------

@app.get("/api/export")
def api_export(
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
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
        wh = ALL_WH_CODE if _is_all_wh(warehouse) else db.norm_warehouse_code(warehouse)
        payload = _compute_payload(warehouse_code=wh, from_date=from_date, to_date=to_date)
        flt = _apply_api_filters(payload, month=month, role=role, floor=floor, status=status, q=q)
        wh_name = "All Warehouses" if wh == ALL_WH_CODE else next((w["name"] for w in payload.get("warehouses", []) if w["code"] == wh), wh)

        if month:
            p_label = f"{wh_name} • Month {month}"
        elif from_date and to_date:
            p_label = f"{wh_name} • {from_date} to {to_date}"
        elif from_date:
            p_label = f"{wh_name} • From {from_date}"
        elif to_date:
            p_label = f"{wh_name} • Up to {to_date}"
        else:
            p_label = f"{wh_name} • All Dates"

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
            fname = f"IA_{wh}_Incentive_Report_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet in ("Picker", "Checker", "Helper", "Binner"):
            rows = [r for r in flt["monthly_rows"] if r["role"] == sheet]
            xlsx_bytes = build_single_sheet_excel(
                sheet_name=f"{sheet}s",
                title=f"{sheet.upper()}S — MONTHLY INCENTIVE PAYOUT",
                period_label=p_label,
                col_specs=ROLE_MONTHLY_COLS,
                rows=rows,
            )
            fname = f"IA_{wh}_{sheet}s_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "near":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Near Miss",
                title="NEAR-MISS COACHING LIST (TOP 40 PICKERS)",
                period_label=p_label,
                col_specs=NEAR_MISS_COLS,
                rows=flt["near_miss"],
                skip_subtotal_keys=("gap_ff_pct",),
            )
            fname = f"IA_{wh}_Near_Miss_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "floor_days":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Day & Floor Status",
                title="DAY-WISE & FLOOR-WISE POOL STATUS",
                period_label=p_label,
                col_specs=DAY_FLOOR_COLS,
                rows=flt["day_floor_status"],
                skip_subtotal_keys=("rate", "min_qty", "binners_count", "wms_pick", "wms_billed"),
            )
            fname = f"IA_{wh}_Day_Floor_Status_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "floor_pool":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Floor Pool",
                title="FLOOR-WISE POOL SUMMARY",
                period_label=p_label,
                col_specs=FLOOR_POOL_COLS,
                rows=flt["floor_pool_summary"],
                skip_subtotal_keys=("rate", "min_qty", "share_pct", "working_days", "elig_days"),
            )
            fname = f"IA_{wh}_Floor_Pool_{datetime.now().strftime('%Y%m%d')}.xlsx"
        elif sheet == "binner_split":
            xlsx_bytes = build_single_sheet_excel(
                sheet_name="Binner Split",
                title="BINNER FLOOR-WISE EQUAL SPLIT SUMMARY",
                period_label=p_label,
                col_specs=BINNER_SPLIT_COLS,
                rows=flt["binner_split_summary"],
                skip_subtotal_keys=("days", "elig_days"),
            )
            fname = f"IA_{wh}_Binner_Split_{datetime.now().strftime('%Y%m%d')}.xlsx"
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
            fname = f"IA_{wh}_Unmapped_Parts_{datetime.now().strftime('%Y%m%d')}.xlsx"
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
def api_save_config(
    updates: Dict[str, Any],
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        db.save_config(updates, warehouse_code=wh)
        _invalidate_master(wh)
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/floor-master")
def api_save_floor_master(
    rows: List[Dict[str, Any]],
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        synced = db.save_floor_master_bulk(rows, warehouse_code=wh)
        _invalidate_master(wh)
        return {"ok": True, "synced": synced}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/floor-shares")
def api_save_floor_shares(
    rows: List[Dict[str, Any]],
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        db.save_floor_config_bulk(rows, warehouse_code=wh)
        _invalidate_master(wh)
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/binners")
def api_upsert_binner(
    item: BinnerItem,
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        db.upsert_binner_workforce(
            floor=item.floor,
            binner_name=item.binner_name,
            notes=item.notes,
            row_id=item.id,
            warehouse_code=wh,
        )
        _invalidate_master(wh)
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.delete("/api/binners/{row_id}")
def api_delete_binner(
    row_id: int,
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        db.delete_binner_workforce(int(row_id), warehouse_code=wh)
        _invalidate_master(wh)
        return {"ok": True}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: Unmapped Parts & Prefix Fixer
# ---------------------------------------------------------------------------

@app.post("/api/unmapped/prefix")
def api_map_prefix(
    req: PrefixMapReq,
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        synced = db.assign_prefix_to_floor(req.prefix, req.floor, warehouse_code=wh)
        _invalidate_master(wh)
        return {"ok": True, "synced": synced}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/unmapped/bins")
def api_fix_bins(
    items: List[BinFixItem],
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
    try:
        upd, ins = db.upsert_stock_bins_bulk([i.model_dump() for i in items], warehouse_code=wh)
        _invalidate_all(wh)
        return {"ok": True, "updated": upd, "inserted": ins}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/unmapped/upload")
async def api_upload_bin_fixes(
    file: UploadFile = File(...),
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    wh = _require_specific_wh(warehouse)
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

        upd, ins = db.upsert_stock_bins_bulk(updates, warehouse_code=wh)
        _invalidate_all(wh)
        return {"ok": True, "found": len(updates), "updated": upd, "inserted": ins}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ---------------------------------------------------------------------------
# Routes: 4-File Chunked Bulk Uploader (per warehouse!)
# ---------------------------------------------------------------------------

class UploadChunkReq(BaseModel):
    headers: List[str]
    rows: List[List[Any]]
    is_first: bool = False
    is_last: bool = False
    warehouse: Optional[str] = None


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
def api_upload_chunk(
    table_name: str,
    req: UploadChunkReq,
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    """
    Fast, timeout-proof chunked upload endpoint scoped strictly to a warehouse.
    Validates headers BEFORE clearing existing warehouse rows on is_first=True.
    """
    if table_name not in ("raw_data", "bill_data", "stock_transfer", "stock_data"):
        raise HTTPException(status_code=400, detail=f"Invalid table name: {table_name}")
    wh = _require_specific_wh(req.warehouse or warehouse)
    try:
        df = pd.DataFrame(req.rows, columns=req.headers) if req.rows else pd.DataFrame(columns=req.headers)
        records, warnings = _map_df_for_table(table_name, df)

        if req.is_first:
            db.clear_table(table_name, warehouse_code=wh)

        inserted = db.insert_chunk(table_name, records, warehouse_code=wh)

        if req.is_last:
            _invalidate_all(wh)

        return {
            "ok": True,
            "warehouse": wh,
            "table": table_name,
            "inserted": inserted,
            "warnings": warnings,
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/upload/{table_name}")
async def api_upload_table(
    table_name: str,
    file: UploadFile = File(...),
    warehouse: str = Query(default=db.DEFAULT_WAREHOUSE),
):
    if table_name not in ("raw_data", "bill_data", "stock_transfer", "stock_data"):
        raise HTTPException(status_code=400, detail=f"Invalid table name: {table_name}")
    wh = _require_specific_wh(warehouse)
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

        inserted = db.replace_table(table_name, records, chunk_size=2000, warehouse_code=wh)
        _invalidate_all(wh)
        return {"ok": True, "warehouse": wh, "table": table_name, "inserted": inserted, "warnings": warnings}
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")
