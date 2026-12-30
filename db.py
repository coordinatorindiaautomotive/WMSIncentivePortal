"""
India Automotives Warehouse Incentive Tracker — Supabase Database Layer.

Handles:
  - Supabase client initialization (.env with optional st.secrets fallback)
  - Paginated full-table reads (bypasses Supabase 1,000-row default limit)
  - Fast exact row counts for Uploader Center
  - Chunked bulk replacement uploads (2,000 rows/chunk) with progress callback
  - Flexible CSV / XLS / XLSX file reading and schema mapping
  - Admin CRUD for config, floor_master (+ auto-sync FLOOR_PREFIX_MAP), floor_config, binner_workforce
"""

from __future__ import annotations

import io
import math
import os
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime
from typing import Any, Callable, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
from dotenv import load_dotenv

from engine import (
    DEFAULT_CONFIG,
    RAW_COLUMNS,
    RAW_HEADER_ALIASES,
    RAW_NUMERIC_COLUMNS,
    build_prefix_map_str,
    clean_num,
    clean_str,
    find_matching_col,
    norm_header,
)

load_dotenv()

try:
    from supabase import Client, create_client
except ImportError:  # pragma: no cover
    Client = Any  # type: ignore
    create_client = None  # type: ignore

_CACHED_CLIENT: Optional[Any] = None


def _get_credentials() -> Tuple[str, str]:
    env_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
    if os.path.exists(env_path):
        load_dotenv(dotenv_path=env_path, override=True)

    def _pick_env(names: Tuple[str, ...]) -> str:
        for name in names:
            val = os.getenv(name, "").strip()
            if val:
                return val
        try:
            import streamlit as st

            if hasattr(st, "secrets"):
                for name in names:
                    val = str(st.secrets.get(name, "")).strip()
                    if val:
                        return val
        except Exception:
            pass
        return ""

    url = _pick_env(("SUPABASE_URL", "NEXT_PUBLIC_SUPABASE_URL"))
    key = _pick_env((
        "SUPABASE_KEY",
        "SUPABASE_SERVICE_ROLE_KEY",
        "SUPABASE_ANON_KEY",
        "NEXT_PUBLIC_SUPABASE_PUBLISHABLE_KEY",
        "NEXT_PUBLIC_SUPABASE_ANON_KEY",
    ))
    return url, key


def is_configured() -> bool:
    url, key = _get_credentials()
    return bool(url and key and "your-project-ref" not in url and "your-supabase" not in key)


def get_client() -> Any:
    """Return a cached Supabase Client instance or raise a clear configuration error."""
    global _CACHED_CLIENT
    if _CACHED_CLIENT is not None:
        return _CACHED_CLIENT

    if create_client is None:
        raise RuntimeError("The 'supabase' Python package is not installed. Run: pip install -r requirements.txt")

    url, key = _get_credentials()
    if not url or not key:
        raise RuntimeError(
            "Supabase credentials are missing. Copy .env.example to .env and set SUPABASE_URL and SUPABASE_KEY."
        )
    if "your-project-ref" in url or "your-supabase" in key:
        raise RuntimeError(
            "Supabase credentials still contain placeholder values. Please update .env with your real project URL and key."
        )

    _CACHED_CLIENT = create_client(url, key)
    return _CACHED_CLIENT


def reset_client() -> None:
    global _CACHED_CLIENT
    _CACHED_CLIENT = None


def check_connection() -> Tuple[bool, str]:
    """Verify Supabase credentials and connectivity."""
    try:
        client = get_client()
        client.table("config").select("parameter").limit(1).execute()
        return True, "Connected to Supabase"
    except Exception as exc:
        return False, str(exc)


# ---------------------------------------------------------------------------
# Sanitization Helpers
# ---------------------------------------------------------------------------

def _sanitize_value(v: Any) -> Any:
    """Convert numpy/pandas/date objects to strict JSON-serializable Python primitives."""
    if v is None:
        return None
    if isinstance(v, (bool,)):
        return v
    if isinstance(v, (np.bool_,)):
        return bool(v)
    if isinstance(v, (int, np.integer)):
        return int(v)
    if isinstance(v, (float, np.floating)):
        fv = float(v)
        if math.isnan(fv) or math.isinf(fv):
            return None
        return fv
    if isinstance(v, (datetime, pd.Timestamp)):
        if pd.isna(v):
            return None
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return str(v)


def _sanitize_records(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return [{k: _sanitize_value(v) for k, v in rec.items()} for rec in records]


# ---------------------------------------------------------------------------
# Generic Read / Count / Chunked Bulk Replace
# ---------------------------------------------------------------------------

# Column projections for fast dashboard loading (cuts wire payload by ~55% on raw_data)
_TABLE_SELECT_COLS: Dict[str, str] = {
    "raw_data": (
        "date,ticket_no,ticket_entry_time,order_no,party_name,"
        "pick_qty,picker_name,picking_status,bill_no,billing_time,"
        "billed_qty,invoice_amount,checker_name,helper_name,binner_name,floor"
    ),
    "bill_data": "doc_no,part_no,bill_qty",
    "stock_transfer": "doc_no,part_no,bill_qty",
    "stock_data": "part_num,root_part_num,bin_location",
}


DEFAULT_WAREHOUSE = "MAIN"
_WH_SCOPED_TABLES = (
    "raw_data",
    "bill_data",
    "stock_transfer",
    "stock_data",
    "config",
    "floor_config",
    "floor_master",
    "binner_workforce",
)


def norm_warehouse_code(code: Optional[str]) -> str:
    """Normalize a warehouse code to uppercase alphanumeric + underscore (default MAIN)."""
    raw = clean_str(code).upper()
    cleaned = re.sub(r"[^A-Z0-9_-]+", "_", raw).strip("_-")
    return cleaned or DEFAULT_WAREHOUSE


def _fetch_page(
    table_name: str,
    select_cols: str,
    order_col: Optional[str],
    start: int,
    end: int,
    warehouse_code: Optional[str] = DEFAULT_WAREHOUSE,
) -> Tuple[int, List[Dict[str, Any]]]:
    client = get_client()
    query = client.table(table_name).select(select_cols)
    if warehouse_code and table_name in _WH_SCOPED_TABLES:
        query = query.eq("warehouse_code", norm_warehouse_code(warehouse_code))
    if order_col:
        query = query.order(order_col, desc=False)
    resp = query.range(start, end).execute()
    return start, (resp.data or [])


_TINY_MASTER_TABLES = ("config", "floor_config", "floor_master", "binner_workforce", "warehouses")


def fetch_all(
    table_name: str,
    page_size: int = 1000,
    order_col: Optional[str] = "id",
    select_cols: str = "*",
    max_workers: int = 16,
    warehouse_code: Optional[str] = DEFAULT_WAREHOUSE,
) -> List[Dict[str, Any]]:
    """
    Fetch all rows from a Supabase table (scoped to warehouse_code when applicable)
    using parallel range pagination.
    Skips the count probe for small master tables to save a full network round trip each.
    """
    client = get_client()
    pk = "parameter" if table_name == "config" else "id"
    wh = norm_warehouse_code(warehouse_code) if (warehouse_code and table_name in _WH_SCOPED_TABLES) else None

    # Fast single-trip path for small master tables (avoids wasted count="exact" round trip)
    if table_name in _TINY_MASTER_TABLES:
        _, data = _fetch_page(table_name, select_cols, order_col, 0, page_size - 1, warehouse_code=wh)
        if len(data) < page_size:
            return data
        # Rare case where a master table exceeds 1,000 rows: fall through to pagination
        all_rows = list(data)
        start = page_size
        while True:
            _, batch = _fetch_page(table_name, select_cols, order_col, start, start + page_size - 1, warehouse_code=wh)
            all_rows.extend(batch)
            if len(batch) < page_size:
                break
            start += page_size
        return all_rows

    # Quick count probe to plan parallel page fetches for large fact tables
    try:
        cnt_q = client.table(table_name).select(pk, count="exact")
        if wh:
            cnt_q = cnt_q.eq("warehouse_code", wh)
        cnt_resp = cnt_q.limit(1).execute()
        total = int(cnt_resp.count or 0)
    except Exception:
        total = -1

    # Single-page fast path
    if 0 <= total <= page_size:
        if total == 0:
            return []
        _, data = _fetch_page(table_name, select_cols, order_col, 0, page_size - 1, warehouse_code=wh)
        return data

    # Parallel multi-page path when exact count is known
    if total > page_size:
        ranges = [
            (start, min(start + page_size - 1, total - 1))
            for start in range(0, total, page_size)
        ]
        results: Dict[int, List[Dict[str, Any]]] = {}
        try:
            with ThreadPoolExecutor(max_workers=min(max_workers, len(ranges))) as pool:
                futures = [
                    pool.submit(_fetch_page, table_name, select_cols, order_col, s, e, wh)
                    for s, e in ranges
                ]
                for fut in as_completed(futures):
                    start_key, batch = fut.result()
                    results[start_key] = batch
            ordered: List[Dict[str, Any]] = []
            for s, _e in ranges:
                ordered.extend(results.get(s, []))
            return ordered
        except Exception:
            pass  # Fall through to sequential pagination

    # Sequential fallback
    all_rows: List[Dict[str, Any]] = []
    start = 0
    while True:
        _, batch = _fetch_page(table_name, select_cols, order_col, start, start + page_size - 1, warehouse_code=wh)
        all_rows.extend(batch)
        if len(batch) < page_size:
            break
        start += page_size
    return all_rows


def fetch_dataframe(
    table_name: str,
    page_size: int = 1000,
    use_projection: bool = True,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> pd.DataFrame:
    """Fetch an entire warehouse-scoped Supabase table as a pandas DataFrame."""
    if table_name == "config":
        order_col: Optional[str] = "parameter"
    elif table_name in ("bill_data", "stock_transfer"):
        order_col = None
    else:
        order_col = "id"
    select_cols = _TABLE_SELECT_COLS.get(table_name, "*") if use_projection else "*"
    rows = fetch_all(
        table_name,
        page_size=page_size,
        order_col=order_col,
        select_cols=select_cols,
        max_workers=16,
        warehouse_code=warehouse_code,
    )
    if not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows)
    if "id" in df.columns and table_name in ("raw_data", "bill_data", "stock_transfer", "stock_data"):
        df = df.drop(columns=["id"])
    return df


def fetch_all_tables_parallel(warehouse_code: str = DEFAULT_WAREHOUSE) -> Dict[str, Any]:
    """Fetch all 8 warehouse-scoped Supabase tables concurrently for maximum load speed."""
    wh = norm_warehouse_code(warehouse_code)
    get_client()

    tasks: Dict[str, Callable[[], Any]] = {
        "raw_df": lambda: fetch_dataframe("raw_data", use_projection=True, warehouse_code=wh),
        "bill_df": lambda: fetch_dataframe("bill_data", use_projection=True, warehouse_code=wh),
        "transfer_df": lambda: fetch_dataframe("stock_transfer", use_projection=True, warehouse_code=wh),
        "stock_df": lambda: fetch_dataframe("stock_data", use_projection=True, warehouse_code=wh),
        "config_rows": lambda: fetch_config(wh),
        "floor_config": lambda: fetch_floor_config(wh),
        "floor_master": lambda: fetch_floor_master(wh),
        "binner_workforce": lambda: fetch_binner_workforce(wh),
    }
    bundle: Dict[str, Any] = {}
    with ThreadPoolExecutor(max_workers=8) as pool:
        future_map = {pool.submit(fn): key for key, fn in tasks.items()}
        for fut in as_completed(future_map):
            key = future_map[fut]
            bundle[key] = fut.result()
    return bundle


def get_row_count(table_name: str, warehouse_code: str = DEFAULT_WAREHOUSE) -> int:
    """Return exact row count from Supabase for a specific warehouse."""
    client = get_client()
    pk = "parameter" if table_name == "config" else "id"
    q = client.table(table_name).select(pk, count="exact")
    if table_name in _WH_SCOPED_TABLES:
        q = q.eq("warehouse_code", norm_warehouse_code(warehouse_code))
    resp = q.limit(1).execute()
    return int(resp.count or 0)


def get_all_counts(warehouse_code: str = DEFAULT_WAREHOUSE) -> Dict[str, int]:
    """Return exact live row counts for all 4 uploadable data tables in parallel."""
    wh = norm_warehouse_code(warehouse_code)
    tables = ("raw_data", "bill_data", "stock_transfer", "stock_data")
    get_client()
    counts: Dict[str, int] = {}
    with ThreadPoolExecutor(max_workers=4) as pool:
        future_map = {pool.submit(get_row_count, t, wh): t for t in tables}
        for fut in as_completed(future_map):
            tbl = future_map[fut]
            try:
                counts[tbl] = fut.result()
            except Exception:
                counts[tbl] = -1
    return counts


def clear_table(
    table_name: str,
    batch_span: int = 20000,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> None:
    """
    Delete all rows belonging to a specific warehouse safely.
    Never touches rows of other warehouses.
    Falls back to batched ID-range deletes on very large tables (100k+ rows).
    """
    client = get_client()
    wh = norm_warehouse_code(warehouse_code)
    if table_name == "config":
        client.table(table_name).delete().eq("warehouse_code", wh).execute()
        return

    try:
        client.table(table_name).delete().eq("warehouse_code", wh).execute()
        return
    except Exception:
        pass

    # Batched ID-range fallback for huge tables
    min_resp = (
        client.table(table_name)
        .select("id")
        .eq("warehouse_code", wh)
        .order("id", desc=False)
        .limit(1)
        .execute()
    )
    max_resp = (
        client.table(table_name)
        .select("id")
        .eq("warehouse_code", wh)
        .order("id", desc=True)
        .limit(1)
        .execute()
    )
    if not min_resp.data or not max_resp.data:
        return

    lo = int(min_resp.data[0]["id"])
    hi = int(max_resp.data[0]["id"])
    cur = lo
    while cur <= hi:
        nxt = cur + batch_span
        (
            client.table(table_name)
            .delete()
            .eq("warehouse_code", wh)
            .gte("id", cur)
            .lt("id", nxt)
            .execute()
        )
        cur = nxt


def insert_chunk(
    table_name: str,
    records: List[Dict[str, Any]],
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> int:
    """Sanitize, stamp warehouse_code, and insert a single chunk of records."""
    if not records:
        return 0
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    sanitized = _sanitize_records(records)
    if table_name in _WH_SCOPED_TABLES:
        for rec in sanitized:
            rec["warehouse_code"] = wh
    client.table(table_name).insert(sanitized).execute()
    return len(sanitized)


def replace_table(
    table_name: str,
    records: List[Dict[str, Any]],
    chunk_size: int = 2000,
    progress_cb: Optional[Callable[[float, str], None]] = None,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> int:
    """
    Replace all data in a Supabase table for a specific warehouse cleanly in chunks.
    """
    wh = norm_warehouse_code(warehouse_code)
    total = len(records)

    if progress_cb:
        progress_cb(0.05, f"Clearing existing `{wh}` rows in `{table_name}`...")
    clear_table(table_name, warehouse_code=wh)

    if total == 0:
        if progress_cb:
            progress_cb(1.0, f"`{table_name}` ({wh}) cleared (0 rows uploaded).")
        return 0

    inserted = 0
    num_chunks = math.ceil(total / chunk_size)

    for idx in range(num_chunks):
        start = idx * chunk_size
        end = min(start + chunk_size, total)
        inserted += insert_chunk(table_name, records[start:end], warehouse_code=wh)
        if progress_cb:
            frac = 0.05 + 0.95 * (inserted / total)
            progress_cb(
                min(1.0, frac),
                f"[{wh}] Uploaded chunk {idx + 1}/{num_chunks} ({inserted:,} / {total:,} rows)...",
            )

    return inserted


# ---------------------------------------------------------------------------
# Upload File Readers & Schema Mappers
# ---------------------------------------------------------------------------

def read_uploaded_file(uploaded_file: Any) -> pd.DataFrame:
    """
    Read an uploaded .csv, .xls, or .xlsx file into a pandas DataFrame.
    Preserves strings safely where possible to avoid losing leading zeros.
    """
    name = str(getattr(uploaded_file, "name", "")).lower()
    raw_bytes = uploaded_file.getvalue() if hasattr(uploaded_file, "getvalue") else uploaded_file.read()
    buf = io.BytesIO(raw_bytes)

    if name.endswith(".csv"):
        for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
            try:
                buf.seek(0)
                return pd.read_csv(buf, dtype=str, keep_default_na=False, encoding=encoding)
            except UnicodeDecodeError:
                continue
        buf.seek(0)
        return pd.read_csv(buf, dtype=str, keep_default_na=False, encoding="latin1", encoding_errors="replace")

    if name.endswith(".xls"):
        try:
            return pd.read_excel(buf, engine="xlrd", dtype=str, keep_default_na=False)
        except ImportError as exc:
            raise RuntimeError("Reading legacy .xls files requires 'xlrd'. Run: pip install xlrd") from exc

    # Default: .xlsx / .xlsm
    return pd.read_excel(buf, engine="openpyxl", dtype=object, keep_default_na=False)


def map_raw_df(df: pd.DataFrame) -> Tuple[List[Dict[str, Any]], List[str], List[str]]:
    """
    Map an uploaded WMS Lifecycle Report DataFrame to raw_data schema records.
    Returns (records, matched_columns, missing_required_columns).
    """
    from engine import REQUIRED_RAW_HEADERS

    col_map: Dict[str, str] = {}
    used_targets = set()
    for orig_col in df.columns:
        nh = norm_header(orig_col)
        target = RAW_HEADER_ALIASES.get(nh)
        if not target:
            loose = nh.replace("_", " ").replace(".", "").strip()
            target = RAW_HEADER_ALIASES.get(loose)
        if target and target not in used_targets:
            col_map[orig_col] = target
            used_targets.add(target)

    missing_req = [
        label for key, label in REQUIRED_RAW_HEADERS.items() if key not in used_targets
    ]

    if not col_map:
        return [], [], missing_req

    renamed = df.rename(columns=col_map)
    records: List[Dict[str, Any]] = []
    available = [c for c in RAW_COLUMNS if c in renamed.columns]

    raw_dicts = renamed[available].to_dict(orient="records")
    for rd in raw_dicts:
        rec: Dict[str, Any] = {}
        has_any = False
        for col in RAW_COLUMNS:
            if col in rd:
                val = rd[col]
                if col in RAW_NUMERIC_COLUMNS:
                    nv = clean_num(val, 0.0)
                    rec[col] = nv
                    if nv != 0:
                        has_any = True
                else:
                    sv = clean_str(val)
                    rec[col] = sv if sv != "" else None
                    if sv != "":
                        has_any = True
            else:
                rec[col] = 0.0 if col in RAW_NUMERIC_COLUMNS else None
        if has_any:
            records.append(rec)

    return records, sorted(used_targets), missing_req


def map_bill_df(df: pd.DataFrame) -> Tuple[List[Dict[str, Any]], Dict[str, Optional[str]]]:
    """
    Map Billing Detail Report or Stock Transfer Report DataFrame to {doc_no, part_no, bill_qty}.
    Returns (records, detected_column_mapping).
    """
    cols = list(df.columns)
    c_doc = find_matching_col(cols, ["DOC NO.", "DOC NO", "DOCUMENT NUM", "BILL NO", "BILL NO.", "doc_no"])
    c_part = find_matching_col(cols, ["PART NO.", "PART NUM", "PART NO", "part_no", "part_num"])
    c_qty = find_matching_col(cols, ["NET RETAIL QTY", "BILL QTY.", "BILL QTY", "QTY", "bill_qty"])

    detected = {"doc_no": c_doc, "part_no": c_part, "bill_qty": c_qty}
    if not c_doc or not c_part:
        return [], detected

    docs = df[c_doc].tolist()
    parts = df[c_part].tolist()
    qtys = df[c_qty].tolist() if c_qty else [1.0] * len(df)

    records: List[Dict[str, Any]] = []
    for d_val, p_val, q_val in zip(docs, parts, qtys):
        d_s = clean_str(d_val)
        p_s = clean_str(p_val)
        if not d_s and not p_s:
            continue
        records.append(
            {
                "doc_no": d_s or None,
                "part_no": p_s or None,
                "bill_qty": clean_num(q_val, 0.0) if c_qty else 1.0,
            }
        )
    return records, detected


def map_stock_df(df: pd.DataFrame) -> Tuple[List[Dict[str, Any]], Dict[str, Optional[str]]]:
    """
    Map Stock / Bin Master DataFrame to {part_num, root_part_num, bin_location}.
    Returns (records, detected_column_mapping).
    """
    cols = list(df.columns)
    c_part = find_matching_col(cols, ["PART NUM", "PART NO", "PART NO.", "part_num", "part_no"])
    c_root = find_matching_col(cols, ["ROOT PART NUM", "ROOT PART NO", "root_part_num"])
    c_bin = find_matching_col(cols, ["BIN LOCATION", "BIN", "bin_location"])

    detected = {"part_num": c_part, "root_part_num": c_root, "bin_location": c_bin}
    if not c_bin or (not c_part and not c_root):
        return [], detected

    parts = df[c_part].tolist() if c_part else [""] * len(df)
    roots = df[c_root].tolist() if c_root else [""] * len(df)
    bins = df[c_bin].tolist()

    records: List[Dict[str, Any]] = []
    for p_val, r_val, b_val in zip(parts, roots, bins):
        p_s = clean_str(p_val)
        r_s = clean_str(r_val)
        b_s = clean_str(b_val)
        if not p_s and not r_s:
            continue
        records.append(
            {
                "part_num": p_s or None,
                "root_part_num": r_s or None,
                "bin_location": b_s or None,
            }
        )
    return records, detected


# ---------------------------------------------------------------------------
# Warehouse Registry CRUD (Multi-Warehouse Master)
# ---------------------------------------------------------------------------

def fetch_warehouses() -> List[Dict[str, Any]]:
    """Fetch all registered warehouses ordered by id. Falls back cleanly to MAIN."""
    client = get_client()
    resp = client.table("warehouses").select("id,code,name,location,is_active,notes").order("id", desc=False).execute()
    rows = resp.data or []
    if not rows:
        return [{"id": 1, "code": DEFAULT_WAREHOUSE, "name": "Main Warehouse", "location": "", "is_active": True, "notes": ""}]
    return rows


def seed_warehouse_defaults(warehouse_code: str) -> None:
    """Seed default policy config, floor_master, and floor_config for a new warehouse."""
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()

    # 1. Config defaults
    cfg_rows = [
        {"warehouse_code": wh, "parameter": k, "value": str(v), "description": ""}
        for k, v in DEFAULT_CONFIG.items()
    ]
    client.table("config").upsert(cfg_rows, on_conflict="warehouse_code,parameter").execute()

    # 2. Floor Master defaults (B, G, F, S)
    fm_defaults = [
        {"warehouse_code": wh, "floor": "Basement", "prefix": "B", "notes": "Bin locations starting with B"},
        {"warehouse_code": wh, "floor": "Ground Floor", "prefix": "G", "notes": "Bin locations starting with G"},
        {"warehouse_code": wh, "floor": "First Floor", "prefix": "F", "notes": "Bin locations starting with F"},
        {"warehouse_code": wh, "floor": "Second Floor", "prefix": "S", "notes": "Bin locations starting with S"},
    ]
    client.table("floor_master").upsert(fm_defaults, on_conflict="warehouse_code,floor").execute()

    # 3. Floor Config defaults
    fc_defaults = [
        {"warehouse_code": wh, "floor": "Basement", "rate": 0.25, "min_qty": 0, "share_pct": 35, "notes": "Default configuration"},
        {"warehouse_code": wh, "floor": "Ground Floor", "rate": 0.25, "min_qty": 0, "share_pct": 10, "notes": "Default configuration"},
        {"warehouse_code": wh, "floor": "First Floor", "rate": 0.25, "min_qty": 0, "share_pct": 45, "notes": "Default configuration"},
        {"warehouse_code": wh, "floor": "Second Floor", "rate": 0.25, "min_qty": 0, "share_pct": 10, "notes": "Default configuration"},
    ]
    client.table("floor_config").upsert(fc_defaults, on_conflict="warehouse_code,floor").execute()


def create_warehouse(
    code: str,
    name: str,
    location: str = "",
    notes: str = "",
) -> Dict[str, Any]:
    """Create a new warehouse and auto-seed its default config & floor masters."""
    wh_code = norm_warehouse_code(code or name)
    wh_name = clean_str(name)
    if not wh_name:
        raise ValueError("Warehouse name is required.")
    client = get_client()
    payload = {
        "code": wh_code,
        "name": wh_name,
        "location": clean_str(location),
        "is_active": True,
        "notes": clean_str(notes),
    }
    resp = client.table("warehouses").insert(payload).execute()
    created = (resp.data or [payload])[0]
    seed_warehouse_defaults(wh_code)
    return created


def update_warehouse(
    code: str,
    name: str,
    location: str = "",
    notes: str = "",
    is_active: bool = True,
) -> Dict[str, Any]:
    wh_code = norm_warehouse_code(code)
    wh_name = clean_str(name)
    if not wh_name:
        raise ValueError("Warehouse name is required.")
    client = get_client()
    payload = {
        "name": wh_name,
        "location": clean_str(location),
        "notes": clean_str(notes),
        "is_active": bool(is_active),
    }
    resp = client.table("warehouses").update(payload).eq("code", wh_code).execute()
    return (resp.data or [{"code": wh_code, **payload}])[0]


def delete_warehouse(code: str) -> None:
    """Delete a warehouse and all data belonging to it (protects last remaining warehouse)."""
    wh_code = norm_warehouse_code(code)
    all_wh = fetch_warehouses()
    if len(all_wh) <= 1:
        raise ValueError("Cannot delete the last remaining warehouse.")
    for tbl in _WH_SCOPED_TABLES:
        clear_table(tbl, warehouse_code=wh_code)
    delete_snapshot(wh_code)
    client = get_client()
    client.table("warehouses").delete().eq("code", wh_code).execute()


# ---------------------------------------------------------------------------
# L2 Pre-Computed Snapshot Cache (optional Supabase portal_cache table)
# Enables ~200ms cold starts even on Vercel serverless & Render wake-up!
# ---------------------------------------------------------------------------

def read_snapshot(warehouse_code: str = DEFAULT_WAREHOUSE) -> Optional[str]:
    """Return base64-encoded gzipped JSON payload snapshot if portal_cache exists, else None."""
    try:
        wh = norm_warehouse_code(warehouse_code)
        client = get_client()
        resp = (
            client.table("portal_cache")
            .select("payload_gz_b64")
            .eq("warehouse_code", wh)
            .limit(1)
            .execute()
        )
        if resp.data and resp.data[0].get("payload_gz_b64"):
            return str(resp.data[0]["payload_gz_b64"])
    except Exception:
        pass
    return None


def write_snapshot(warehouse_code: str, payload_gz_b64: str) -> bool:
    """Save pre-computed gzipped JSON payload snapshot. Fails silently if table not yet created."""
    try:
        wh = norm_warehouse_code(warehouse_code)
        client = get_client()
        client.table("portal_cache").upsert(
            {
                "warehouse_code": wh,
                "payload_gz_b64": payload_gz_b64,
                "updated_at": datetime.utcnow().isoformat() + "Z",
            },
            on_conflict="warehouse_code",
        ).execute()
        return True
    except Exception:
        return False


def delete_snapshot(warehouse_code: Optional[str] = None) -> None:
    """Invalidate one warehouse snapshot or all snapshots. Safe if table doesn't exist."""
    try:
        client = get_client()
        if warehouse_code:
            client.table("portal_cache").delete().eq("warehouse_code", norm_warehouse_code(warehouse_code)).execute()
        else:
            client.table("portal_cache").delete().neq("warehouse_code", "__impossible__").execute()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Config CRUD (per warehouse)
# ---------------------------------------------------------------------------

def fetch_config(warehouse_code: str = DEFAULT_WAREHOUSE) -> List[Dict[str, Any]]:
    return fetch_all("config", order_col="parameter", warehouse_code=warehouse_code)


def save_config(
    updates: Dict[str, Any],
    descriptions: Optional[Dict[str, str]] = None,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> None:
    """Upsert one or more config parameters in Supabase for a specific warehouse."""
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    payload: List[Dict[str, Any]] = []
    for param, val in updates.items():
        if isinstance(val, bool):
            val_str = "true" if val else "false"
        elif val is None:
            val_str = ""
        else:
            val_str = str(val)
        row: Dict[str, Any] = {
            "warehouse_code": wh,
            "parameter": str(param).strip().upper(),
            "value": val_str,
        }
        if descriptions and param in descriptions:
            row["description"] = descriptions[param]
        payload.append(row)
    if payload:
        client.table("config").upsert(payload, on_conflict="warehouse_code,parameter").execute()


# ---------------------------------------------------------------------------
# Floor Master CRUD (+ Sync FLOOR_PREFIX_MAP)
# ---------------------------------------------------------------------------

def fetch_floor_master(warehouse_code: str = DEFAULT_WAREHOUSE) -> List[Dict[str, Any]]:
    return fetch_all("floor_master", order_col="id", warehouse_code=warehouse_code)


def sync_floor_prefix_map(warehouse_code: str = DEFAULT_WAREHOUSE) -> str:
    """Rebuild FLOOR_PREFIX_MAP in config table from current floor_master rows."""
    wh = norm_warehouse_code(warehouse_code)
    rows = fetch_floor_master(wh)
    map_str = build_prefix_map_str(rows)
    if not map_str:
        map_str = DEFAULT_CONFIG["FLOOR_PREFIX_MAP"]
    save_config(
        {"FLOOR_PREFIX_MAP": map_str},
        {"FLOOR_PREFIX_MAP": "Bin prefix to floor mapping (auto-synced from floor_master)"},
        warehouse_code=wh,
    )
    return map_str


def upsert_floor_master(
    floor: str,
    prefix: str,
    notes: str = "",
    row_id: Optional[int] = None,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> str:
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    payload = {
        "warehouse_code": wh,
        "floor": clean_str(floor),
        "prefix": clean_str(prefix).upper(),
        "notes": clean_str(notes),
    }
    if row_id is not None:
        client.table("floor_master").update(payload).eq("id", int(row_id)).eq("warehouse_code", wh).execute()
    else:
        client.table("floor_master").upsert(payload, on_conflict="warehouse_code,floor").execute()
    return sync_floor_prefix_map(wh)


def delete_floor_master(row_id: int, warehouse_code: str = DEFAULT_WAREHOUSE) -> str:
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    client.table("floor_master").delete().eq("id", int(row_id)).eq("warehouse_code", wh).execute()
    return sync_floor_prefix_map(wh)


def save_floor_master_bulk(
    rows: List[Dict[str, Any]],
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> str:
    """Save all Floor Master rows for a warehouse cleanly and sync FLOOR_PREFIX_MAP."""
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    cleaned: List[Dict[str, Any]] = []
    seen_floors = set()
    for r in rows:
        fl = clean_str(r.get("floor"))
        pr = clean_str(r.get("prefix")).upper()
        nt = clean_str(r.get("notes", ""))
        if not fl or not pr:
            continue
        key = fl.lower()
        if key in seen_floors:
            raise ValueError(
                f"Duplicate floor name '{fl}' in Floor Master. "
                "To map multiple prefixes to one floor, enter comma-separated prefixes (e.g. G, L)."
            )
        seen_floors.add(key)
        cleaned.append({"warehouse_code": wh, "floor": fl, "prefix": pr, "notes": nt})

    client.table("floor_master").delete().eq("warehouse_code", wh).execute()
    if cleaned:
        client.table("floor_master").insert(cleaned).execute()
    return sync_floor_prefix_map(wh)


# ---------------------------------------------------------------------------
# Floor Config (Share %, Rate, Min Qty) CRUD
# ---------------------------------------------------------------------------

def fetch_floor_config(warehouse_code: str = DEFAULT_WAREHOUSE) -> List[Dict[str, Any]]:
    return fetch_all("floor_config", order_col="id", warehouse_code=warehouse_code)


def save_floor_config_bulk(
    rows: List[Dict[str, Any]],
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> None:
    """Save all Floor Share % rule rows cleanly for a warehouse."""
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    cleaned: List[Dict[str, Any]] = []
    seen_floors = set()
    for r in rows:
        fl = clean_str(r.get("floor"))
        if not fl:
            continue
        key = fl.lower()
        if key in seen_floors:
            raise ValueError(f"Duplicate floor '{fl}' in Floor Share % rules.")
        seen_floors.add(key)
        cleaned.append(
            {
                "warehouse_code": wh,
                "floor": fl,
                "rate": float(clean_num(r.get("rate"), 0.25)),
                "min_qty": float(clean_num(r.get("min_qty"), 0.0)),
                "share_pct": float(clean_num(r.get("share_pct"), 0.0)),
                "notes": clean_str(r.get("notes", "")),
            }
        )

    client.table("floor_config").delete().eq("warehouse_code", wh).execute()
    if cleaned:
        client.table("floor_config").insert(cleaned).execute()


def upsert_floor_config(
    floor: str,
    rate: float,
    min_qty: float,
    share_pct: float,
    notes: str = "",
    row_id: Optional[int] = None,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> None:
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    payload = {
        "warehouse_code": wh,
        "floor": clean_str(floor),
        "rate": float(rate),
        "min_qty": float(min_qty),
        "share_pct": float(share_pct),
        "notes": clean_str(notes),
    }
    if row_id is not None:
        client.table("floor_config").update(payload).eq("id", int(row_id)).eq("warehouse_code", wh).execute()
    else:
        client.table("floor_config").upsert(payload, on_conflict="warehouse_code,floor").execute()


def delete_floor_config(row_id: int, warehouse_code: str = DEFAULT_WAREHOUSE) -> None:
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    client.table("floor_config").delete().eq("id", int(row_id)).eq("warehouse_code", wh).execute()


# ---------------------------------------------------------------------------
# Binner Workforce CRUD
# ---------------------------------------------------------------------------

def fetch_binner_workforce(warehouse_code: str = DEFAULT_WAREHOUSE) -> List[Dict[str, Any]]:
    return fetch_all("binner_workforce", order_col="id", warehouse_code=warehouse_code)


def upsert_binner_workforce(
    floor: str,
    binner_name: str,
    notes: str = "",
    row_id: Optional[int] = None,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> None:
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    payload = {
        "warehouse_code": wh,
        "floor": clean_str(floor),
        "binner_name": clean_str(binner_name),
        "notes": clean_str(notes),
    }
    if row_id is not None:
        client.table("binner_workforce").update(payload).eq("id", int(row_id)).eq("warehouse_code", wh).execute()
    else:
        client.table("binner_workforce").insert(payload).execute()


def delete_binner_workforce(row_id: int, warehouse_code: str = DEFAULT_WAREHOUSE) -> None:
    wh = norm_warehouse_code(warehouse_code)
    client = get_client()
    client.table("binner_workforce").delete().eq("id", int(row_id)).eq("warehouse_code", wh).execute()


# ---------------------------------------------------------------------------
# Unmapped Parts & Prefix Fixer Helpers
# ---------------------------------------------------------------------------

def assign_prefix_to_floor(
    prefix: str,
    floor_name: str,
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> str:
    """
    Append a bin prefix to an existing floor_master row (comma-separated)
    or create a new floor_master row for that warehouse.
    Automatically syncs FLOOR_PREFIX_MAP in config.
    """
    wh = norm_warehouse_code(warehouse_code)
    pref = clean_str(prefix).upper()
    fl = clean_str(floor_name)
    if not pref or not fl:
        raise ValueError("Both prefix and floor name are required.")

    rows = fetch_floor_master(wh)
    client = get_client()
    match = next((r for r in rows if clean_str(r.get("floor")).lower() == fl.lower()), None)
    if match:
        existing_prefs = [
            p.strip().upper()
            for p in clean_str(match.get("prefix")).split(",")
            if p.strip()
        ]
        if pref not in existing_prefs:
            existing_prefs.append(pref)
            client.table("floor_master").update(
                {"prefix": ", ".join(existing_prefs)}
            ).eq("id", int(match["id"])).eq("warehouse_code", wh).execute()
    else:
        client.table("floor_master").insert(
            {"warehouse_code": wh, "floor": fl, "prefix": pref, "notes": "Added from Unmapped Fixer"}
        ).execute()

    return sync_floor_prefix_map(wh)


def upsert_stock_bins_bulk(
    updates: List[Dict[str, str]],
    warehouse_code: str = DEFAULT_WAREHOUSE,
) -> Tuple[int, int]:
    """
    Update existing stock_data rows matching part_num (within warehouse_code)
    or insert new rows for parts missing from stock_data.

    Returns (updated_count, inserted_count).
    """
    from engine import norm_key

    wh = norm_warehouse_code(warehouse_code)
    cleaned: Dict[str, Tuple[str, str]] = {}
    for rec in updates:
        p_raw = clean_str(rec.get("part_no") or rec.get("part_num"))
        b_raw = clean_str(rec.get("bin_location")).upper()
        pk = norm_key(p_raw)
        if pk and b_raw:
            cleaned[pk] = (p_raw, b_raw)

    if not cleaned:
        return 0, 0

    client = get_client()
    existing_rows = fetch_all("stock_data", order_col="id", select_cols="id,part_num", warehouse_code=wh)
    existing_by_key: Dict[str, List[int]] = {}
    for r in existing_rows:
        ek = norm_key(r.get("part_num"))
        if ek:
            existing_by_key.setdefault(ek, []).append(int(r["id"]))

    updated = 0
    to_insert: List[Dict[str, Any]] = []

    for pk, (part_display, bin_loc) in cleaned.items():
        ids = existing_by_key.get(pk)
        if ids:
            for row_id in ids:
                client.table("stock_data").update({"bin_location": bin_loc}).eq("id", row_id).eq("warehouse_code", wh).execute()
                updated += 1
        else:
            to_insert.append(
                {
                    "warehouse_code": wh,
                    "part_num": part_display,
                    "root_part_num": None,
                    "bin_location": bin_loc,
                }
            )

    inserted = 0
    if to_insert:
        chunk_size = 500
        for i in range(0, len(to_insert), chunk_size):
            chunk = _sanitize_records(to_insert[i : i + chunk_size])
            client.table("stock_data").insert(chunk).execute()
            inserted += len(chunk)

    return updated, inserted
