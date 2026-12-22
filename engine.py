"""
India Automotives Warehouse Incentive Tracker — Pure Calculation Engine.

Replicates all Google Apps Script rules with exact numerical parity:
  - Normalization & multi-format date parsing
  - Step A: parse_raw (WMS lifecycle parser + Data Quality metrics)
  - Step B: compute_floor_lookup (Bill + Stock Transfer + Bin/Stock -> Floor Pool & Binner Split)
  - Step C: compute_all (Daily rows, Monthly summaries, Near-Miss Coaching, KPIs)
"""

from __future__ import annotations

import math
import re
from collections import defaultdict
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Constants & Canonical Mappings
# ---------------------------------------------------------------------------

RAW_COLUMNS: List[str] = [
    "date",
    "ticket_no",
    "ticket_entry_time",
    "order_no",
    "party_code",
    "party_name",
    "route",
    "salesman",
    "pick_qty",
    "priority",
    "picker_name",
    "picker_code",
    "picker_assigned_at",
    "picking_status",
    "bill_no",
    "billing_time",
    "billed_qty",
    "invoice_amount",
    "checking_start_time",
    "checking_end_time",
    "checking_duration",
    "short_qty",
    "excess_qty",
    "damage_qty",
    "checker_name",
    "helper_name",
    "binner_name",
    "floor",
    "billing_remarks",
    "dispatch_no",
    "dispatch_time",
    "driver_name",
    "driver_mobile",
    "vehicle_number",
    "dispatch_status",
    "total_turnaround_sla",
]

RAW_NUMERIC_COLUMNS = {
    "pick_qty",
    "billed_qty",
    "invoice_amount",
    "short_qty",
    "excess_qty",
    "damage_qty",
}

REQUIRED_RAW_HEADERS: Dict[str, str] = {
    "ticket_entry_time": "TICKET ENTRY TIME",
    "pick_qty": "PICK QTY",
    "picker_name": "PICKER NAME",
    "billed_qty": "BILLED QTY",
    "checker_name": "CHECKER NAME",
    "helper_name": "HELPER NAME",
    "picking_status": "PICKING STATUS",
}

# Maps normalized (upper, stripped, single-space/alnum) header variants -> snake_case DB column
RAW_HEADER_ALIASES: Dict[str, str] = {
    "DATE": "date",
    "TICKET NO": "ticket_no",
    "TICKET NO.": "ticket_no",
    "TICKET NUMBER": "ticket_no",
    "TICKET_NO": "ticket_no",
    "TICKET ENTRY TIME": "ticket_entry_time",
    "TICKET_ENTRY_TIME": "ticket_entry_time",
    "ENTRY TIME": "ticket_entry_time",
    "ORDER NO": "order_no",
    "ORDER NO.": "order_no",
    "ORDER_NO": "order_no",
    "PARTY CODE": "party_code",
    "PARTY_CODE": "party_code",
    "PARTY NAME": "party_name",
    "PARTY_NAME": "party_name",
    "ROUTE": "route",
    "SALESMAN": "salesman",
    "PICK QTY": "pick_qty",
    "PICK QTY.": "pick_qty",
    "PICK_QTY": "pick_qty",
    "PRIORITY": "priority",
    "PICKER NAME": "picker_name",
    "PICKER_NAME": "picker_name",
    "PICKER CODE": "picker_code",
    "PICKER_CODE": "picker_code",
    "PICKER ASSIGNED AT": "picker_assigned_at",
    "PICKER_ASSIGNED_AT": "picker_assigned_at",
    "PICKING STATUS": "picking_status",
    "PICKING_STATUS": "picking_status",
    "BILL NO": "bill_no",
    "BILL NO.": "bill_no",
    "BILL_NO": "bill_no",
    "INVOICE NO": "bill_no",
    "BILLING TIME": "billing_time",
    "BILLING_TIME": "billing_time",
    "BILLED QTY": "billed_qty",
    "BILLED QTY.": "billed_qty",
    "BILLED_QTY": "billed_qty",
    "INVOICE AMOUNT": "invoice_amount",
    "INVOICE_AMOUNT": "invoice_amount",
    "CHECKING START TIME": "checking_start_time",
    "CHECKING_START_TIME": "checking_start_time",
    "CHECKING END TIME": "checking_end_time",
    "CHECKING_END_TIME": "checking_end_time",
    "CHECKING DURATION": "checking_duration",
    "CHECKING_DURATION": "checking_duration",
    "SHORT QTY": "short_qty",
    "SHORT_QTY": "short_qty",
    "EXCESS QTY": "excess_qty",
    "EXCESS_QTY": "excess_qty",
    "DAMAGE QTY": "damage_qty",
    "DAMAGE_QTY": "damage_qty",
    "CHECKER NAME": "checker_name",
    "CHECKER_NAME": "checker_name",
    "HELPER NAME": "helper_name",
    "HELPER_NAME": "helper_name",
    "BINNER NAME": "binner_name",
    "BINNER_NAME": "binner_name",
    "FLOOR": "floor",
    "BILLING REMARKS": "billing_remarks",
    "BILLING_REMARKS": "billing_remarks",
    "DISPATCH NO": "dispatch_no",
    "DISPATCH NO.": "dispatch_no",
    "DISPATCH_NO": "dispatch_no",
    "DISPATCH TIME": "dispatch_time",
    "DISPATCH_TIME": "dispatch_time",
    "DRIVER NAME": "driver_name",
    "DRIVER_NAME": "driver_name",
    "DRIVER MOBILE": "driver_mobile",
    "DRIVER_MOBILE": "driver_mobile",
    "VEHICLE NUMBER": "vehicle_number",
    "VEHICLE NO": "vehicle_number",
    "VEHICLE_NUMBER": "vehicle_number",
    "DISPATCH STATUS": "dispatch_status",
    "DISPATCH_STATUS": "dispatch_status",
    "TOTAL TURNAROUND SLA": "total_turnaround_sla",
    "TOTAL_TURNAROUND_SLA": "total_turnaround_sla",
}

DEFAULT_CONFIG: Dict[str, Any] = {
    "PICKER_MIN_QTY": 200.0,
    "PICKER_MIN_RATIO": 0.85,
    "PICKER_RATE": 0.15,
    "POOL_RATE": 0.12,
    "CHECKER_SHARE": 0.55,
    "HELPER_SHARE": 0.45,
    "CHECKER_HELPER_MIN_QTY": 250.0,
    "BINNER_RATE": 0.10,
    "BINNER_MIN_QTY": 200.0,
    "DATE_BASIS": "Ticket Entry",
    "MONTHLY_GATE": False,
    "PICKER_MONTHLY_MIN": 7000.0,
    "EXCLUDE_NAMES": "—, -, N/A, NA, NONE",
    "COUNT_CANCELLED_IN_PICK": True,
    "REMOVE_DUPLICATE_TICKETS": True,
    "FROM_DATE": "",
    "TO_DATE": "",
    "FLOOR_RATE": 0.25,
    "FLOOR_MIN_BASIS": "Per Day",
    "FLOOR_PREFIX_MAP": "B=Basement, G=Ground Floor, F=First Floor, S=Second Floor",
}

DEFAULT_FLOOR_CONFIG: List[Dict[str, Any]] = [
    {"floor": "Basement", "rate": 0.25, "min_qty": 0.0, "share_pct": 35.0, "notes": ""},
    {"floor": "Ground Floor", "rate": 0.25, "min_qty": 0.0, "share_pct": 10.0, "notes": ""},
    {"floor": "First Floor", "rate": 0.25, "min_qty": 0.0, "share_pct": 45.0, "notes": ""},
    {"floor": "Second Floor", "rate": 0.25, "min_qty": 0.0, "share_pct": 10.0, "notes": ""},
]

DEFAULT_FLOOR_MASTER: List[Dict[str, Any]] = [
    {"floor": "Basement", "prefix": "B", "notes": ""},
    {"floor": "Ground Floor", "prefix": "G", "notes": ""},
    {"floor": "First Floor", "prefix": "F", "notes": ""},
    {"floor": "Second Floor", "prefix": "S", "notes": ""},
]

_BOOL_KEYS = {"MONTHLY_GATE", "COUNT_CANCELLED_IN_PICK", "REMOVE_DUPLICATE_TICKETS"}
_FLOAT_KEYS = {
    "PICKER_MIN_QTY",
    "PICKER_MIN_RATIO",
    "PICKER_RATE",
    "POOL_RATE",
    "CHECKER_SHARE",
    "HELPER_SHARE",
    "CHECKER_HELPER_MIN_QTY",
    "BINNER_RATE",
    "BINNER_MIN_QTY",
    "PICKER_MONTHLY_MIN",
    "FLOOR_RATE",
}

_EXCEL_EPOCH = datetime(1899, 12, 30)
_RE_WS = re.compile(r"\s+")
_RE_ISO = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$")
_RE_DMY = re.compile(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:[T\s].*)?$")
_RE_NUM_STR = re.compile(r"^-?\d+(?:\.\d+)?$")


# ---------------------------------------------------------------------------
# Helpers: Rounding, Formatting, Normalization & Date Parsing
# ---------------------------------------------------------------------------

def js_round(val: float) -> int:
    """Match JavaScript / Google Apps Script Math.round() (half toward +inf)."""
    if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
        return 0
    return int(math.floor(float(val) + 0.5))


def is_blank(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    if isinstance(v, str):
        return v.strip() == ""
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    return False


def clean_str(v: Any) -> str:
    """Convert any scalar value to a trimmed string, stripping trailing '.0' on Excel ints."""
    if is_blank(v):
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return ""
        if v.is_integer():
            return str(int(v))
        return str(v).strip()
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    if s.lower() in ("nan", "nat", "none"):
        return ""
    # Handle strings like "12345.0" produced by pandas float conversion
    if s.endswith(".0") and _RE_NUM_STR.match(s):
        return s[:-2]
    return s


def clean_num(v: Any, default: float = 0.0) -> float:
    """Parse numeric value robustly, stripping commas, spaces, and ₹ symbols."""
    if is_blank(v):
        return default
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float, np.integer, np.floating)):
        fv = float(v)
        return default if (math.isnan(fv) or math.isinf(fv)) else fv
    s = str(v).strip().replace(",", "").replace("₹", "").replace(" ", "")
    if not s or s.lower() in ("nan", "nat", "none", "-", "—"):
        return default
    try:
        fv = float(s)
        return default if (math.isnan(fv) or math.isinf(fv)) else fv
    except ValueError:
        return default


def norm_key(v: Any) -> str:
    """Trim, uppercase, and strip all internal whitespace (for Bill Nos & Part Nos)."""
    s = clean_str(v)
    if not s:
        return ""
    return _RE_WS.sub("", s.upper())


def norm_header(h: Any) -> str:
    """Normalize a column header string for flexible matching."""
    return _RE_WS.sub(" ", str(h or "").replace("\ufeff", "").strip().upper())


def parse_bool(v: Any, default: bool = False) -> bool:
    if isinstance(v, bool):
        return v
    if is_blank(v):
        return default
    s = str(v).strip().lower()
    if s in ("true", "1", "yes", "y", "on"):
        return True
    if s in ("false", "0", "no", "n", "off"):
        return False
    return default


def parse_config(config_input: Any) -> Dict[str, Any]:
    """Convert Supabase config rows (list of dicts) or flat dict into typed config."""
    cfg = dict(DEFAULT_CONFIG)
    raw: Dict[str, Any] = {}
    if isinstance(config_input, dict):
        raw = config_input
    elif isinstance(config_input, list):
        for row in config_input:
            if isinstance(row, dict) and row.get("parameter"):
                raw[str(row["parameter"]).strip().upper()] = row.get("value", "")

    for k, v in raw.items():
        ku = str(k).strip().upper()
        if ku in _BOOL_KEYS:
            cfg[ku] = parse_bool(v, bool(DEFAULT_CONFIG.get(ku, False)))
        elif ku in _FLOAT_KEYS:
            cfg[ku] = clean_num(v, float(DEFAULT_CONFIG.get(ku, 0.0)))
        else:
            cfg[ku] = clean_str(v) if v is not None else DEFAULT_CONFIG.get(ku, "")

    # Ensure sensible fallbacks
    if not cfg.get("DATE_BASIS"):
        cfg["DATE_BASIS"] = "Ticket Entry"
    if not cfg.get("FLOOR_PREFIX_MAP"):
        cfg["FLOOR_PREFIX_MAP"] = DEFAULT_CONFIG["FLOOR_PREFIX_MAP"]
    return cfg


def parse_exclude_set(exclude_str: Any) -> set[str]:
    if not exclude_str:
        return set()
    return {
        part.strip().upper()
        for part in str(exclude_str).split(",")
        if part.strip()
    }


def parse_prefix_map(val: Any) -> Dict[str, str]:
    """Parse prefix map from dict, floor_master list, or 'B=Basement, G=Ground Floor' string."""
    result: Dict[str, str] = {}
    if isinstance(val, dict):
        for k, v in val.items():
            ku = clean_str(k).upper()
            vu = clean_str(v)
            if ku and vu:
                result[ku] = vu
        return result
    if isinstance(val, list):
        for row in val:
            if isinstance(row, dict):
                pref = clean_str(row.get("prefix")).upper()
                fl = clean_str(row.get("floor"))
                if pref and fl:
                    # Support comma-separated prefixes in one floor_master row
                    for p in pref.split(","):
                        ps = p.strip().upper()
                        if ps:
                            result[ps] = fl
        return result
    if isinstance(val, str):
        for item in val.split(","):
            if "=" in item:
                p, f = item.split("=", 1)
                ps = p.strip().upper()
                fs = f.strip()
                if ps and fs:
                    result[ps] = fs
    return result


def build_prefix_map_str(floor_master_rows: List[Dict[str, Any]]) -> str:
    """Serialize floor_master rows into canonical FLOOR_PREFIX_MAP string."""
    parts = []
    for row in floor_master_rows:
        pref = clean_str(row.get("prefix")).upper()
        fl = clean_str(row.get("floor"))
        if pref and fl:
            for p in pref.split(","):
                ps = p.strip().upper()
                if ps:
                    parts.append(f"{ps}={fl}")
    return ", ".join(parts)


def bin_to_floor(bin_loc: Any, prefix_map: Dict[str, str]) -> str:
    """Map a bin location to a floor using longest-prefix-first matching."""
    b = clean_str(bin_loc).upper()
    if not b:
        return "Unmapped"
    sorted_prefixes = sorted(prefix_map.keys(), key=len, reverse=True)
    for pref in sorted_prefixes:
        if pref and b.startswith(pref):
            return prefix_map[pref]
    return f"Other ({b[0]})"


def parse_date_key(v: Any) -> str:
    """
    Parse datetime/date, Excel serial (20000-80000), ISO YYYY-MM-DD,
    or DD/MM/YYYY / DD-MM-YYYY / DD.MM.YYYY -> 'YYYY-MM-DD' (or '' if invalid).
    """
    if is_blank(v):
        return ""

    # Native Python date / datetime / pandas Timestamp
    if isinstance(v, (datetime, pd.Timestamp)):
        if pd.isna(v):
            return ""
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")

    # Numeric Excel serial date
    if isinstance(v, (int, float, np.integer, np.floating)):
        fv = float(v)
        if not math.isnan(fv) and 20000 <= fv <= 80000:
            d = _EXCEL_EPOCH + timedelta(days=int(math.floor(fv)))
            return d.strftime("%Y-%m-%d")
        return ""

    s = str(v).strip()
    if not s or s.lower() in ("nan", "nat", "none", "-", "—"):
        return ""

    # Numeric string Excel serial date
    if _RE_NUM_STR.match(s):
        try:
            fv = float(s)
            if 20000 <= fv <= 80000:
                d = _EXCEL_EPOCH + timedelta(days=int(math.floor(fv)))
                return d.strftime("%Y-%m-%d")
        except ValueError:
            pass
        return ""

    # ISO YYYY-MM-DD (or YYYY/MM/DD) with optional time
    m_iso = _RE_ISO.match(s)
    if m_iso:
        y, mo, da = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        try:
            return date(y, mo, da).strftime("%Y-%m-%d")
        except ValueError:
            return ""

    # DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY with optional time
    m_dmy = _RE_DMY.match(s)
    if m_dmy:
        da, mo, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        if y < 100:
            y += 2000 if y < 70 else 1900
        try:
            return date(y, mo, da).strftime("%Y-%m-%d")
        except ValueError:
            # Handle rare MM/DD/YYYY edge if day > 12 isn't the issue
            return ""

    # Last-resort pandas parser (dayfirst=True for Indian date formats)
    try:
        ts = pd.to_datetime(s, dayfirst=True, errors="coerce")
        if pd.notna(ts):
            return ts.strftime("%Y-%m-%d")
    except Exception:
        pass
    return ""


def month_key(date_key: str) -> str:
    """Return 'YYYY-MM' from 'YYYY-MM-DD'."""
    if not date_key or len(date_key) < 7:
        return ""
    return date_key[:7]


def fmt_inr(val: Any) -> str:
    """Format a number as Indian Rupees with Indian digit grouping (e.g. ₹12,34,567)."""
    n = js_round(clean_num(val, 0.0))
    neg = n < 0
    s = str(abs(n))
    if len(s) > 3:
        last3 = s[-3:]
        rest = s[:-3]
        groups = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        groups.reverse()
        s = ",".join(groups) + "," + last3
    return f"-₹{s}" if neg else f"₹{s}"


def find_matching_col(columns: List[str], candidates: List[str]) -> Optional[str]:
    """Return the first actual column name whose normalized form matches any candidate."""
    norm_to_orig = {norm_header(c): c for c in columns}
    for cand in candidates:
        nc = norm_header(cand)
        if nc in norm_to_orig:
            return norm_to_orig[nc]
    # Also try stripping dots/underscores
    loose_map = {re.sub(r"[._\s]+", "", norm_header(c)): c for c in columns}
    for cand in candidates:
        lc = re.sub(r"[._\s]+", "", norm_header(cand))
        if lc in loose_map:
            return loose_map[lc]
    return None


def _to_dataframe(data: Any) -> pd.DataFrame:
    if isinstance(data, pd.DataFrame):
        return data
    if isinstance(data, list):
        return pd.DataFrame(data) if data else pd.DataFrame()
    return pd.DataFrame()


def _normalize_raw_dataframe(raw_df: pd.DataFrame) -> Tuple[pd.DataFrame, List[str]]:
    """Rename raw columns to canonical snake_case and report missing required columns."""
    if raw_df.empty:
        return pd.DataFrame(columns=RAW_COLUMNS), list(REQUIRED_RAW_HEADERS.values())

    rename_map: Dict[str, str] = {}
    mapped_targets = set()
    for col in raw_df.columns:
        nh = norm_header(col)
        target = RAW_HEADER_ALIASES.get(nh)
        if not target:
            loose = nh.replace("_", " ").replace(".", "").strip()
            target = RAW_HEADER_ALIASES.get(loose)
        if target and target not in mapped_targets:
            rename_map[col] = target
            mapped_targets.add(target)

    df = raw_df.rename(columns=rename_map).copy()
    missing_cols = [
        label for key, label in REQUIRED_RAW_HEADERS.items() if key not in df.columns
    ]
    return df, missing_cols


# ---------------------------------------------------------------------------
# Step A: Raw WMS Parser
# ---------------------------------------------------------------------------

def parse_raw(
    raw_input: Any,
    cfg: Dict[str, Any],
    from_date: Optional[str] = None,
    to_date: Optional[str] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    """
    Parse & validate WMS Lifecycle Report rows (raw_data).

    Returns:
        (parsed_rows, dq)
    """
    raw_df = _to_dataframe(raw_input)
    df, missing_cols = _normalize_raw_dataframe(raw_df)

    dq: Dict[str, Any] = {
        "raw_rows": int(len(df)),
        "blank_skipped": 0,
        "dup_removed": 0,
        "bad_date": 0,
        "out_of_range": 0,
        "missing_cols": missing_cols,
        "cancelled": 0,
        "assigned": 0,
        "valid_rows": 0,
    }

    if df.empty:
        return [], dq

    eff_from = parse_date_key(from_date) if from_date else parse_date_key(cfg.get("FROM_DATE", ""))
    eff_to = parse_date_key(to_date) if to_date else parse_date_key(cfg.get("TO_DATE", ""))
    use_billing_date = str(cfg.get("DATE_BASIS", "Ticket Entry")).strip().lower().startswith("b")
    remove_dups = bool(cfg.get("REMOVE_DUPLICATE_TICKETS", True))
    exclude_set = parse_exclude_set(cfg.get("EXCLUDE_NAMES", ""))

    def _clean_name(val: Any) -> str:
        s = clean_str(val)
        if not s or s.upper() in exclude_set:
            return ""
        return s

    # Extract column lists directly (5x-10x faster than to_dict("records"))
    n_rows = len(df)
    cols = set(df.columns)
    _empty = [""] * n_rows
    _col = lambda k: df[k].tolist() if k in cols else _empty

    c_ticket_no = _col("ticket_no")
    c_entry_time = _col("ticket_entry_time")
    c_bill_time = _col("billing_time")
    c_date = _col("date")
    c_order_no = _col("order_no")
    c_party_name = _col("party_name")
    c_bill_no = _col("bill_no")
    c_pick_qty = _col("pick_qty")
    c_billed_qty = _col("billed_qty")
    c_inv_amt = _col("invoice_amount")
    c_status = _col("picking_status")
    c_picker = _col("picker_name")
    c_checker = _col("checker_name")
    c_helper = _col("helper_name")
    c_binner = _col("binner_name")
    c_floor = _col("floor")

    # Local memoization caches (huge speedup on repeated timestamps/keys/names)
    date_cache: Dict[Any, str] = {}
    key_cache: Dict[Any, str] = {}
    name_cache: Dict[Any, str] = {}

    def _date_fast(v: Any) -> str:
        try:
            cached = date_cache.get(v)
            if cached is not None:
                return cached
            res = parse_date_key(v)
            date_cache[v] = res
            return res
        except TypeError:
            return parse_date_key(v)

    def _key_fast(v: Any) -> str:
        try:
            cached = key_cache.get(v)
            if cached is not None:
                return cached
            res = norm_key(v)
            key_cache[v] = res
            return res
        except TypeError:
            return norm_key(v)

    def _name_fast(v: Any) -> str:
        try:
            cached = name_cache.get(v)
            if cached is not None:
                return cached
            res = _clean_name(v)
            name_cache[v] = res
            return res
        except TypeError:
            return _clean_name(v)

    # Filter out completely blank rows (keep indices)
    non_blank_idx: List[int] = []
    for i in range(n_rows):
        if not clean_str(c_ticket_no[i]) and not clean_str(c_entry_time[i]):
            dq["blank_skipped"] += 1
            continue
        non_blank_idx.append(i)

    # Deduplicate by TICKET NO (last row wins), preserving order of blank tickets
    if remove_dups and non_blank_idx:
        last_idx_by_ticket: Dict[str, int] = {}
        ticket_keys: Dict[int, str] = {}
        for i in non_blank_idx:
            tk = _key_fast(c_ticket_no[i])
            if tk:
                last_idx_by_ticket[tk] = i
                ticket_keys[i] = tk
        working_idx: List[int] = []
        for i in non_blank_idx:
            tk = ticket_keys.get(i, "")
            if tk:
                if last_idx_by_ticket[tk] == i:
                    working_idx.append(i)
                else:
                    dq["dup_removed"] += 1
            else:
                working_idx.append(i)
    else:
        working_idx = non_blank_idx

    parsed_rows: List[Dict[str, Any]] = []
    for i in working_idx:
        entry_raw = c_entry_time[i]
        bill_time_raw = c_bill_time[i]

        if use_billing_date:
            dkey = _date_fast(bill_time_raw) or _date_fast(entry_raw)
        else:
            dkey = _date_fast(entry_raw)

        # Fallback to 'date' column only if primary columns are both missing/empty
        if not dkey and not clean_str(entry_raw) and not clean_str(bill_time_raw):
            dkey = _date_fast(c_date[i])

        if not dkey:
            dq["bad_date"] += 1
            continue

        if (eff_from and dkey < eff_from) or (eff_to and dkey > eff_to):
            dq["out_of_range"] += 1
            continue

        status_raw = clean_str(c_status[i])
        status_lower = status_raw.lower()
        if status_lower == "cancelled":
            dq["cancelled"] += 1
        elif status_lower == "assigned":
            dq["assigned"] += 1

        bill_no_s = clean_str(c_bill_no[i])
        parsed_rows.append(
            {
                "work_date": dkey,
                "month": dkey[:7],
                "ticket_no": clean_str(c_ticket_no[i]),
                "order_no": clean_str(c_order_no[i]),
                "party_name": clean_str(c_party_name[i]),
                "bill_no": bill_no_s,
                "bill_key": _key_fast(bill_no_s) if bill_no_s else "",
                "pick_qty": clean_num(c_pick_qty[i], 0.0),
                "billed_qty": clean_num(c_billed_qty[i], 0.0),
                "invoice_amount": clean_num(c_inv_amt[i], 0.0),
                "picking_status": status_raw,
                "picker_name": _name_fast(c_picker[i]),
                "checker_name": _name_fast(c_checker[i]),
                "helper_name": _name_fast(c_helper[i]),
                "binner_name": _name_fast(c_binner[i]),
                "floor": clean_str(c_floor[i]),
            }
        )

    dq["valid_rows"] = len(parsed_rows)
    return parsed_rows, dq


# ---------------------------------------------------------------------------
# Step B: Floor-Wise Lookup & Binner Payout
# ---------------------------------------------------------------------------

def build_stock_index(stock_input: Any) -> Dict[str, str]:
    """Build reusable part_key -> bin_location dict (root_part_num fallback without overwriting)."""
    stock_df = _to_dataframe(stock_input)
    part_to_bin: Dict[str, str] = {}
    if stock_df.empty:
        return part_to_bin

    s_cols = list(stock_df.columns)
    c_part = find_matching_col(s_cols, ["PART NUM", "PART NO", "PART NO.", "part_num", "part_no"])
    c_root = find_matching_col(s_cols, ["ROOT PART NUM", "ROOT PART NO", "root_part_num"])
    c_bin = find_matching_col(s_cols, ["BIN LOCATION", "BIN", "bin_location"])
    if not c_bin or (not c_part and not c_root):
        return part_to_bin

    parts_arr = stock_df[c_part].tolist() if c_part else [None] * len(stock_df)
    roots_arr = stock_df[c_root].tolist() if c_root else [None] * len(stock_df)
    bins_arr = stock_df[c_bin].tolist()
    key_cache: Dict[Any, str] = {}

    def _k(v: Any) -> str:
        c = key_cache.get(v)
        if c is not None:
            return c
        r = norm_key(v)
        key_cache[v] = r
        return r

    for p_val, b_val in zip(parts_arr, bins_arr):
        if p_val is None or b_val is None:
            continue
        pk = _k(p_val)
        if pk and pk not in part_to_bin:
            bv = clean_str(b_val)
            if bv:
                part_to_bin[pk] = bv

    for r_val, b_val in zip(roots_arr, bins_arr):
        if r_val is None or b_val is None:
            continue
        rk = _k(r_val)
        if rk and rk not in part_to_bin:
            bv = clean_str(b_val)
            if bv:
                part_to_bin[rk] = bv

    return part_to_bin


def compute_floor_lookup(
    parsed_rows: List[Dict[str, Any]],
    bill_input: Any,
    transfer_input: Any,
    stock_input: Any,
    cfg: Dict[str, Any],
    floor_config_rows: Optional[List[Dict[str, Any]]] = None,
    floor_master_rows: Optional[List[Dict[str, Any]]] = None,
    binner_rows: Optional[List[Dict[str, Any]]] = None,
    stock_index: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """
    Reconcile WMS day-wise bill totals with Bill Detail + Stock Transfer + Stock/Bin Master
    to compute Day-Wise & Floor-Wise Pool Status, Floor Pool Summary, and Binner Equal Split.
    """
    count_cancelled = bool(cfg.get("COUNT_CANCELLED_IN_PICK", True))
    min_ratio = float(cfg.get("PICKER_MIN_RATIO", 0.85))
    default_floor_rate = float(cfg.get("FLOOR_RATE", 0.25))

    # Build prefix map (prefer floor_master table, fallback to config FLOOR_PREFIX_MAP)
    prefix_map = parse_prefix_map(floor_master_rows) if floor_master_rows else {}
    if not prefix_map:
        prefix_map = parse_prefix_map(cfg.get("FLOOR_PREFIX_MAP", DEFAULT_CONFIG["FLOOR_PREFIX_MAP"]))

    # Build configured floors list & rule dict
    fc_source = floor_config_rows if floor_config_rows else DEFAULT_FLOOR_CONFIG
    configured_floors: List[str] = []
    floor_rules: Dict[str, Dict[str, Any]] = {}
    for row in fc_source:
        fl = clean_str(row.get("floor"))
        if not fl or fl in floor_rules:
            continue
        configured_floors.append(fl)
        floor_rules[fl] = {
            "floor": fl,
            "rate": clean_num(row.get("rate"), 0.0),
            "min_qty": clean_num(row.get("min_qty"), 0.0),
            "share_pct": clean_num(row.get("share_pct"), 0.0),
            "notes": clean_str(row.get("notes", "")),
        }

    # Group binners by floor (preserving insertion order, excluding blank names)
    exclude_set = parse_exclude_set(cfg.get("EXCLUDE_NAMES", ""))
    binners_by_floor: Dict[str, List[str]] = defaultdict(list)
    if binner_rows:
        seen_by_floor: Dict[str, set[str]] = defaultdict(set)
        for row in binner_rows:
            fl = clean_str(row.get("floor"))
            bn = clean_str(row.get("binner_name"))
            if not fl or not bn or bn.upper() in exclude_set:
                continue
            bn_key = bn.upper()
            if bn_key not in seen_by_floor[fl]:
                seen_by_floor[fl].add(bn_key)
                binners_by_floor[fl].append(bn)

    # 1. WMS Day Map (Single Source of Truth)
    day_map: Dict[str, Dict[str, Any]] = {}
    bill_set: set[str] = set()

    for r in parsed_rows:
        d = r["work_date"]
        dm = day_map.get(d)
        if dm is None:
            dm = {
                "pick": 0.0,
                "billed": 0.0,
                "bills": defaultdict(float),
                "pick_bills": defaultdict(float),
            }
            day_map[d] = dm

        status_l = r["picking_status"].strip().lower()
        pick_counts = count_cancelled or (status_l not in ("cancelled", "assigned"))
        pick_v = r["pick_qty"] if pick_counts else 0.0
        billed_v = r["billed_qty"]

        dm["pick"] += pick_v
        dm["billed"] += billed_v

        bk = r["bill_key"]
        if bk:
            bill_set.add(bk)
            dm["bills"][bk] += billed_v
            dm["pick_bills"][bk] += pick_v

    # 2. Stock Lookup (reuse pre-built index when cached)
    part_to_bin = stock_index if stock_index is not None else build_stock_index(stock_input)

    # 3. Combined Bill + Stock Transfer Lookup (with memoized key & floor caches)
    bill_floor_qty: Dict[str, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    bill_tot_qty: Dict[str, float] = defaultdict(float)
    unmapped_qty = 0.0
    unmapped_parts: set[str] = set()
    other_floor_qty: Dict[str, float] = defaultdict(float)
    source_bill_rows = 0
    source_transfer_rows = 0

    key_cache: Dict[Any, str] = {}
    floor_cache: Dict[str, str] = {}
    sorted_prefixes = sorted(prefix_map.keys(), key=len, reverse=True)

    def _k_fast(v: Any) -> str:
        c = key_cache.get(v)
        if c is not None:
            return c
        r = norm_key(v)
        key_cache[v] = r
        return r

    def _bin_floor_fast(bin_loc: str) -> str:
        c = floor_cache.get(bin_loc)
        if c is not None:
            return c
        b = bin_loc.strip().upper()
        if not b:
            res = "Unmapped"
        else:
            res = f"Other ({b[0]})"
            for pref in sorted_prefixes:
                if pref and b.startswith(pref):
                    res = prefix_map[pref]
                    break
        floor_cache[bin_loc] = res
        return res

    def _consume_detail_df(df: pd.DataFrame) -> int:
        nonlocal unmapped_qty
        if df.empty or not bill_set:
            return 0
        cols = list(df.columns)
        c_doc = find_matching_col(cols, ["DOC NO.", "DOC NO", "DOCUMENT NUM", "BILL NO", "BILL NO.", "doc_no"])
        c_part = find_matching_col(cols, ["PART NO.", "PART NUM", "PART NO", "part_no", "part_num"])
        c_qty = find_matching_col(cols, ["NET RETAIL QTY", "BILL QTY.", "BILL QTY", "QTY", "bill_qty"])
        if not c_doc or not c_part:
            return 0

        docs = df[c_doc].tolist()
        parts = df[c_part].tolist()
        qtys = df[c_qty].tolist() if c_qty else [1.0] * len(df)
        matched_rows = 0

        for d_val, p_val, q_val in zip(docs, parts, qtys):
            if d_val is None:
                continue
            dk = _k_fast(d_val)
            if not dk or dk not in bill_set:
                continue
            matched_rows += 1
            qty = clean_num(q_val, 0.0) if c_qty else 1.0
            if qty <= 0:
                continue
            pk = _k_fast(p_val)
            bin_loc = part_to_bin.get(pk, "")
            fl = _bin_floor_fast(bin_loc) if bin_loc else "Unmapped"
            bill_floor_qty[dk][fl] += qty
            bill_tot_qty[dk] += qty
            if fl == "Unmapped":
                unmapped_qty += qty
                if pk:
                    unmapped_parts.add(pk)
            elif fl not in floor_rules:
                other_floor_qty[fl] += qty
        return matched_rows

    bill_df = _to_dataframe(bill_input)
    transfer_df = _to_dataframe(transfer_input)
    source_bill_rows = _consume_detail_df(bill_df)
    source_transfer_rows = _consume_detail_df(transfer_df)

    matched_bills = len([bk for bk in bill_set if bill_tot_qty.get(bk, 0.0) > 0])
    unmatched_bills = len(bill_set) - matched_bills

    # 4. Day-Wise & Floor-Wise Pool Allocation
    day_floor_status: List[Dict[str, Any]] = []
    binner_daily_rows: List[Dict[str, Any]] = []
    binner_split_rows: List[Dict[str, Any]] = []

    floor_agg: Dict[str, Dict[str, Any]] = {
        fl: {
            "floor": fl,
            "rate": floor_rules[fl]["rate"] if floor_rules[fl]["rate"] > 0 else default_floor_rate,
            "min_qty": floor_rules[fl]["min_qty"],
            "share_pct": floor_rules[fl]["share_pct"],
            "binners_count": len(binners_by_floor.get(fl, [])),
            "binners": ", ".join(binners_by_floor.get(fl, [])),
            "working_days": 0,
            "elig_days": 0,
            "pick_qty": 0.0,
            "billed_qty": 0.0,
            "pool_inr": 0,
            "distributed_inr": 0,
        }
        for fl in configured_floors
    }

    min_ratio_pct_label = js_round(min_ratio * 100)
    total_allocated_billed = 0.0
    total_unmatched_billed = 0.0

    for d in sorted(day_map.keys()):
        dm = day_map[d]
        mk = month_key(d)
        wms_pick = dm["pick"]
        wms_billed = dm["billed"]
        ff_ratio = (wms_billed / wms_pick) if wms_pick > 0 else 0.0
        warehouse_ok = (wms_billed > 0) and (ff_ratio >= min_ratio - 1e-12)

        d_floor_billed: Dict[str, float] = defaultdict(float)
        d_floor_pick: Dict[str, float] = defaultdict(float)

        for bk, b_billed in dm["bills"].items():
            b_pick = dm["pick_bills"].get(bk, 0.0)
            tot_q = bill_tot_qty.get(bk, 0.0)
            if tot_q > 0:
                for fl, fq in bill_floor_qty[bk].items():
                    weight = fq / tot_q
                    d_floor_billed[fl] += b_billed * weight
                    d_floor_pick[fl] += b_pick * weight
                total_allocated_billed += b_billed
            else:
                total_unmatched_billed += b_billed

        for fl in configured_floors:
            rule = floor_rules[fl]
            floor_billed = js_round(d_floor_billed.get(fl, 0.0))
            floor_pick = js_round(d_floor_pick.get(fl, 0.0))
            floor_ff_ratio = (floor_billed / floor_pick) if floor_pick > 0 else 0.0
            floor_rate = rule["rate"] if rule["rate"] > 0 else default_floor_rate
            min_qty = rule["min_qty"]
            min_qty_ok = (not min_qty) or (floor_billed >= min_qty)
            floor_ff_ok = (floor_billed > 0) and (floor_ff_ratio >= min_ratio - 1e-12)
            floor_ok = floor_ff_ok and min_qty_ok
            floor_pool = js_round(floor_billed * floor_rate) if floor_ok else 0

            if floor_ok:
                status_msg = "Eligible"
            elif floor_billed <= 0:
                status_msg = "No floor qty"
            elif not floor_ff_ok:
                status_msg = f"FF% below {min_ratio_pct_label}%"
            else:
                status_msg = f"Qty below {int(min_qty)}"

            f_binners = binners_by_floor.get(fl, [])
            num_binners = len(f_binners)
            equal_share = js_round(floor_pool / num_binners) if num_binners > 0 else 0
            distributed = equal_share * num_binners if num_binners > 0 else 0

            day_floor_status.append(
                {
                    "date": d,
                    "month": mk,
                    "floor": fl,
                    "wms_pick": js_round(wms_pick),
                    "wms_billed": js_round(wms_billed),
                    "wms_ff_ratio": ff_ratio,
                    "floor_pick": floor_pick,
                    "floor_billed": floor_billed,
                    "floor_ff_ratio": floor_ff_ratio,
                    "rate": floor_rate,
                    "min_qty": int(min_qty),
                    "warehouse_ok": warehouse_ok,
                    "floor_ok": floor_ok,
                    "floor_pool": floor_pool,
                    "binners_count": num_binners,
                    "per_binner_inr": equal_share,
                    "status": status_msg,
                }
            )

            fa = floor_agg[fl]
            fa["working_days"] += 1
            if floor_ok:
                fa["elig_days"] += 1
            fa["pick_qty"] += floor_pick
            fa["billed_qty"] += floor_billed
            fa["pool_inr"] += floor_pool
            fa["distributed_inr"] += distributed

            if num_binners > 0:
                qty_share = js_round(floor_billed / num_binners)
                pick_share = js_round(floor_pick / num_binners)
                for bname in f_binners:
                    share = equal_share
                    binner_daily_rows.append(
                        {
                            "role": "Binner",
                            "date": d,
                            "month": mk,
                            "name": bname,
                            "floor": fl,
                            "orders": 1 if floor_billed > 0 else 0,
                            "pick": pick_share,
                            "billed": qty_share,
                            "floor_billed": floor_billed,
                            "ratio": floor_ff_ratio,
                            "rate": floor_rate,
                            "eligible": floor_ok,
                            "reason": status_msg,
                            "gross": share,
                            "incentive": share,
                        }
                    )
                    binner_split_rows.append(
                        {
                            "date": d,
                            "month": mk,
                            "floor": fl,
                            "binner_name": bname,
                            "floor_billed": floor_billed,
                            "floor_pool": floor_pool,
                            "num_binners": num_binners,
                            "share_inr": share,
                            "status": status_msg,
                        }
                    )

    total_floor_billed_all = sum(fa["billed_qty"] for fa in floor_agg.values())
    floor_pool_summary = []
    for fa in sorted(floor_agg.values(), key=lambda x: (-x["billed_qty"], -x["pool_inr"], x["floor"])):
        n_b = fa["binners_count"]
        fa["ff_ratio"] = (fa["billed_qty"] / fa["pick_qty"]) if fa["pick_qty"] > 0 else 0.0
        fa["billing_share_pct"] = round((fa["billed_qty"] / total_floor_billed_all) * 100.0, 1) if total_floor_billed_all > 0 else 0.0
        fa["per_binner_total"] = js_round(fa["distributed_inr"] / n_b) if n_b > 0 else 0
        floor_pool_summary.append(fa)

    # Aggregated Binner Split Summary (per floor, binner, month)
    bs_agg: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for row in binner_split_rows:
        key = (row["floor"], row["binner_name"], row["month"])
        acc = bs_agg.get(key)
        if acc is None:
            acc = {
                "floor": row["floor"],
                "binner_name": row["binner_name"],
                "month": row["month"],
                "days": 0,
                "elig_days": 0,
                "floor_billed": 0,
                "total_share_inr": 0,
                "status": "Not eligible",
            }
            bs_agg[key] = acc
        acc["days"] += 1
        if row["status"] == "Eligible":
            acc["elig_days"] += 1
        acc["floor_billed"] += row["floor_billed"]
        acc["total_share_inr"] += row["share_inr"]
        if acc["total_share_inr"] > 0:
            acc["status"] = "Eligible"

    binner_split_summary = sorted(
        bs_agg.values(),
        key=lambda x: (-x["total_share_inr"], x["floor"], x["binner_name"]),
    )

    lookup_stats = {
        "total_wms_bills": len(bill_set),
        "matched_bills": matched_bills,
        "unmatched_bills": unmatched_bills,
        "stock_keys_loaded": len(part_to_bin),
        "source_bill_rows_matched": source_bill_rows,
        "source_transfer_rows_matched": source_transfer_rows,
        "unmapped_qty": js_round(unmapped_qty),
        "unmapped_parts_count": len(unmapped_parts),
        "other_floor_qty": {k: js_round(v) for k, v in other_floor_qty.items()},
        "allocated_billed": js_round(total_allocated_billed),
        "unmatched_billed": js_round(total_unmatched_billed),
        "configured_floors": configured_floors,
        "prefix_map": prefix_map,
    }

    return {
        "day_map": day_map,
        "day_floor_status": day_floor_status,
        "floor_pool_summary": floor_pool_summary,
        "binner_daily_rows": binner_daily_rows,
        "binner_split_rows": binner_split_rows,
        "binner_split_summary": binner_split_summary,
        "lookup_stats": lookup_stats,
    }


# ---------------------------------------------------------------------------
# Step C: Role-Wise Incentive Engine
# ---------------------------------------------------------------------------

def compute_all(
    parsed_rows: List[Dict[str, Any]],
    floor_result: Dict[str, Any],
    cfg: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Compute daily rows, monthly summaries, near-miss coaching list,
    daily warehouse totals, and executive KPIs.
    """
    count_cancelled = bool(cfg.get("COUNT_CANCELLED_IN_PICK", True))
    picker_min_qty = float(cfg.get("PICKER_MIN_QTY", 200.0))
    picker_min_ratio = float(cfg.get("PICKER_MIN_RATIO", 0.85))
    picker_rate = float(cfg.get("PICKER_RATE", 0.15))
    pool_rate = float(cfg.get("POOL_RATE", 0.12))
    checker_share = float(cfg.get("CHECKER_SHARE", 0.55))
    helper_share = float(cfg.get("HELPER_SHARE", 0.45))
    ch_min_qty = float(cfg.get("CHECKER_HELPER_MIN_QTY", 250.0))
    monthly_gate = bool(cfg.get("MONTHLY_GATE", False))
    picker_monthly_min = float(cfg.get("PICKER_MONTHLY_MIN", 7000.0))

    checker_rate = pool_rate * checker_share
    helper_rate = pool_rate * helper_share
    min_ratio_pct_label = js_round(picker_min_ratio * 100)

    # Aggregate raw rows per (role, date, name)
    buckets: Dict[Tuple[str, str, str], Dict[str, Any]] = {}

    def _add_to_bucket(role: str, d: str, m: str, name: str, pick_v: float, billed_v: float, fl: str) -> None:
        if not name:
            return
        key = (role, d, name)
        acc = buckets.get(key)
        if acc is None:
            acc = {
                "role": role,
                "date": d,
                "month": m,
                "name": name,
                "orders": 0,
                "pick": 0.0,
                "billed": 0.0,
                "floors": set(),
            }
            buckets[key] = acc
        acc["orders"] += 1
        acc["pick"] += pick_v
        acc["billed"] += billed_v
        if fl:
            acc["floors"].add(fl)

    for r in parsed_rows:
        d = r["work_date"]
        m = r["month"]
        status_l = r["picking_status"].strip().lower()
        pick_counts = count_cancelled or (status_l not in ("cancelled", "assigned"))
        pick_v = r["pick_qty"] if pick_counts else 0.0
        billed_v = r["billed_qty"]
        fl = r.get("floor", "")

        _add_to_bucket("Picker", d, m, r["picker_name"], pick_v, billed_v, fl)
        _add_to_bucket("Checker", d, m, r["checker_name"], pick_v, billed_v, fl)
        _add_to_bucket("Helper", d, m, r["helper_name"], pick_v, billed_v, fl)

    daily_rows: List[Dict[str, Any]] = []
    for acc in buckets.values():
        role = acc["role"]
        pick = acc["pick"]
        billed = acc["billed"]
        ratio = (billed / pick) if pick > 0 else 0.0
        floor_label = ", ".join(sorted(acc["floors"])) if acc["floors"] else ""

        if role == "Picker":
            qty_ok = billed >= picker_min_qty
            ff_ok = ratio >= picker_min_ratio - 1e-12
            eligible = qty_ok and ff_ok
            rate = picker_rate
            if eligible:
                reason = "Eligible"
            elif not qty_ok and not ff_ok:
                reason = "Qty & FF% low"
            elif not qty_ok:
                reason = f"Qty < {int(picker_min_qty)}"
            else:
                reason = f"FF% < {min_ratio_pct_label}%"
            gross = js_round(billed * rate)
            incentive = gross if eligible else 0
        elif role == "Checker":
            eligible = billed >= ch_min_qty
            rate = checker_rate
            reason = "Eligible" if eligible else f"Qty < {int(ch_min_qty)}"
            gross = js_round(billed * rate)
            incentive = gross if eligible else 0
        else:  # Helper
            eligible = billed >= ch_min_qty
            rate = helper_rate
            reason = "Eligible" if eligible else f"Qty < {int(ch_min_qty)}"
            gross = js_round(billed * rate)
            incentive = gross if eligible else 0

        daily_rows.append(
            {
                "role": role,
                "date": acc["date"],
                "month": acc["month"],
                "name": acc["name"],
                "floor": floor_label,
                "orders": acc["orders"],
                "pick": js_round(pick),
                "billed": js_round(billed),
                "ratio": ratio,
                "rate": rate,
                "eligible": eligible,
                "reason": reason,
                "gross": gross,
                "incentive": incentive,
            }
        )

    # Inject Binner daily rows from Step B
    binner_daily = floor_result.get("binner_daily_rows", [])
    for br in binner_daily:
        daily_rows.append(dict(br))

    daily_rows.sort(key=lambda x: (x["date"], x["role"], -x["incentive"], x["name"]))

    # Monthly Summary grouped by (role, name, month)
    monthly_buckets: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for dr in daily_rows:
        key = (dr["role"], dr["name"], dr["month"])
        acc = monthly_buckets.get(key)
        if acc is None:
            acc = {
                "role": dr["role"],
                "name": dr["name"],
                "month": dr["month"],
                "floors": set(),
                "orders": 0,
                "days": 0,
                "elig_days": 0,
                "pick": 0.0,
                "billed": 0.0,
                "rate": dr["rate"],
                "gross": 0.0,
                "incentive": 0.0,
            }
            monthly_buckets[key] = acc
        if dr.get("floor"):
            for part in str(dr["floor"]).split(","):
                ps = part.strip()
                if ps:
                    acc["floors"].add(ps)
        acc["orders"] += dr["orders"]
        acc["days"] += 1
        if dr["eligible"]:
            acc["elig_days"] += 1
        acc["pick"] += dr["pick"]
        acc["billed"] += dr["billed"]
        acc["gross"] += dr["gross"]
        acc["incentive"] += dr["incentive"]

    monthly_rows: List[Dict[str, Any]] = []
    for acc in monthly_buckets.values():
        role = acc["role"]
        pick = acc["pick"]
        billed = acc["billed"]
        ratio = (billed / pick) if pick > 0 else 0.0
        gross = js_round(acc["gross"])
        incentive = js_round(acc["incentive"])

        if role == "Picker" and monthly_gate:
            gate_ok = (billed >= picker_monthly_min) and (acc["elig_days"] >= 1)
            if not gate_ok:
                incentive = 0
                status = f"Gate failed (< {int(picker_monthly_min)})"
            else:
                status = "Eligible" if incentive > 0 else "Not eligible"
        else:
            status = "Eligible" if incentive > 0 else "Not eligible"

        monthly_rows.append(
            {
                "role": role,
                "name": acc["name"],
                "month": acc["month"],
                "floor": ", ".join(sorted(acc["floors"])) if acc["floors"] else "",
                "orders": acc["orders"],
                "days": acc["days"],
                "elig_days": acc["elig_days"],
                "pick": js_round(pick),
                "billed": js_round(billed),
                "ratio": ratio,
                "rate": acc["rate"],
                "gross": gross,
                "incentive": incentive,
                "eligible": status == "Eligible",
                "status": status,
            }
        )

    monthly_rows.sort(key=lambda x: (x["role"], -x["incentive"], x["name"], x["month"]))

    # Near-Miss Coaching List (Pickers not eligible, billed >= 80% of min, reason != 'Qty & FF% low', top 40)
    near_miss_threshold = picker_min_qty * 0.8
    near_miss: List[Dict[str, Any]] = []
    for dr in daily_rows:
        if (
            dr["role"] == "Picker"
            and not dr["eligible"]
            and dr["billed"] >= near_miss_threshold
            and dr["reason"] != "Qty & FF% low"
        ):
            gap_qty = max(0, js_round(picker_min_qty - dr["billed"]))
            gap_ff = max(0.0, (picker_min_ratio - dr["ratio"]) * 100.0)
            near_miss.append(
                {
                    "date": dr["date"],
                    "month": dr["month"],
                    "name": dr["name"],
                    "floor": dr.get("floor", ""),
                    "pick": dr["pick"],
                    "billed": dr["billed"],
                    "ratio": dr["ratio"],
                    "reason": dr["reason"],
                    "gap_qty": gap_qty,
                    "gap_ff_pct": round(gap_ff, 1),
                    "potential_inr": js_round(dr["billed"] * picker_rate),
                }
            )
    near_miss.sort(key=lambda x: (-x["billed"], x["date"], x["name"]))
    near_miss = near_miss[:40]

    # Daily Warehouse Totals (aligned with WMS day_map as Single Source of Truth)
    day_map = floor_result.get("day_map", {})
    role_by_day: Dict[str, Dict[str, int]] = defaultdict(
        lambda: {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
    )
    for dr in daily_rows:
        role_by_day[dr["date"]][dr["role"]] += dr["incentive"]

    all_days = sorted(set(day_map.keys()) | set(role_by_day.keys()))
    daily_totals: List[Dict[str, Any]] = []
    for d in all_days:
        dm = day_map.get(d, {"pick": 0.0, "billed": 0.0})
        wms_pick = dm["pick"]
        wms_billed = dm["billed"]
        rd = role_by_day.get(d, {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0})
        tot = rd["Picker"] + rd["Checker"] + rd["Helper"] + rd["Binner"]
        daily_totals.append(
            {
                "date": d,
                "month": month_key(d),
                "wms_pick": js_round(wms_pick),
                "wms_billed": js_round(wms_billed),
                "ff_ratio": (wms_billed / wms_pick) if wms_pick > 0 else 0.0,
                "picker_inr": rd["Picker"],
                "checker_inr": rd["Checker"],
                "helper_inr": rd["Helper"],
                "binner_inr": rd["Binner"],
                "total_inr": tot,
            }
        )

    # KPI Rollups (using monthly_rows so MONTHLY_GATE is reflected accurately in totals)
    role_pools = {"Picker": 0, "Checker": 0, "Helper": 0, "Binner": 0}
    role_names: Dict[str, set[str]] = {
        "Picker": set(),
        "Checker": set(),
        "Helper": set(),
        "Binner": set(),
    }
    for mr in monthly_rows:
        role_pools[mr["role"]] += mr["incentive"]
        role_names[mr["role"]].add(mr["name"])

    wms_total_pick = sum(dm["pick"] for dm in day_map.values())
    wms_total_billed = sum(dm["billed"] for dm in day_map.values())
    total_pool = sum(role_pools.values())

    # Available filter options
    available_months = sorted({r["month"] for r in daily_rows if r["month"]} | {r["month"] for r in daily_totals if r["month"]})
    available_floors = sorted(
        {
            f.strip()
            for r in daily_rows
            if r.get("floor")
            for f in str(r["floor"]).split(",")
            if f.strip()
        }
        | set(floor_result.get("lookup_stats", {}).get("configured_floors", []))
    )

    kpis = {
        "total_pool": total_pool,
        "picker_pool": role_pools["Picker"],
        "checker_pool": role_pools["Checker"],
        "helper_pool": role_pools["Helper"],
        "binner_pool": role_pools["Binner"],
        "wms_pick": js_round(wms_total_pick),
        "wms_billed": js_round(wms_total_billed),
        "ff_ratio": (wms_total_billed / wms_total_pick) if wms_total_pick > 0 else 0.0,
        "working_days": len(day_map),
        "role_counts": {k: len(v) for k, v in role_names.items()},
    }

    return {
        "daily_rows": daily_rows,
        "monthly_rows": monthly_rows,
        "near_miss": near_miss,
        "daily_totals": daily_totals,
        "kpis": kpis,
        "available_months": available_months,
        "available_floors": available_floors,
        "day_floor_status": floor_result.get("day_floor_status", []),
        "floor_pool_summary": floor_result.get("floor_pool_summary", []),
        "binner_split_rows": floor_result.get("binner_split_rows", []),
        "binner_split_summary": floor_result.get("binner_split_summary", []),
        "lookup_stats": floor_result.get("lookup_stats", {}),
    }


# ---------------------------------------------------------------------------
# Unmapped Parts & Unconfigured Prefix Analyzer (for Fixer View)
# ---------------------------------------------------------------------------

def analyze_unmapped_items(
    parsed_rows: List[Dict[str, Any]],
    bill_input: Any,
    transfer_input: Any,
    stock_input: Any,
    cfg: Dict[str, Any],
    floor_config_rows: Optional[List[Dict[str, Any]]] = None,
    floor_master_rows: Optional[List[Dict[str, Any]]] = None,
    stock_index: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """
    Identify:
      1. Unmapped Parts (in active WMS bills, missing from stock_data or blank bin_location)
      2. Unconfigured Bin Prefixes (bin exists in stock_data, prefix not mapped in floor_master)
    """
    prefix_map = parse_prefix_map(floor_master_rows) if floor_master_rows else {}
    if not prefix_map:
        prefix_map = parse_prefix_map(cfg.get("FLOOR_PREFIX_MAP", DEFAULT_CONFIG["FLOOR_PREFIX_MAP"]))

    fc_source = floor_config_rows if floor_config_rows else DEFAULT_FLOOR_CONFIG
    configured_floors = {clean_str(r.get("floor")) for r in fc_source if clean_str(r.get("floor"))}

    bill_set = {r["bill_key"] for r in parsed_rows if r.get("bill_key")}
    part_to_bin = stock_index if stock_index is not None else build_stock_index(stock_input)

    # Track parts present with a blank bin vs totally absent in stock_data
    stock_df = _to_dataframe(stock_input)
    stock_blank_keys: set[str] = set()
    if not stock_df.empty:
        c_p = find_matching_col(list(stock_df.columns), ["PART NUM", "PART NO", "PART NO.", "part_num", "part_no"])
        if c_p:
            for pv in stock_df[c_p].tolist():
                if pv is None:
                    continue
                pk = norm_key(pv)
                if pk and pk not in part_to_bin:
                    stock_blank_keys.add(pk)

    unmapped_agg: Dict[str, Dict[str, Any]] = {}
    prefix_agg: Dict[str, Dict[str, Any]] = {}
    sorted_prefixes = sorted(prefix_map.keys(), key=len, reverse=True)
    key_cache: Dict[Any, str] = {}

    def _k_fast(v: Any) -> str:
        c = key_cache.get(v)
        if c is not None:
            return c
        r = norm_key(v)
        key_cache[v] = r
        return r

    def _scan(df: pd.DataFrame) -> None:
        if df.empty or not bill_set:
            return
        cols = list(df.columns)
        c_doc = find_matching_col(cols, ["DOC NO.", "DOC NO", "DOCUMENT NUM", "BILL NO", "BILL NO.", "doc_no"])
        c_part = find_matching_col(cols, ["PART NO.", "PART NUM", "PART NO", "part_no", "part_num"])
        c_qty = find_matching_col(cols, ["NET RETAIL QTY", "BILL QTY.", "BILL QTY", "QTY", "bill_qty"])
        if not c_doc or not c_part:
            return

        docs = df[c_doc].tolist()
        parts = df[c_part].tolist()
        qtys = df[c_qty].tolist() if c_qty else [1.0] * len(df)

        for d_val, p_val, q_val in zip(docs, parts, qtys):
            if d_val is None or p_val is None:
                continue
            dk = _k_fast(d_val)
            if not dk or dk not in bill_set:
                continue
            qty = clean_num(q_val, 0.0) if c_qty else 1.0
            if qty <= 0:
                continue
            p_display = clean_str(p_val)
            pk = _k_fast(p_val)
            if not pk:
                continue
            bin_loc = part_to_bin.get(pk, "")
            if not bin_loc:
                acc = unmapped_agg.get(pk)
                if acc is None:
                    acc = {
                        "part_no": p_display,
                        "qty": 0.0,
                        "bills": set(),
                        "issue": "Blank Bin in Stock" if pk in stock_blank_keys else "Missing in Stock Master",
                        "new_bin": "",
                    }
                    unmapped_agg[pk] = acc
                acc["qty"] += qty
                acc["bills"].add(dk)
            else:
                b_up = bin_loc.strip().upper()
                matched_floor = None
                for pref in sorted_prefixes:
                    if pref and b_up.startswith(pref):
                        matched_floor = prefix_map[pref]
                        break
                if matched_floor is None or matched_floor not in configured_floors:
                    p_char = b_up[0]
                    label = f"Other ({p_char})" if matched_floor is None else matched_floor
                    pacc = prefix_agg.get(p_char)
                    if pacc is None:
                        pacc = {
                            "prefix": p_char,
                            "floor_label": label,
                            "qty": 0.0,
                            "parts": set(),
                            "sample_bins": set(),
                        }
                        prefix_agg[p_char] = pacc
                    pacc["qty"] += qty
                    pacc["parts"].add(pk)
                    if len(pacc["sample_bins"]) < 5:
                        pacc["sample_bins"].add(b_up)

    _scan(_to_dataframe(bill_input))
    _scan(_to_dataframe(transfer_input))

    unmapped_parts = [
        {
            "part_no": v["part_no"],
            "qty": js_round(v["qty"]),
            "bill_count": len(v["bills"]),
            "issue": v["issue"],
            "new_bin": "",
        }
        for v in unmapped_agg.values()
    ]
    unmapped_parts.sort(key=lambda x: (-x["qty"], -x["bill_count"], x["part_no"]))

    unconfigured_prefixes = [
        {
            "prefix": v["prefix"],
            "floor_label": v["floor_label"],
            "qty": js_round(v["qty"]),
            "parts_count": len(v["parts"]),
            "sample_bins": ", ".join(sorted(v["sample_bins"])),
        }
        for v in prefix_agg.values()
    ]
    unconfigured_prefixes.sort(key=lambda x: (-x["qty"], x["prefix"]))

    unmapped_qty = sum(r["qty"] for r in unmapped_parts)
    unconfigured_qty = sum(r["qty"] for r in unconfigured_prefixes)

    return {
        "unmapped_parts": unmapped_parts,
        "unconfigured_prefixes": unconfigured_prefixes,
        "summary": {
            "unmapped_qty": unmapped_qty,
            "unmapped_parts_count": len(unmapped_parts),
            "unconfigured_qty": unconfigured_qty,
            "unconfigured_prefixes_count": len(unconfigured_prefixes),
            "total_recoverable_qty": unmapped_qty + unconfigured_qty,
        },
    }
