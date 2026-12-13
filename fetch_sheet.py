"""
Fetch restaurant performance data from Google Sheets and generate:
  - latest_week.json
  - latest_week.csv
  - latest_dashboard.html (with embedded tab switcher + vs Target column)
"""

import argparse
import json
import re
import unicodedata
import webbrowser
from pathlib import Path
from typing import Any

import gspread
import pandas as pd

# --- Configuration ---
CREDENTIALS_FILE = "credentials.json"
SPREADSHEET_NAME = "Kopia Weekly Info"  # Exact Google Sheet title (if shared with service account)
SPREADSHEET_ID = ""  # Optional: paste sheet ID from URL (/d/THIS_ID/edit) as a reliable fallback
SHEET_TAB = ""  # Optional: e.g. "WE 6.12.26"; leave empty to pick latest WE tab automatically
TEMPLATE_HTML = "restaurant_performance_dashboard.html"
OUTPUT_JSON = "latest_week.json"
OUTPUT_CSV = "latest_week.csv"
OUTPUT_HTML = "latest_dashboard.html"
AUTO_OPEN_BROWSER = True

KNOWN_STORES = [
    "Balbriggan",
    "Blackrock",
    "Clondalkin",
    "Clonsaugh",
    "Cork Road",
    "Donabate",
    "O'Connell St",
    "Heuston St",
    "Temple Bar",
    "Kilkenny",
    "Maynooth",
    "Kill North",
    "Waterford",
    "Westmoreland St",
    "Kill South",
]

STORE_ALIASES = {
    "balbriggan": "Balbriggan",
    "blackrock": "Blackrock",
    "clonshaugh": "Clonshaugh",
    "clonshaugh / clondalkin": "Clonshaugh",
    "clondalkin": "Clondalkin",
    "cork rd": "Cork Road",
    "cork road": "Cork Road",
    "donabate": "Donabate",
    "o connell st": "O'Connell St",
    "o connell street": "O'Connell St",
    "oconnell st": "O'Connell St",
    "oconnell street": "O'Connell St",
    "heuston st": "Heuston St",
    "heuston street": "Heuston St",
    "temple bar": "Temple Bar",
    "kilkenny": "Kilkenny",
    "maynooth": "Maynooth",
    "kill north": "Kill North",
    "waterford": "Waterford",
    "westmoreland st": "Westmoreland St",
    "westmoreland street": "Westmoreland St",
    "kill south": "Kill South",
}


def clean_text(value: Any) -> str:
    """Normalize cell values into clean single-line text."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_name(text: Any) -> str:
    """Normalize accents, apostrophes, punctuation, and spacing for label/store matching."""
    if text is None:
        return ""
    decomposed = unicodedata.normalize("NFKD", str(text))
    ascii_only = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    cleaned = ascii_only.lower().replace("’", "'").replace("`", "'").replace("´", "'")
    cleaned = re.sub(r"[^a-z0-9']+", " ", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def to_float(value: Any, default: float = 0.0) -> float:
    """Safely convert sheet cells like '30%', '-7,579', or '' into float."""
    return parse_number(value, default)


def to_int(value: Any, default: int = 0) -> int:
    """Safely convert sheet cells into int."""
    return int(round(to_float(value, float(default))))


def parse_number(value: Any, default: float = 0.0) -> float:
    """Parse currency, percentage, parenthesized negatives, and commas into float."""
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()
    if not text or text in {"-", "—", "N/A", "n/a", "#REF!", "#DIV/0!", "#VALUE!", "#NAME?"}:
        return default

    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()

    cleaned = re.sub(r"[€$£,\s%]", "", text)
    if cleaned.startswith("-"):
        negative = True
        cleaned = cleaned[1:]
    elif cleaned.startswith("+"):
        cleaned = cleaned[1:]

    try:
        num = float(cleaned)
        return -num if negative else num
    except ValueError:
        return default


def canonical_key(text: str) -> str:
    """Normalize store names for matching."""
    lowered = clean_text(text).lower()
    lowered = re.sub(r"[^a-z0-9\s/&-]", " ", lowered)
    return re.sub(r"\s+", " ", lowered).strip()


def match_store_name(cell_value: Any) -> str | None:
    """Return a canonical store name if the cell matches a known store."""
    raw = clean_text(cell_value)
    if not raw:
        return None

    key = canonical_key(raw)
    if key in STORE_ALIASES:
        return STORE_ALIASES[key]

    for store in KNOWN_STORES:
        s_key = canonical_key(store)
        if key == s_key:
            return store

    for store in KNOWN_STORES:
        s_key = canonical_key(store)
        if len(s_key) >= 5 and re.search(rf"\b{re.escape(s_key)}\b", key):
            return store

    return None


def open_spreadsheet(gc: gspread.Client) -> gspread.Spreadsheet:
    """Open spreadsheet by ID if configured, otherwise by spreadsheet title."""
    try:
        if SPREADSHEET_ID.strip():
            return gc.open_by_key(SPREADSHEET_ID.strip())
        return gc.open(SPREADSHEET_NAME)
    except Exception as exc:
        raise RuntimeError(f"Unable to open Google Sheet '{SPREADSHEET_NAME}': {exc}") from exc


def select_worksheet(sh: gspread.Spreadsheet, requested_tab: str = "") -> gspread.Worksheet:
    """Select requested worksheet or default to the latest WE tab."""
    worksheets = sh.worksheets()
    if not worksheets:
        raise RuntimeError("Spreadsheet has no worksheets.")

    if requested_tab:
        for ws in worksheets:
            if ws.title.strip().lower() == requested_tab.strip().lower():
                return ws

    we_tabs = [ws for ws in worksheets if re.search(r"\bwe\b", ws.title, re.IGNORECASE)]
    if we_tabs:
        return we_tabs[-1]
    return worksheets[0]


def detect_store_column(rows: list[list[Any]]) -> int:
    """Find which column contains the most known store names."""
    col_hits: dict[int, int] = {}
    for row in rows:
        for col_idx, cell in enumerate(row):
            if match_store_name(cell):
                col_hits[col_idx] = col_hits.get(col_idx, 0) + 1
    if not col_hits:
        return 8
    return max(col_hits.items(), key=lambda item: item[1])[0]


def detect_column_map(raw_rows: list[list[Any]], store_col: int) -> dict[str, int]:
    """Detect column indices around store_col using header rows and column data profiles."""
    col_map: dict[str, int] = {
        "bonus": max(0, store_col - 7),
        "p4_sales_pct": max(0, store_col - 5),
        "p4_customer": max(0, store_col - 4),
        "p4_labour_gap": max(0, store_col - 3),
        "p4_stock_gap": max(0, store_col - 2),
        "p4_sales": max(0, store_col - 1),
        "weekly_sales": store_col + 1,
        "weekly_variance_pct": store_col + 2,
        "weekly_stock_pct": store_col + 3,
        "weekly_labour_pct": store_col + 4,
        "qsc": store_col + 5,
        "ytd_sales": store_col + 6,
        "ytd_labour_var": store_col + 7,
        "ytd_stock_var": store_col + 8,
        "ytd_labour_gap": store_col + 9,
        "ytd_stock_gap": store_col + 10,
        "target_labour_pct": store_col + 11,
        "ytd_labour_spend": store_col + 12,
        "ytd_labour_pct": 34,  # Column AI (0-indexed: A=0 .. AI=34)
    }

    first_store_idx = next(
        (idx for idx, r in enumerate(raw_rows) if store_col < len(r) and match_store_name(r[store_col])),
        None,
    )
    header_slice = raw_rows[max(0, (first_store_idx or 6) - 5) : (first_store_idx or 10)]

    for row in header_slice:
        for c_idx, cell in enumerate(row):
            h = normalize_name(cell)
            if not h or c_idx == store_col:
                continue
            if h == "bonus":
                col_map["bonus"] = c_idx
            elif h == "qsc" or h.startswith("qsc "):
                col_map["qsc"] = c_idx
            elif c_idx < store_col and ("lab gap" in h or "labour gap" in h):
                col_map["p4_labour_gap"] = c_idx
            elif c_idx < store_col and ("stk gap" in h or "stock gap" in h):
                col_map["p4_stock_gap"] = c_idx
            elif c_idx > store_col and c_idx <= store_col + 2 and "sales" in h and "ytd" not in h:
                col_map["weekly_sales"] = c_idx
            elif c_idx > store_col and ("var" in h or "variance" in h) and "lab" not in h and "stk" not in h and "stock" not in h and "ytd" not in h:
                col_map["weekly_variance_pct"] = c_idx
            elif c_idx > store_col and ("stock" in h or "stk" in h) and "gap" not in h and "var" not in h and "ytd" not in h:
                col_map["weekly_stock_pct"] = c_idx
            elif c_idx > store_col and ("ytd sales" in h or "sales ytd" in h or ("ytd" in h and "sales" in h and "gap" not in h and "var" not in h)):
                col_map["ytd_sales"] = c_idx
            elif c_idx > store_col and ("ytd" in h and ("lab gap" in h or "labour gap" in h)):
                col_map["ytd_labour_gap"] = c_idx
            elif c_idx > store_col and ("ytd" in h and ("stk gap" in h or "stock gap" in h)):
                col_map["ytd_stock_gap"] = c_idx
            elif c_idx > store_col and h.startswith("target"):
                col_map["target_labour_pct"] = c_idx
            elif c_idx == 34:
                col_map["ytd_labour_pct"] = 34
            elif c_idx > store_col and h in ("lab ytd", "labour ytd", "ytd labour", "ytd labour spend"):
                col_map["ytd_labour_spend"] = c_idx

    store_rows = []
    seen = set()
    for r in raw_rows:
        if store_col < len(r):
            sname = match_store_name(r[store_col])
            if sname:
                k = normalize_name(sname)
                if k in seen:
                    break
                seen.add(k)
                store_rows.append(r)

    if store_rows:
        max_c = max(len(r) for r in store_rows)

        ws_col = col_map["weekly_sales"]
        ws_vals = [to_float(r[ws_col]) for r in store_rows if ws_col < len(r)]
        if not ws_vals or not (10000 <= max(abs(v) for v in ws_vals) <= 350000):
            for c in range(store_col + 1, min(max_c, store_col + 6)):
                vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                if vals and 10000 <= max(abs(v) for v in vals) <= 350000 and all(abs(v - round(v)) < 0.02 for v in vals):
                    col_map["weekly_sales"] = c
                    break

        wv_col = col_map["weekly_variance_pct"]
        wv_vals = [to_float(r[wv_col]) for r in store_rows if wv_col < len(r)]
        if not wv_vals or max(abs(v) for v in wv_vals) > 75:
            for c in range(store_col + 1, min(max_c, store_col + 7)):
                if c == col_map["weekly_sales"]:
                    continue
                vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                if vals and 0 < max(abs(v) for v in vals) <= 75:
                    col_map["weekly_variance_pct"] = c
                    break

        wk_stk_col = col_map["weekly_stock_pct"]
        wk_stk_vals = [to_float(r[wk_stk_col]) for r in store_rows if wk_stk_col < len(r)]
        if not wk_stk_vals or max(abs(v) for v in wk_stk_vals) > 15:
            for c in range(store_col + 1, min(max_c, store_col + 8)):
                if c in (col_map["weekly_sales"], col_map["weekly_variance_pct"]):
                    continue
                vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                if vals and 0 < max(abs(v) for v in vals) <= 15:
                    col_map["weekly_stock_pct"] = c
                    break

        ytd_sales_col = col_map["ytd_sales"]
        sales_vals = [to_float(r[ytd_sales_col]) for r in store_rows if ytd_sales_col < len(r)]
        if not sales_vals or max(abs(v) for v in sales_vals) < 200000:
            for c in range(store_col + 5, min(max_c, store_col + 17)):
                vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                if vals and max(abs(v) for v in vals) >= 200000:
                    col_map["ytd_sales"] = c
                    break

        lab_gap_col = col_map["ytd_labour_gap"]
        lab_vals = [to_float(r[lab_gap_col]) for r in store_rows if lab_gap_col < len(r)]
        invalid_lab = (
            lab_gap_col == col_map["ytd_sales"]
            or not lab_vals
            or max(abs(v) for v in lab_vals) < 500
            or max(abs(v) for v in lab_vals) >= 500000
        )
        if invalid_lab:
            for c in range(store_col + 6, min(max_c, store_col + 17)):
                if c == col_map["ytd_sales"]:
                    continue
                vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                if vals and 500 <= max(abs(v) for v in vals) < 500000 and all(abs(v - round(v)) < 0.02 for v in vals):
                    col_map["ytd_labour_gap"] = c
                    break

        stk_gap_col = col_map["ytd_stock_gap"]
        stk_vals = [to_float(r[stk_gap_col]) for r in store_rows if stk_gap_col < len(r)]
        invalid_stk = (
            stk_gap_col in (col_map["ytd_sales"], col_map["ytd_labour_gap"])
            or not stk_vals
            or max(abs(v) for v in stk_vals) < 100
            or max(abs(v) for v in stk_vals) >= 250000
        )
        if invalid_stk:
            for c in range(store_col + 6, min(max_c, store_col + 18)):
                if c in (col_map["ytd_sales"], col_map["ytd_labour_gap"]):
                    continue
                vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                if vals and 100 <= max(abs(v) for v in vals) < 250000 and all(abs(v - round(v)) < 0.02 for v in vals):
                    col_map["ytd_stock_gap"] = c
                    break

        if max_c > 34 and any(34 < len(r) and str(r[34]).strip() != "" for r in store_rows):
            col_map["ytd_labour_pct"] = 34
        else:
            lab_pct_col = col_map["ytd_labour_pct"]
            pct_vals = [to_float(r[lab_pct_col]) for r in store_rows if lab_pct_col < len(r)]
            if not pct_vals or not (10 <= max(pct_vals) <= 60):
                for c in range(max(store_col + 10, col_map["ytd_stock_gap"] + 1), min(max_c, store_col + 19)):
                    vals = [to_float(r[c]) for r in store_rows if c < len(r)]
                    if vals and 15 <= max(vals) <= 50 and min(vals) >= 0:
                        col_map["ytd_labour_pct"] = c
                        break

    return col_map


def parse_rows_dynamically(raw_rows: list[list[Any]], tab_title: str) -> tuple[str, int, list[dict[str, Any]]]:
    """Dynamically locate store column and parse store rows without duplicates or summary rows."""
    week_ending = tab_title
    if len(raw_rows) > 1:
        for cell in raw_rows[1][:6]:
            if cell and str(cell).strip():
                week_ending = str(cell).strip()
                break

    store_col = detect_store_column(raw_rows)
    col_map = detect_column_map(raw_rows, store_col)
    records: list[dict[str, Any]] = []
    seen_stores: set[str] = set()
    found_any_store = False

    for row_idx, r in enumerate(raw_rows):
        r = list(r) + [""] * max(0, max(store_col + 20, 36) - len(r))
        store_name = match_store_name(r[store_col])
        if not store_name:
            if found_any_store and records:
                row_text = " ".join(str(x).strip().lower() for x in r if str(x).strip())
                if any(tok in row_text for tok in ("total", "regional", "summary", "average")):
                    break
            continue

        found_any_store = True
        norm_key = normalize_name(store_name)
        if norm_key in seen_stores:
            break
        seen_stores.add(norm_key)

        qsc_val = str(r[col_map["qsc"]]).strip()
        ai_cell = r[34] if 4 <= row_idx <= 17 else r[col_map["ytd_labour_pct"]]
        target_pct_val = to_float(r[col_map["target_labour_pct"]])
        ytd_lab_pct_val = to_float(ai_cell)
        vs_target_pct = round(ytd_lab_pct_val - target_pct_val, 1)
        if vs_target_pct < 0:
            vs_target_status = "LOWER (GREEN)"
        elif vs_target_pct > 0:
            vs_target_status = "HIGHER (RED)"
        else:
            vs_target_status = "EQUAL"

        records.append({
            "week_ending": week_ending,
            "store": store_name,
            "bonus": to_int(r[col_map["bonus"]]),
            "p4_sales_pct": to_float(r[col_map["p4_sales_pct"]]),
            "p4_customer": to_float(r[col_map["p4_customer"]]),
            "p4_labour_gap": to_float(r[col_map["p4_labour_gap"]]),
            "p4_stock_gap": to_float(r[col_map["p4_stock_gap"]]),
            "p4_sales": to_float(r[col_map["p4_sales"]]),
            "weekly_sales": to_float(r[col_map["weekly_sales"]]),
            "weekly_variance_pct": to_float(r[col_map["weekly_variance_pct"]]),
            "weekly_stock_pct": to_float(r[col_map["weekly_stock_pct"]]),
            "weekly_labour_pct": to_float(r[col_map["weekly_labour_pct"]]),
            "qsc": qsc_val,
            "ytd_sales": to_float(r[col_map["ytd_sales"]]),
            "ytd_labour_var": to_float(r[col_map["ytd_labour_var"]]),
            "ytd_stock_var": to_float(r[col_map["ytd_stock_var"]]),
            "ytd_labour_gap": to_float(r[col_map["ytd_labour_gap"]]),
            "ytd_stock_gap": to_float(r[col_map["ytd_stock_gap"]]),
            "target_labour_pct": target_pct_val,
            "ytd_labour_spend": to_float(r[col_map["ytd_labour_spend"]]),
            "ytd_labour_pct": ytd_lab_pct_val,
            "vs_target_pct": vs_target_pct,
            "vs_target_status": vs_target_status,
        })

    def _qsc_score(q_str: str) -> float:
        parts = [to_float(p, -1.0) for p in str(q_str or "").strip().split(".") if p.strip()]
        valid = [p for p in parts if p >= 0]
        if not valid:
            return -1.0
        return round(valid[0] + sum(val / (100.0 ** idx) for idx, val in enumerate(valid[1:], start=1)), 6)

    if records:
        scored = [_qsc_score(rec.get("qsc", "")) for rec in records]
        max_qsc = max(scored)
        for rec, sc in zip(records, scored):
            rec["qsc_score"] = sc
            rec["is_highest_qsc"] = bool(max_qsc >= 0 and abs(sc - max_qsc) < 1e-9)

    return week_ending, store_col, records


def extract_sheet_totals_and_sales(raw_rows, df: pd.DataFrame) -> dict:
    """Compute accurate totals from parsed store rows and verify explicit summary labels if present."""
    p4_lab_sum = round(float(df["p4_labour_gap"].sum()), 2)
    p4_stk_sum = round(float(df["p4_stock_gap"].sum()), 2)
    ytd_lab_sum = round(float(df["ytd_labour_gap"].sum()), 2)
    ytd_stk_sum = round(float(df["ytd_stock_gap"].sum()), 2)
    weekly_sales_sum = round(float(df["weekly_sales"].sum()), 2)
    ytd_sales_sum = round(float(df["ytd_sales"].sum()), 2)

    p4_lab_total = p4_lab_sum
    p4_stk_total = p4_stk_sum
    ytd_lab_total = ytd_lab_sum
    ytd_stk_total = ytd_stk_sum
    weekly_sales_total = weekly_sales_sum
    ytd_sales_total = ytd_sales_sum

    for r_idx, row in enumerate(raw_rows):
        for c_idx, cell in enumerate(row):
            label = normalize_name(cell)
            if not label:
                continue
            if "total" not in label and "regional" not in label:
                continue

            adjacent_nums = []
            for offset in (1, 2):
                if c_idx + offset < len(row):
                    cand = str(row[c_idx + offset]).strip()
                    if re.fullmatch(r"-?[€$£]?\s*[\d,]+(?:\.\d+)?%?", cand):
                        adjacent_nums.append(to_float(cand))
            if r_idx + 1 < len(raw_rows) and c_idx < len(raw_rows[r_idx + 1]):
                cand_b = str(raw_rows[r_idx + 1][c_idx]).strip()
                if re.fullmatch(r"-?[€$£]?\s*[\d,]+(?:\.\d+)?%?", cand_b):
                    adjacent_nums.append(to_float(cand_b))

            if not adjacent_nums:
                continue

            if ("ytd" in label and "sales" in label) or label in ("total ytd sales", "ytd sales total"):
                for v in adjacent_nums:
                    if abs(v) >= max(1000000, ytd_sales_sum):
                        ytd_sales_total = round(v, 2)
                        break
            elif ("weekly" in label and "sales" in label) or label in ("total weekly sales", "weekly sales total"):
                for v in adjacent_nums:
                    if abs(v) >= max(100000, weekly_sales_sum):
                        weekly_sales_total = round(v, 2)
                        break
            elif "ytd" in label and ("lab gap" in label or "labour gap" in label):
                for v in adjacent_nums:
                    if 1000 <= abs(v) <= 2000000 and abs(v - ytd_sales_total) > 100:
                        ytd_lab_total = round(v, 2)
                        break
            elif "ytd" in label and ("stk gap" in label or "stock gap" in label):
                for v in adjacent_nums:
                    if 500 <= abs(v) <= 1000000:
                        ytd_stk_total = round(v, 2)
                        break
            elif ("p4" in label or "period 4" in label) and ("lab gap" in label or "labour gap" in label):
                for v in adjacent_nums:
                    if 1000 <= abs(v) <= 1000000:
                        p4_lab_total = round(v, 2)
                        break
            elif ("p4" in label or "period 4" in label) and ("stk gap" in label or "stock gap" in label):
                for v in adjacent_nums:
                    if 500 <= abs(v) <= 500000:
                        p4_stk_total = round(v, 2)
                        break

    # Regional performance is always Labour GAP + Stock GAP for the respective period
    p4_regional_total = round(p4_lab_total + p4_stk_total, 2)
    ytd_regional_total = round(ytd_lab_total + ytd_stk_total, 2)

    return {
        "p4_regional_performance": p4_regional_total,
        "ytd_regional_performance": ytd_regional_total,
        "weekly_sales": weekly_sales_total,
        "ytd_sales": ytd_sales_total,
        "p4_labour_gap": p4_lab_total,
        "p4_stock_gap": p4_stk_total,
        "ytd_labour_gap": ytd_lab_total,
        "ytd_stock_gap": ytd_stk_total,
    }


def build_tab_payload(ws, requested_week_ending: str = "") -> dict:
    """Parse a worksheet into a normalized payload dict for JSON/HTML export."""
    raw_rows = ws.get_all_values()
    week_ending, store_col, records = parse_rows_dynamically(raw_rows, ws.title)
    if requested_week_ending:
        week_ending = requested_week_ending
    df = pd.DataFrame(records)
    totals = extract_sheet_totals_and_sales(raw_rows, df) if not df.empty else {
        "p4_regional_performance": 0.0,
        "ytd_regional_performance": 0.0,
        "weekly_sales": 0.0,
        "ytd_sales": 0.0,
        "p4_labour_gap": 0.0,
        "p4_stock_gap": 0.0,
        "ytd_labour_gap": 0.0,
        "ytd_stock_gap": 0.0,
    }
    return {
        "week_ending": week_ending,
        "source_tab": ws.title,
        "detected_store_col": store_col,
        "store_count": len(records),
        "totals": totals,
        "stores": records,
    }


def render_fallback_dashboard_html(payload: dict) -> str:
    """Self-contained dark visual dashboard HTML with negative=green gap/regional & table rules."""
    serialized = json.dumps(payload).replace("</", "<\\/")
    return f"""<!DOCTYPE html>
<html lang="en" class="dark">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Restaurant Performance Dashboard</title>
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
</head>
<body class="bg-slate-950 text-slate-100 min-h-screen p-4 sm:p-6">
  <div class="max-w-[1640px] mx-auto space-y-6">
    <header class="bg-slate-900 border border-slate-800 rounded-2xl p-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
      <div>
        <div class="flex items-center gap-2 mb-1">
          <span id="weekBadge" class="px-3 py-1 rounded-full text-xs font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30"></span>
          <span id="tabBadge" class="px-3 py-1 rounded-full text-xs font-semibold bg-indigo-500/15 text-indigo-300 border border-indigo-500/30"></span>
        </div>
        <h1 class="text-2xl font-bold text-white">Restaurant Performance Dashboard</h1>
      </div>
      <div class="flex flex-wrap items-center gap-2.5">
        <select id="sheetTabSelect" class="rounded-xl bg-slate-950 border border-slate-700 px-3.5 py-2.5 text-sm text-slate-200 outline-none"></select>
        <button id="btnSwitchTab" type="button" class="px-4 py-2.5 rounded-xl text-sm font-semibold bg-amber-600 hover:bg-amber-500 text-white transition">
          Switch Sheet Tab
        </button>
        <input id="searchInput" type="text" placeholder="Search store..." class="rounded-xl bg-slate-950 border border-slate-700 px-4 py-2.5 text-sm text-white outline-none" />
      </div>
    </header>

    <section class="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">Regional Performance (P4)</div>
        <div id="kpiP4Reg" class="mt-2 text-2xl font-extrabold tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">Regional Performance (YTD)</div>
        <div id="kpiYtdReg" class="mt-2 text-2xl font-extrabold tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">Weekly Sales Total</div>
        <div id="kpiWeeklySales" class="mt-2 text-2xl font-extrabold text-white tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">YTD Sales Total</div>
        <div id="kpiYtdSales" class="mt-2 text-2xl font-extrabold text-cyan-300 tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">P4 Labour GAP</div>
        <div id="kpiP4Lab" class="mt-2 text-2xl font-extrabold tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">P4 Stock GAP</div>
        <div id="kpiP4Stk" class="mt-2 text-2xl font-extrabold tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">YTD Labour GAP</div>
        <div id="kpiYtdLab" class="mt-2 text-2xl font-extrabold tabular-nums"></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-5">
        <div class="text-xs font-semibold uppercase text-slate-400">YTD Stock GAP</div>
        <div id="kpiYtdStk" class="mt-2 text-2xl font-extrabold tabular-nums"></div>
      </div>
    </section>

    <section class="grid grid-cols-1 lg:grid-cols-3 gap-4">
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-4 min-w-0">
        <h2 class="text-sm font-bold text-white mb-2.5">Weekly Sales by Store</h2>
        <div class="h-64"><canvas id="salesChart"></canvas></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-4 min-w-0">
        <h2 class="text-sm font-bold text-white mb-2.5">Weekly Sales Variance %</h2>
        <div class="h-64"><canvas id="varChart"></canvas></div>
      </div>
      <div class="bg-slate-900 border border-slate-800 rounded-2xl p-4 min-w-0">
        <h2 class="text-sm font-bold text-white mb-2.5">YTD Sales by Store</h2>
        <div class="h-64"><canvas id="ytdSalesChart"></canvas></div>
      </div>
    </section>

    <section class="bg-slate-900 border border-slate-800 rounded-2xl overflow-hidden">
      <div class="overflow-x-auto">
        <table class="w-full text-left text-xs whitespace-nowrap">
          <thead class="bg-slate-800 text-slate-200">
            <tr>
              <th class="px-3 py-3">Store</th>
              <th class="px-3 py-3 text-center">Bonus</th>
              <th class="px-3 py-3 text-right">Weekly Sales</th>
              <th class="px-3 py-3 text-right">Weekly Var %</th>
              <th class="px-3 py-3 text-right">Stock %</th>
              <th class="px-3 py-3 text-center">QSC</th>
              <th class="px-3 py-3 text-right">P4 Labour GAP</th>
              <th class="px-3 py-3 text-right">P4 Stock GAP</th>
              <th class="px-3 py-3 text-right">YTD Sales</th>
              <th class="px-3 py-3 text-right">YTD Labour GAP</th>
              <th class="px-3 py-3 text-right">YTD Stock GAP</th>
              <th class="px-3 py-3 text-right">Target %</th>
              <th class="px-3 py-3 text-right">Labour % YTD</th>
              <th class="px-3 py-3 text-right">vs Target</th>
            </tr>
          </thead>
          <tbody id="storeBody" class="divide-y divide-slate-800"></tbody>
        </table>
      </div>
    </section>
  </div>

  <script>
    window.INITIAL_DATA = {serialized};
    window.TAB_DATASETS = window.INITIAL_DATA.tabs_data || {{}};
    let salesChartInstance = null;
    let varChartInstance = null;
    let ytdSalesChartInstance = null;
    let activeDataset = window.INITIAL_DATA;

    function fmtNum(v) {{
      return Number(v || 0).toLocaleString('en-US', {{ maximumFractionDigits: 0 }});
    }}

    function negGoodCellClass(val) {{
      const n = Number(val || 0);
      if (n < 0) return 'text-emerald-300 font-semibold';
      if (n > 0) return 'text-rose-300 font-semibold';
      return 'text-slate-300';
    }}

    function stockCellClass(val) {{
      const n = Number(val || 0);
      return n > 0.5 ? 'text-rose-300 font-semibold' : 'text-emerald-300 font-semibold';
    }}

    function labYtdCellClass(labPct, targetPct) {{
      const lab = Number(labPct || 0);
      const tgt = Number(targetPct || 0);
      return lab > tgt ? 'text-rose-300 font-semibold' : 'text-emerald-300 font-semibold';
    }}

    function targetDiffValue(labPct, targetPct) {{
      return Number((Number(labPct || 0) - Number(targetPct || 0)).toFixed(1));
    }}

    function targetDiffClass(diff) {{
      if (diff < 0) return 'text-emerald-300 font-semibold';
      if (diff > 0) return 'text-rose-300 font-semibold';
      return 'text-slate-300';
    }}

    function syncTabDropdown(data) {{
      const selectEl = document.getElementById('sheetTabSelect');
      const tabsFromMap = Object.keys(window.TAB_DATASETS || {{}});
      const tabs = tabsFromMap.length
        ? tabsFromMap
        : (Array.isArray(data.available_tabs) && data.available_tabs.length
            ? data.available_tabs
            : [data.source_tab || data.week_ending || 'WE 6.12.26']);
      selectEl.innerHTML = tabs.map((t) => `<option value="${{String(t).replace(/"/g, '&quot;')}}">${{t}}</option>`).join('');
      const currentTab = data.source_tab || tabs[0];
      if (currentTab && tabs.includes(currentTab)) {{
        selectEl.value = currentTab;
      }}
    }}

    function applyKpiStyle(el, val) {{
      el.textContent = fmtNum(val);
      el.className = `mt-2 text-2xl font-extrabold tabular-nums ${{negGoodCellClass(val)}}`;
    }}

    function parseQscVal(s) {{
      if (s.qsc_score !== undefined && Number.isFinite(Number(s.qsc_score))) {{
        return Number(s.qsc_score);
      }}
      const parts = String(s.qsc || '').split('.').map((p) => Number(p.trim())).filter((n) => Number.isFinite(n));
      return parts.length ? parts[0] + parts.slice(1).reduce((acc, v, i) => acc + v / Math.pow(100, i + 1), 0) : -1;
    }}

    function renderDashboard(data, query = '') {{
      activeDataset = data;
      const q = query.trim().toLowerCase();
      const allStores = Array.isArray(data.stores) ? data.stores : [];
      const rows = q ? allStores.filter((s) => String(s.store || '').toLowerCase().includes(q)) : allStores;
      const totals = data.totals || {{}};

      document.getElementById('weekBadge').textContent = data.week_ending || 'Latest Week';
      document.getElementById('tabBadge').textContent = `Tab: ${{data.source_tab || data.week_ending || ''}}`;
      syncTabDropdown(data);

      const p4Lab = totals.p4_labour_gap ?? rows.reduce((a, b) => a + Number(b.p4_labour_gap || 0), 0);
      const p4Stk = totals.p4_stock_gap ?? rows.reduce((a, b) => a + Number(b.p4_stock_gap || 0), 0);
      const ytdLab = totals.ytd_labour_gap ?? rows.reduce((a, b) => a + Number(b.ytd_labour_gap || 0), 0);
      const ytdStk = totals.ytd_stock_gap ?? rows.reduce((a, b) => a + Number(b.ytd_stock_gap || 0), 0);
      const p4Reg = totals.p4_regional_performance ?? (p4Lab + p4Stk);
      const ytdReg = totals.ytd_regional_performance ?? (ytdLab + ytdStk);
      const weeklySales = totals.weekly_sales ?? rows.reduce((a, b) => a + Number(b.weekly_sales || 0), 0);
      const ytdSales = totals.ytd_sales ?? rows.reduce((a, b) => a + Number(b.ytd_sales || 0), 0);

      applyKpiStyle(document.getElementById('kpiP4Reg'), p4Reg);
      applyKpiStyle(document.getElementById('kpiYtdReg'), ytdReg);
      document.getElementById('kpiWeeklySales').textContent = fmtNum(weeklySales);
      document.getElementById('kpiYtdSales').textContent = fmtNum(ytdSales);
      applyKpiStyle(document.getElementById('kpiP4Lab'), p4Lab);
      applyKpiStyle(document.getElementById('kpiP4Stk'), p4Stk);
      applyKpiStyle(document.getElementById('kpiYtdLab'), ytdLab);
      applyKpiStyle(document.getElementById('kpiYtdStk'), ytdStk);

      const tbody = document.getElementById('storeBody');
      const maxQscScore = rows.reduce((best, s) => {{
        const sc = parseQscVal(s);
        return Math.max(best, sc);
      }}, -1);

      tbody.innerHTML = rows.map((s) => {{
        const sc = parseQscVal(s);
        const isTopQsc = s.is_highest_qsc === true || (maxQscScore >= 0 && Math.abs(sc - maxQscScore) < 1e-9);
        const qscClass = isTopQsc
          ? 'text-emerald-300 bg-emerald-500/15 border border-emerald-500/40 rounded-md px-2 py-0.5 font-extrabold'
          : 'text-slate-200';
        const diffVal = targetDiffValue(s.ytd_labour_pct, s.target_labour_pct);
        const diffSign = diffVal > 0 ? '+' : '';
        return `
          <tr class="hover:bg-slate-800/50">
            <td class="px-3 py-2.5 font-semibold text-white">${{s.store}}</td>
            <td class="px-3 py-2.5 text-center">${{s.bonus}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums">${{fmtNum(s.weekly_sales)}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{Number(s.weekly_variance_pct) >= 0 ? 'text-emerald-300' : 'text-rose-300'}}">${{Number(s.weekly_variance_pct || 0).toFixed(2)}}%</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{stockCellClass(s.weekly_stock_pct)}}">${{Number(s.weekly_stock_pct || 0).toFixed(2)}}%</td>
            <td class="px-3 py-2.5 text-center tabular-nums"><span class="${{qscClass}}">${{s.qsc}}</span></td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{negGoodCellClass(s.p4_labour_gap)}}">${{fmtNum(s.p4_labour_gap)}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{negGoodCellClass(s.p4_stock_gap)}}">${{fmtNum(s.p4_stock_gap)}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums text-cyan-200">${{fmtNum(s.ytd_sales)}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{negGoodCellClass(s.ytd_labour_gap)}}">${{fmtNum(s.ytd_labour_gap)}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{negGoodCellClass(s.ytd_stock_gap)}}">${{fmtNum(s.ytd_stock_gap)}}</td>
            <td class="px-3 py-2.5 text-right tabular-nums text-amber-300">${{Number(s.target_labour_pct || 0)}}%</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{labYtdCellClass(s.ytd_labour_pct, s.target_labour_pct)}}">${{Number(s.ytd_labour_pct || 0)}}%</td>
            <td class="px-3 py-2.5 text-right tabular-nums ${{targetDiffClass(diffVal)}}">${{diffSign}}${{diffVal.toFixed(1)}}%</td>
          </tr>
        `;
      }}).join('');

      const labels = rows.map((s) => s.store);
      if (salesChartInstance) salesChartInstance.destroy();
      salesChartInstance = new Chart(document.getElementById('salesChart').getContext('2d'), {{
        type: 'bar',
        data: {{
          labels,
          datasets: [{{
            label: 'Weekly Sales',
            data: rows.map((s) => Number(s.weekly_sales || 0)),
            backgroundColor: 'rgba(99, 102, 241, 0.8)',
            borderRadius: 4,
          }}],
        }},
        options: {{
          responsive: true,
          maintainAspectRatio: false,
          plugins: {{ legend: {{ labels: {{ color: '#cbd5e1' }} }} }},
          scales: {{
            x: {{ ticks: {{ color: '#94a3b8' }}, grid: {{ color: 'rgba(51,65,85,0.35)' }} }},
            y: {{ ticks: {{ color: '#94a3b8' }}, grid: {{ color: 'rgba(51,65,85,0.35)' }} }},
          }},
        }},
      }});

      const varValues = rows.map((s) => Number(s.weekly_variance_pct || 0));
      if (varChartInstance) varChartInstance.destroy();
      varChartInstance = new Chart(document.getElementById('varChart').getContext('2d'), {{
        type: 'bar',
        data: {{
          labels,
          datasets: [{{
            label: 'Weekly Var %',
            data: varValues,
            backgroundColor: varValues.map((v) => (v >= 0 ? 'rgba(52, 211, 153, 0.82)' : 'rgba(225, 112, 125, 0.85)')),
            borderColor: varValues.map((v) => (v >= 0 ? 'rgb(52, 211, 153)' : 'rgb(225, 112, 125)')),
            borderWidth: 1,
            borderRadius: 4,
          }}],
        }},
        options: {{
          responsive: true,
          maintainAspectRatio: false,
          plugins: {{ legend: {{ labels: {{ color: '#cbd5e1' }} }} }},
          scales: {{
            x: {{
              ticks: {{ color: '#94a3b8', maxRotation: 35, minRotation: 20 }},
              grid: {{ color: 'rgba(51,65,85,0.35)' }},
            }},
            y: {{
              ticks: {{ color: '#94a3b8', callback: (v) => `${{v}}%` }},
              grid: {{ color: 'rgba(51,65,85,0.35)' }},
            }},
          }},
        }},
      }});

      if (ytdSalesChartInstance) ytdSalesChartInstance.destroy();
      ytdSalesChartInstance = new Chart(document.getElementById('ytdSalesChart').getContext('2d'), {{
        type: 'bar',
        data: {{
          labels,
          datasets: [{{
            label: 'YTD Sales',
            data: rows.map((s) => Number(s.ytd_sales || 0)),
            backgroundColor: 'rgba(52, 211, 153, 0.82)',
            borderColor: 'rgb(52, 211, 153)',
            borderWidth: 1,
            borderRadius: 4,
          }}],
        }},
        options: {{
          responsive: true,
          maintainAspectRatio: false,
          plugins: {{ legend: {{ labels: {{ color: '#cbd5e1' }} }} }},
          scales: {{
            x: {{ ticks: {{ color: '#94a3b8' }}, grid: {{ color: 'rgba(51,65,85,0.35)' }} }},
            y: {{
              ticks: {{ color: '#94a3b8', callback: (v) => Number(v).toLocaleString('en-US') }},
              grid: {{ color: 'rgba(51,65,85,0.35)' }},
            }},
          }},
        }},
      }});
    }}

    function switchSelectedTab(tabName) {{
      const tabMap = window.TAB_DATASETS || {{}};
      if (tabMap[tabName]) {{
        renderDashboard(tabMap[tabName], document.getElementById('searchInput').value);
      }}
    }}

    document.addEventListener('DOMContentLoaded', () => {{
      if (!activeDataset || !Array.isArray(activeDataset.stores)) {{
        const firstTab = Object.keys(window.TAB_DATASETS || {{}})[0];
        if (firstTab) activeDataset = window.TAB_DATASETS[firstTab];
      }}
      renderDashboard(activeDataset);
      document.getElementById('searchInput').addEventListener('input', (e) => {{
        renderDashboard(activeDataset, e.target.value);
      }});
      document.getElementById('sheetTabSelect').addEventListener('change', (e) => {{
        switchSelectedTab(e.target.value);
      }});
      document.getElementById('btnSwitchTab').addEventListener('click', () => {{
        const selectEl = document.getElementById('sheetTabSelect');
        if (!selectEl.options.length) return;
        selectEl.selectedIndex = (selectEl.selectedIndex + 1) % selectEl.options.length;
        switchSelectedTab(selectEl.value);
      }});
    }});
  </script>
</body>
</html>
"""


def inject_initial_data_into_template(template_path: Path, payload: dict) -> str:
    """Inject window.INITIAL_DATA into an HTML template if available, else render fallback HTML."""
    if not template_path.exists():
        return render_fallback_dashboard_html(payload)

    template_text = template_path.read_text(encoding="utf-8")
    serialized = json.dumps(payload).replace("</", "<\\/")
    script_tag = (
        f"<script>window.INITIAL_DATA = {serialized};"
        f"window.TAB_DATASETS = window.INITIAL_DATA.tabs_data || {{}};</script>"
    )

    if "</body>" in template_text:
        return template_text.replace("</body>", f"  {script_tag}\n</body>", 1)
    return template_text + "\n" + script_tag + "\n"


def parse_args():
    parser = argparse.ArgumentParser(description="Fetch Google Sheet performance data and export JSON, CSV, and HTML.")
    parser.add_argument("--tab", dest="tab", default=SHEET_TAB, help="Specific worksheet tab name to load")
    parser.add_argument("--week-ending", dest="week_ending", default="", help="Optional week ending override label")
    parser.add_argument("--no-browser", action="store_true", help="Do not open generated HTML in browser")
    return parser.parse_args()


def main():
    args = parse_args()
    creds_path = Path(CREDENTIALS_FILE)
    if not creds_path.exists():
        raise FileNotFoundError(
            f"Service account key '{CREDENTIALS_FILE}' was not found in {Path.cwd()}."
        )

    gc = gspread.service_account(filename=str(creds_path))
    spreadsheet = open_spreadsheet(gc)
    available_tabs = [ws.title for ws in spreadsheet.worksheets()]
    worksheet = select_worksheet(spreadsheet, args.tab)

    tabs_data = {}
    for ws in spreadsheet.worksheets():
        try:
            tab_payload = build_tab_payload(ws)
            tab_payload["available_tabs"] = available_tabs
            if tab_payload["store_count"] > 0:
                tabs_data[ws.title] = dict(tab_payload)
        except Exception as exc:
            print(f"Warning: skipping tab '{ws.title}': {exc}")
            continue

    payload = build_tab_payload(worksheet, args.week_ending)
    payload["available_tabs"] = available_tabs
    payload["tabs_data"] = tabs_data

    df = pd.DataFrame(payload["stores"])

    Path(OUTPUT_JSON).write_text(json.dumps(payload, indent=2), encoding="utf-8")
    df.to_csv(OUTPUT_CSV, index=False)

    html_output = inject_initial_data_into_template(Path(TEMPLATE_HTML), payload)
    out_html_path = Path(OUTPUT_HTML)
    out_html_path.write_text(html_output, encoding="utf-8")

    print(f"Loaded worksheet '{worksheet.title}' ({payload['store_count']} stores) -> {payload['week_ending']}")
    for rec in payload["stores"]:
        sign = "+" if rec["vs_target_pct"] > 0 else ""
        print(
            f"  {rec['store']:<22} Target: {rec['target_labour_pct']:>5.1f}% | "
            f"Lab % YTD: {rec['ytd_labour_pct']:>5.1f}% | "
            f"vs Target: {sign}{rec['vs_target_pct']:>5.1f}% ({rec['vs_target_status']})"
        )
    print(f"Saved JSON: {Path(OUTPUT_JSON).resolve()}")
    print(f"Saved CSV : {Path(OUTPUT_CSV).resolve()}")
    print(f"Saved HTML: {out_html_path.resolve()}")

    if AUTO_OPEN_BROWSER and not args.no_browser:
        webbrowser.open(out_html_path.resolve().as_uri())


if __name__ == "__main__":
    main()
