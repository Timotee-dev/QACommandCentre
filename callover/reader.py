"""Reads the weekly call-over workbook.

Finds the OUTSTANDING / EXCEPTION / COMPLETED sheets by name, finds the header row,
and matches columns by their header text (not by letter), so small layout changes
from week to week don't break anything.
"""
import datetime as dt
import re

from openpyxl import load_workbook


class ReadError(Exception):
    """A problem with the Excel file, explained in plain words."""


ROLE_FIELDS = {
    "outstanding": ["centre", "sol", "region", "area", "date", "days"],
    "exception": ["centre", "sol", "region", "area", "date", "exc_count", "exc_type", "status", "owner"],
    "completed": ["centre", "sol", "region", "area"],
}

FIELD_TYPES = {
    "centre": "text", "region": "text", "area": "text", "sol": "any",
    "date": "date", "days": "num", "exc_count": "num", "exc_type": "text",
    "status": "text", "owner": "text",
}

DATE_FORMATS = ["%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y", "%d %B %Y", "%d-%b-%Y",
                "%d-%b-%y", "%d/%m/%y", "%d.%m.%Y", "%d %b, %Y", "%d %B, %Y", "%b %d, %Y", "%B %d, %Y"]


def key(text):
    """Lower-case, punctuation-free version of a header or name, for matching."""
    return re.sub(r"[^a-z0-9%]+", " ", str(text or "").lower()).strip()


def clean(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return re.sub(r"\s+", " ", str(value)).strip()


def to_number(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = clean(value).replace(",", "")
    if re.fullmatch(r"-?\d+(\.\d+)?", text):
        return float(text)
    return None


def to_date(value, allow_serial=False):
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if allow_serial and isinstance(value, (int, float)) and 30000 < value < 60000:
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(value))
    text = clean(value)
    if not text or len(text) > 25:
        return None
    text = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", text, flags=re.I)
    for fmt in DATE_FORMATS:
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _match_score(header, synonyms, excludes):
    h = key(header)
    if not h:
        return 0
    if any(ex in h for ex in excludes):
        return 0
    best = 0
    for syn in synonyms:
        s = key(syn)
        if not s:
            continue
        if h == s:
            best = max(best, 1000 + len(s))
        elif h.startswith(s + " ") or h.endswith(" " + s):
            best = max(best, 500 + len(s))
        elif re.search(r"\b" + re.escape(s) + r"\b", h):
            best = max(best, 100 + len(s))
    return best


def _type_ok(values, kind):
    filled = [v for v in values if clean(v) != ""]
    if not filled:
        return kind != "text"
    if kind == "any":
        return True
    if kind == "num":
        return sum(1 for v in filled if to_number(v) is not None) / len(filled) >= 0.6
    if kind == "date":
        return sum(1 for v in filled if to_date(v, allow_serial=True)) / len(filled) >= 0.6
    # text: mostly non-numeric
    return sum(1 for v in filled if to_number(v) is None) / len(filled) >= 0.5


def _header_row(rows, cfg, fields):
    """Pick the row (within the first 25) that looks most like a header."""
    syn = cfg["column_synonyms"]
    exc = cfg.get("column_excludes", {})
    best_index, best_score = None, 0
    for i, row in enumerate(rows[:25]):
        hits = 0
        has_centre = False
        for cell in row:
            for field in fields:
                if _match_score(cell, syn.get(field, []), exc.get(field, [])):
                    hits += 1
                    if field == "centre":
                        has_centre = True
                    break
        dates = sum(1 for cell in row if isinstance(cell, (dt.date, dt.datetime)))
        score = hits + (2 if has_centre else 0) + (1 if dates >= 3 else 0)
        if has_centre and score > best_score:
            best_index, best_score = i, score
    return best_index


def _assign_columns(header, data_rows, cfg, fields):
    syn = cfg["column_synonyms"]
    exc = cfg.get("column_excludes", {})
    candidates = []
    for col, cell in enumerate(header):
        for field in fields:
            score = _match_score(cell, syn.get(field, []), exc.get(field, []))
            if score:
                candidates.append((score, col, field))
    candidates.sort(reverse=True)
    taken_cols, mapping = set(), {}
    for score, col, field in candidates:
        if col in taken_cols or field in mapping:
            continue
        values = [r[col] if col < len(r) else None for r in data_rows[:200]]
        if not _type_ok(values, FIELD_TYPES[field]):
            continue
        mapping[field] = col
        taken_cols.add(col)
    return mapping


def _is_total_row(name):
    k = key(name)
    return k in ("total", "grand total", "sum", "totals") or k.startswith("total ") or k.startswith("grand total")


def read_sheet(ws, role, cfg):
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(clean(c) for c in r)] if rows else []
    if not rows:
        return {"role": role, "sheet": ws.title, "columns": {}, "rows": [], "matrix_dates": [], "warnings": [f"Sheet '{ws.title}' is empty."]}

    fields = ROLE_FIELDS[role]
    h = _header_row(rows, cfg, fields)
    warnings = []
    if h is None:
        raise ReadError(
            f"In sheet '{ws.title}', I couldn't find a column for the service centre name.\n"
            "Make sure one column heading says something like 'Service Centre' or 'Branch'."
        )
    header = rows[h]
    data = rows[h + 1:]
    mapping = _assign_columns(header, data, cfg, fields)
    if "centre" not in mapping:
        raise ReadError(f"In sheet '{ws.title}', the service centre column has no names under it.")

    # Calendar layout: dates across the top, a mark under each missed day.
    matrix_cols = []
    if role == "outstanding" and "date" not in mapping and "days" not in mapping:
        for col, cell in enumerate(header):
            if col in mapping.values():
                continue
            d = to_date(cell)
            if d:
                matrix_cols.append((col, d))
        if len(matrix_cols) < 2:
            matrix_cols = []

    missed_marks = {clean(v).lower() for v in cfg.get("matrix_missed_values", []) if clean(v)}
    out_rows = []
    header_keys = {key(c) for c in header}
    for r in data:
        get = lambda f: r[mapping[f]] if f in mapping and mapping[f] < len(r) else None
        name = clean(get("centre"))
        if not name or _is_total_row(name) or key(name) in header_keys:
            continue
        item = {"centre": name}
        for f in ("sol", "region", "area", "exc_type", "status", "owner"):
            if f in mapping:
                item[f] = clean(get(f))
        if "date" in mapping:
            item["date"] = to_date(get("date"), allow_serial=True)
        if "days" in mapping:
            item["days"] = to_number(get("days"))
        if "exc_count" in mapping:
            item["exc_count"] = to_number(get("exc_count"))
        if matrix_cols:
            item["missed_dates"] = [d for col, d in matrix_cols
                                    if col < len(r) and clean(r[col]) and clean(r[col]).lower() in missed_marks]
        out_rows.append(item)

    columns = {f: clean(header[c]) for f, c in mapping.items()}
    return {
        "role": role,
        "sheet": ws.title,
        "columns": columns,
        "rows": out_rows,
        "matrix_dates": [d for _, d in matrix_cols],
        "warnings": warnings,
    }


def _find_sheet(wb, words, used):
    for ws in wb.worksheets:
        if ws.title in used or ws.sheet_state != "visible":
            continue
        k = key(ws.title)
        if any(key(w) and key(w) in k for w in words):
            return ws
    return None


def read_workbook(path, cfg):
    if path.lower().endswith(".xls"):
        raise ReadError("This is an old-style .xls file. Open it in Excel and use 'Save As' → 'Excel Workbook (.xlsx)', then try again.")
    try:
        wb = load_workbook(path, data_only=True, read_only=False)
    except PermissionError:
        raise ReadError("The Excel file is locked. Close it in Excel (or wait for OneDrive to finish syncing) and try again.")
    except Exception as exc:  # corrupted / not an Excel file
        raise ReadError(f"I couldn't open this file as an Excel workbook.\n\nDetails: {exc}")

    words = cfg["sheet_keywords"]
    used = set()
    found = {}
    # Exception first, so a sheet called "Exceptions Outstanding" isn't taken as the outstanding list.
    for role in ("exception", "outstanding", "completed"):
        ws = _find_sheet(wb, words.get(role, []), used)
        if ws is not None:
            used.add(ws.title)
            found[role] = ws

    if "outstanding" not in found and "completed" not in found:
        names = ", ".join(ws.title for ws in wb.worksheets)
        raise ReadError(
            "I couldn't find the OUTSTANDING or COMPLETED sheet in this workbook.\n\n"
            f"Sheets in this file: {names}\n\n"
            "Rename the sheets so their names contain OUTSTANDING, EXCEPTION and COMPLETED."
        )

    result = {"file": path, "sheets": {}, "warnings": []}
    for role, ws in found.items():
        sheet = read_sheet(ws, role, cfg)
        result["sheets"][role] = sheet
        result["warnings"].extend(sheet["warnings"])
    for role in ("outstanding", "exception", "completed"):
        if role not in found:
            result["warnings"].append(f"No {role.upper()} sheet found — that part of the report is skipped.")
    return result
