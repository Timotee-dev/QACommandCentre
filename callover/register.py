"""Reads and analyses 'register' style QA reports (one row per exception / finding / open item),
driven by report_types.json, so new report types need settings, not code."""
import calendar
import datetime as dt
import json
import os
import re
from collections import OrderedDict

from openpyxl import load_workbook

from .analysis import fmt_period, fmt_short_period, plural
from .config import app_folder, bundled_folder
from .reader import ReadError, _is_total_row, _match_score, clean, key, to_date, to_number

NUMERIC = {"count", "amount", "age"}
SEVERITY_ORDER = ["critical", "very high", "high", "medium", "moderate", "low", "very low"]
AGE_BUCKETS = [(0, 30, "0–30 days"), (31, 90, "31–90 days"), (91, 180, "91–180 days"), (181, 365, "181–365 days"),
               (366, 10 ** 6, "Over 1 year")]


def load_types():
    """Bundled report_types.json, with an edited copy next to the app taking priority (by id)."""
    merged = OrderedDict()
    for folder in (bundled_folder(), app_folder()):
        path = os.path.join(folder, "report_types.json")
        if os.path.exists(path):
            with open(path, encoding="utf-8") as fh:
                for t in json.load(fh).get("types", []):
                    merged[t["id"]] = t
    return list(merged.values())


def type_by_id(type_id):
    return next((t for t in load_types() if t["id"] == type_id), None)


def _money(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    text = clean(v)
    if not text:
        return None
    neg = text.startswith("(") and text.endswith(")")
    text = re.sub(r"[^\d.\-]", "", text)
    try:
        n = float(text)
    except ValueError:
        return None
    return -n if neg else n


def _type_ok(values, field):
    filled = [v for v in values if clean(v) != ""]
    if not filled:
        return False
    if field in ("count", "age"):
        return sum(1 for v in filled if to_number(v) is not None) / len(filled) >= 0.6
    if field == "amount":
        return sum(1 for v in filled if _money(v) is not None) / len(filled) >= 0.6
    if field == "date":
        return sum(1 for v in filled if to_date(v, allow_serial=True)) / len(filled) >= 0.6
    if field == "ref":
        return True
    return sum(1 for v in filled if to_number(v) is None) / len(filled) >= 0.5


def _map_sheet(rows, rtype):
    """Find the header row and map columns for one sheet. Returns (header_index, mapping, score)."""
    fields = rtype["fields"]
    best = (None, {}, 0)
    for i, row in enumerate(rows[:25]):
        cands = []
        for col, cell in enumerate(row):
            for f, syn in fields.items():
                s = _match_score(cell, syn, [])
                if s:
                    cands.append((s, col, f))
        if not cands:
            continue
        cands.sort(reverse=True)
        data = rows[i + 1:i + 201]
        mapping, used = {}, set()
        for s, col, f in cands:
            if f in mapping or col in used:
                continue
            if not _type_ok([r[col] if col < len(r) else None for r in data], f):
                continue
            mapping[f] = col
            used.add(col)
        if not any(a in mapping for a in rtype.get("anchor", ["centre"])):
            continue
        sig = sum(1 for cell in row for w in rtype.get("signature_headers", []) if w in key(cell))
        score = len(mapping) + 2 * min(sig, 3)
        if score > best[2]:
            best = (i, mapping, score)
    return best


def _sheet_rows(ws):
    return [list(r) for r in ws.iter_rows(values_only=True) if any(clean(c) for c in r)]


def detect(path):
    """Score every report type against the workbook. Returns [(score, type, sheet_title)] best first."""
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
    except Exception as exc:
        raise ReadError(f"I couldn't open this file as an Excel workbook.\n\nDetails: {exc}")
    sheets = [(ws.title, _sheet_rows(ws)) for ws in wb.worksheets]
    wb.close()
    fname = key(os.path.basename(path))
    results = []
    for t in load_types():
        best_sheet, best = None, 0
        for title, rows in sheets:
            if not rows:
                continue
            _, mapping, score = _map_sheet(rows, t)
            if not mapping:
                continue
            if any(key(w) in key(title) for w in t.get("sheet_keywords", [])):
                score += 3
            score += min(len(rows), 400) / 400.0  # prefer the detail sheet over a summary sheet
            if score > best:
                best_sheet, best = title, score
        if best_sheet:
            if any(key(w) and re.search(r"\b" + re.escape(key(w)) + r"\b", fname) for w in t.get("file_keywords", [])):
                best += 3
            results.append((round(best, 2), t, best_sheet))
    results.sort(key=lambda r: -r[0])
    return results


def read(path, rtype, sheet_title=None):
    wb = load_workbook(path, data_only=True)
    candidates = [wb[sheet_title]] if sheet_title and sheet_title in wb.sheetnames else wb.worksheets
    best = None
    for ws in candidates:
        rows = _sheet_rows(ws)
        h, mapping, score = _map_sheet(rows, rtype)
        if h is not None and (best is None or score + len(rows) / 1000 > best[0]):
            best = (score + len(rows) / 1000, ws.title, rows, h, mapping)
    if best is None:
        raise ReadError(f"This file doesn't look like a {rtype['name']}. I couldn't find its columns "
                        f"(expected headings such as {', '.join(rtype['fields'].get(rtype['anchor'][0], [])[:3])}).")
    _, title, rows, h, mapping = best
    header = rows[h]
    items = []
    for r in rows[h + 1:]:
        get = lambda f: r[mapping[f]] if f in mapping and mapping[f] < len(r) else None
        anchor = next((clean(get(a)) for a in rtype["anchor"] if clean(get(a))), "")
        if not anchor or _is_total_row(anchor) or key(anchor) in {key(c) for c in header}:
            continue
        item = {f: clean(get(f)) for f in ("centre", "region", "area", "category", "severity", "status", "currency", "ref")
                if f in mapping}
        if "count" in mapping:
            n = to_number(get("count"))
            item["count"] = n if n is not None else 1
        if "amount" in mapping:
            item["amount"] = _money(get("amount"))
        if "age" in mapping:
            a = to_number(get("age"))
            item["age"] = int(a) if a is not None else None
        if "date" in mapping:
            item["date"] = to_date(get("date"), allow_serial=True)
        items.append(item)
    return {"sheet": title, "columns": {f: clean(header[c]) for f, c in mapping.items()}, "items": items}


def _status_open(text, rtype):
    k = key(text)
    if not k:
        return None
    for w in rtype.get("open_words", []):
        if re.search(r"\b" + re.escape(key(w)) + r"\b", k):
            return True
    for w in rtype.get("closed_words", []):
        if re.search(r"\b" + re.escape(key(w)) + r"\b", k):
            return False
    return None


def period_from(items, filename):
    dates = [i["date"] for i in items if i.get("date")]
    if dates:
        lo, hi = min(dates), max(dates)
        if (hi - lo).days >= 14:  # monthly / multi-month report: snap to whole months
            lo = lo.replace(day=1)
            hi = hi.replace(day=calendar.monthrange(hi.year, hi.month)[1])
        return lo, hi, True
    m = re.search(r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\W{0,3}(20\d\d)", (filename or "").lower())
    if m:
        month = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].index(m.group(1)) + 1
        year = int(m.group(2))
        return dt.date(year, month, 1), dt.date(year, month, calendar.monthrange(year, month)[1]), True
    today = dt.date.today()
    last = today.replace(day=1) - dt.timedelta(days=1)
    return last.replace(day=1), last, False


def _sev_rank(name):
    k = key(name)
    for i, s in enumerate(SEVERITY_ORDER):
        if k == s or k.startswith(s):
            return i
    return len(SEVERITY_ORDER)


def analyse(data, rtype, start, end):
    items = data["items"]
    cols = data["columns"]
    has_status = "status" in cols
    for it in items:
        src = it.get("status") if has_status else it.get("category", "")
        it["is_open"] = _status_open(src, rtype)
        if it.get("age") is None and it.get("date"):
            it["age"] = max(0, (end - it["date"]).days)
    labels = {"open": "Open", "closed": "Closed", "rate": "closure rate", **rtype.get("labels", {})}
    count_rows = rtype.get("count_rows", False)
    if count_rows:
        n = lambda it: 1
    else:
        n = lambda it: it.get("count", 1) or 0
    total = sum(n(i) for i in items)
    known = [i for i in items if i["is_open"] is not None]
    open_count = sum(n(i) for i in items if i["is_open"])
    closed_count = sum(n(i) for i in items if i["is_open"] is False)

    def group(field, limit=12, pool=None):
        agg = OrderedDict()
        for i in (items if pool is None else pool):
            g = i.get(field) or "Not specified"
            a = agg.setdefault(g, {"name": g, "count": 0, "open": 0, "amount": 0.0})
            a["count"] += n(i)
            a["open"] += n(i) if i["is_open"] else 0
            a["amount"] += i.get("amount") or 0
        rows = sorted(agg.values(), key=lambda a: (-a["count"], a["name"]))
        return rows[:limit] if limit else rows

    s = {
        "unit": rtype.get("unit", "item"),
        "records": len(items),
        "total": total,
        "open": open_count,
        "closed": closed_count,
        "status_known": bool(known),
        "closure_rate": round(100.0 * closed_count / (open_count + closed_count), 1) if (open_count + closed_count) else None,
        "labels": labels,
        "count_rows": count_rows,
        "count_label": rtype.get("count_label", ""),
        "extra_total": sum(i.get("count") or 0 for i in items) if count_rows and "count" in cols else None,
        "centres_total": len({key(i["centre"]) for i in items if i.get("centre")}),
        "centres": len({key(i["centre"]) for i in items if i.get("centre") and (i["is_open"] or not known)}),
        "has": {f: f in cols for f in ("centre", "region", "category", "severity", "status", "amount", "currency", "age", "date", "ref")},
        "by_category": (group("category", 12, [i for i in items if i["is_open"]] if rtype.get("categories_open_only") and known else None)
                        if "category" in cols else []),
        "by_region": group("region", 0) if "region" in cols else [],
        "top_centres": group("centre") if "centre" in cols else [],
        "by_ref": group("ref") if "ref" in cols and "category" not in cols else [],
    }
    if "severity" in cols:
        sev = group("severity", 0)
        sev.sort(key=lambda a: (_sev_rank(a["name"]), -a["count"]))
        s["by_severity"] = sev
    else:
        s["by_severity"] = []
    if "amount" in cols:
        cur = OrderedDict()
        for i in items:
            c = (i.get("currency") or "NGN").upper()
            a = cur.setdefault(c, {"currency": c, "total": 0.0, "open": 0.0, "items": 0})
            a["total"] += i.get("amount") or 0
            a["open"] += (i.get("amount") or 0) if i["is_open"] is not False else 0
            a["items"] += 1
        s["by_currency"] = sorted(cur.values(), key=lambda a: -abs(a["total"]))
    else:
        s["by_currency"] = []
    aged = [i for i in items if i.get("age") is not None]
    if aged:
        buckets = []
        for lo, hi, label in AGE_BUCKETS:
            inb = [i for i in aged if lo <= i["age"] <= hi]
            buckets.append({"label": label, "count": sum(n(i) for i in inb), "amount": sum(i.get("amount") or 0 for i in inb)})
        s["ageing"] = buckets
        s["over_90"] = sum(b["count"] for b in buckets[2:])
    else:
        s["ageing"], s["over_90"] = [], 0
    s["narrative"] = narrative(s, rtype, fmt_period(start, end))
    s["period_text"], s["period_short"] = fmt_period(start, end), fmt_short_period(start, end)
    return s


def _fmt_money(v):
    return f"{v:,.2f}" if abs(v) < 1000 else f"{v:,.0f}"


def narrative(s, rtype, period_text):
    unit, lb = s["unit"], s["labels"]
    if s["count_rows"]:
        parts = [f"For {period_text}, the {rtype['name']} covered {plural(s['total'], unit)}."]
    else:
        parts = [f"For {period_text}, the {rtype['name']} recorded {plural(s['total'], unit)}"
                 + (f" across {plural(s['centres_total'], 'service centre')}." if s["centres_total"] else ".")]
    if s["status_known"]:
        parts.append(f"{lb['open']}: {s['open']:,g}; {lb['closed'].lower()}: {s['closed']:,g}"
                     + (f" ({lb['rate']} {s['closure_rate']}%)." if s["closure_rate"] is not None else "."))
    if s.get("extra_total"):
        parts.append(f"Total {s['count_label'] or 'count'}: {s['extra_total']:,g}.")
    if s["by_severity"]:
        top = s["by_severity"][0]
        parts.append(f"{plural(top['count'], unit)} {'is' if top['count'] == 1 else 'are'} rated {top['name']}.")
    if s["by_category"]:
        c = s["by_category"][0]
        base = s["open"] if (rtype.get("categories_open_only") and s["status_known"]) else s["total"]
        share = round(100.0 * c["count"] / base, 1) if base else 0
        parts.append(f"The most common is '{c['name']}' ({c['count']:,g}, {share}%).")
    if s["top_centres"] and s["centres"] > 1 and not s["count_rows"]:
        c = s["top_centres"][0]
        parts.append(f"{c['name']} has the highest number ({c['count']:g}).")
    if s["by_currency"]:
        main = s["by_currency"][0]
        parts.append(f"Total {main['currency']} value is {_fmt_money(main['total'])}"
                     + (f", of which {_fmt_money(main['open'])} is {lb['open'].lower()}." if s["status_known"] else "."))
    if s["over_90"]:
        parts.append(f"{plural(s['over_90'], unit)} {'is' if s['over_90'] == 1 else 'are'} more than 90 days old.")
    return " ".join(parts)
