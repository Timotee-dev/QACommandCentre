"""Turns the rows read from Excel into every number the deck needs."""
import datetime as dt
from collections import Counter, OrderedDict

from .reader import key


def fmt_int(n):
    return f"{int(round(n)):,}"


def fmt_pct(part, whole):
    if not whole:
        return "0%"
    value = round(100.0 * part / whole, 1)
    return f"{value:g}%"


def fmt_period(start, end):
    if not start and not end:
        return ""
    start = start or end
    end = end or start
    if start == end:
        return f"{start.day} {start:%B %Y}"
    if start.year == end.year and start.month == end.month:
        return f"{start.day} – {end.day} {end:%B %Y}"
    if start.year == end.year:
        return f"{start.day} {start:%B} – {end.day} {end:%B %Y}"
    return f"{start.day} {start:%B %Y} – {end.day} {end:%B %Y}"


def fmt_short_period(start, end):
    if not start:
        return ""
    if start == end:
        return f"{start.day} {start:%b %Y}"
    if start.month == end.month and start.year == end.year:
        return f"{start.day}-{end.day} {end:%b %Y}"
    return f"{start.day} {start:%b} - {end.day} {end:%b %Y}"


def fmt_dates(dates):
    """13, 14, 16 Jul  — compact list of missed dates."""
    dates = sorted(set(d for d in dates if d))
    if not dates:
        return ""
    groups = OrderedDict()
    for d in dates:
        groups.setdefault((d.year, d.month), []).append(d)
    parts = [", ".join(str(d.day) for d in ds) + f" {ds[0]:%b}" for ds in groups.values()]
    return "; ".join(parts)


def last_week():
    today = dt.date.today()
    monday = today - dt.timedelta(days=today.weekday() + 7)
    return monday, monday + dt.timedelta(days=4)


def tier_for(days, tiers):
    for t in sorted(tiers, key=lambda t: -t["min_days"]):
        if days >= t["min_days"]:
            return t["name"]
    return tiers[-1]["name"] if tiers else ""


def detect_period(data):
    dates = []
    for sheet in data["sheets"].values():
        dates.extend(r["date"] for r in sheet["rows"] if r.get("date"))
        for r in sheet["rows"]:
            dates.extend(r.get("missed_dates", []))
        dates.extend(sheet.get("matrix_dates", []))
    if dates:
        return min(dates), max(dates)
    return None


def outstanding_centres(data):
    """Names of centres with outstanding returns (for the 'late submissions' picker)."""
    sheet = data["sheets"].get("outstanding")
    if not sheet:
        return []
    seen = OrderedDict()
    for r in sheet["rows"]:
        if sheet.get("matrix_dates") and not r.get("missed_dates"):
            continue
        seen.setdefault(key(r["centre"]), r["centre"])
    return sorted(seen.values(), key=lambda s: s.upper())


def analyse(data, cfg, late=(), period=None):
    warnings = list(data.get("warnings", []))
    tiers = cfg["severity_tiers"]
    late_keys = {key(n) for n in late}

    # ---- Outstanding ------------------------------------------------------
    out_sheet = data["sheets"].get("outstanding", {"rows": [], "columns": {}, "matrix_dates": []})
    has_days = "days" in out_sheet["columns"]
    has_date = "date" in out_sheet["columns"]
    is_matrix = bool(out_sheet.get("matrix_dates"))
    centres = OrderedDict()
    for r in out_sheet["rows"]:
        k = key(r["centre"])
        c = centres.setdefault(k, {"name": r["centre"], "region": "", "area": "", "sol": "",
                                   "dates": set(), "days": 0.0, "undated": 0})
        for f in ("region", "area", "sol"):
            if r.get(f) and not c[f]:
                c[f] = r[f]
        if is_matrix:
            c["dates"].update(r.get("missed_dates", []))
        elif has_days:
            c["days"] += r.get("days") if r.get("days") is not None else 1
            if r.get("date"):
                c["dates"].add(r["date"])
        elif has_date and r.get("date"):
            c["dates"].add(r["date"])
        else:
            c["undated"] += 1

    outstanding = []
    for k, c in centres.items():
        days = c["days"] if has_days else len(c["dates"]) + c["undated"]
        if days <= 0:
            continue  # calendar row with no missed day
        if k in late_keys:
            continue
        c["days"] = int(days) if float(days).is_integer() else days
        c["tier"] = tier_for(days, tiers)
        outstanding.append(c)
    outstanding.sort(key=lambda c: (-c["days"], c["name"].upper()))

    # ---- Completed --------------------------------------------------------
    comp_sheet = data["sheets"].get("completed", {"rows": [], "columns": {}})
    out_keys = {key(c["name"]) for c in outstanding}
    completed = OrderedDict()
    overlap = []
    for r in comp_sheet["rows"]:
        k = key(r["centre"])
        if k in out_keys:
            overlap.append(r["centre"])
            continue
        completed.setdefault(k, {"name": r["centre"], "region": r.get("region", ""), "late": False})
    # Calendar sheets: centres listed with no missed day count as compliant.
    for k, c in centres.items():
        if k not in out_keys and k not in completed and k not in late_keys:
            completed[k] = {"name": c["name"], "region": c["region"], "late": False}
    moved = []
    for k, c in centres.items():
        if k in late_keys:
            completed[k] = {"name": c["name"], "region": c["region"], "late": True}
            moved.append(c["name"])
    if overlap:
        warnings.append(
            f"{len(overlap)} centre(s) appear in both COMPLETED and OUTSTANDING; they were counted as outstanding: "
            + ", ".join(sorted(set(overlap))[:8]) + ("…" if len(set(overlap)) > 8 else ""))
    completed_list = sorted(completed.values(), key=lambda c: c["name"].upper())

    total = len(outstanding) + len(completed_list)
    total_days = sum(c["days"] for c in outstanding)

    # ---- Dates & regions --------------------------------------------------
    date_counts = Counter()
    for c in outstanding:
        for d in c["dates"]:
            date_counts[d] += 1

    has_region = any(c["region"] for c in outstanding) or any(c["region"] for c in completed_list)
    # Compliance per region is only meaningful if the compliant centres also carry a region.
    region_full = bool(completed_list) and sum(1 for c in completed_list if c["region"]) >= 0.8 * len(completed_list)
    region_rows = []
    if has_region:
        reg = OrderedDict()
        for c in outstanding:
            if not c["region"]:
                continue
            reg.setdefault(c["region"], {"outstanding": 0, "completed": 0, "days": 0})
            reg[c["region"]]["outstanding"] += 1
            reg[c["region"]]["days"] += c["days"]
        if region_full:
            for c in completed_list:
                if not c["region"]:
                    continue
                reg.setdefault(c["region"], {"outstanding": 0, "completed": 0, "days": 0})
                reg[c["region"]]["completed"] += 1
        for name, v in reg.items():
            v["name"] = name
            v["total"] = v["outstanding"] + v["completed"]
            v["rate"] = 100.0 * v["completed"] / v["total"] if v["total"] else 0
            region_rows.append(v)
        region_rows.sort(key=lambda v: (-v["outstanding"], -v["days"], v["name"]))

    tier_counts = OrderedDict((t["name"], 0) for t in sorted(tiers, key=lambda t: -t["min_days"]))
    for c in outstanding:
        tier_counts[c["tier"]] = tier_counts.get(c["tier"], 0) + 1

    # ---- Exceptions -------------------------------------------------------
    exc = None
    exc_sheet = data["sheets"].get("exception")
    if exc_sheet and exc_sheet["rows"]:
        cols = exc_sheet["columns"]
        pending_words = [key(w) for w in cfg.get("pending_status_words", [])]
        rows = []
        for r in exc_sheet["rows"]:
            n = r.get("exc_count")
            n = n if (n is not None and n > 0) else (0 if "exc_count" in cols and n == 0 else 1)
            status = r.get("status", "")
            pending = True if "status" not in cols else any(w and w in key(status) for w in pending_words)
            rows.append({**r, "n": n, "pending": pending})
        total_exc = sum(r["n"] for r in rows)
        pending_rows = [r for r in rows if r["pending"]]
        pending_total = sum(r["n"] for r in pending_rows)
        by_centre = Counter()
        names = {}
        for r in rows:
            by_centre[key(r["centre"])] += r["n"]
            names[key(r["centre"])] = r["centre"]
        by_theme = Counter()
        if "exc_type" in cols:
            for r in rows:
                by_theme[r.get("exc_type") or "Not specified"] += r["n"]
        # merge pending rows per centre + theme for a compact table
        merged = OrderedDict()
        for r in pending_rows:
            mk = (key(r["centre"]), key(r.get("exc_type", "")))
            m = merged.setdefault(mk, {"centre": r["centre"], "region": r.get("region", ""),
                                       "exc_type": r.get("exc_type", ""), "n": 0, "status": r.get("status", ""),
                                       "owner": r.get("owner", ""), "dates": set()})
            m["n"] += r["n"]
            if r.get("date"):
                m["dates"].add(r["date"])
        pending_table = sorted(merged.values(), key=lambda m: (-m["n"], m["centre"].upper()))
        exc = {
            "total": total_exc,
            "records": len(rows),
            "centres": len(by_centre),
            "pending": pending_total,
            "resolved": total_exc - pending_total,
            "has_status": "status" in cols,
            "has_theme": "exc_type" in cols,
            "has_owner": "owner" in cols,
            "top_centres": [(names[k], v) for k, v in by_centre.most_common(10)],
            "themes": by_theme.most_common(10),
            "pending_table": pending_table,
        }

    # ---- Period -----------------------------------------------------------
    if period and (period[0] or period[1]):
        start, end = period
    else:
        detected = detect_period(data)
        start, end = detected if detected else last_week()
        if not detected:
            warnings.append("No dates found in the file — the period was set to last week. Change it if needed.")

    report = {
        "period": (start, end),
        "period_text": fmt_period(start, end),
        "period_short": fmt_short_period(start, end),
        "total": total,
        "completed": completed_list,
        "outstanding": outstanding,
        "total_days": total_days,
        "compliance_rate": fmt_pct(len(completed_list), total),
        "outstanding_rate": fmt_pct(len(outstanding), total),
        "tiers": tier_counts,
        "tier_rules": sorted(tiers, key=lambda t: -t["min_days"]),
        "date_counts": sorted(date_counts.items()),
        "regions": region_rows,
        "has_region": has_region,
        "region_full": region_full,
        "has_area": any(c["area"] for c in outstanding),
        "has_dates": any(c["dates"] for c in outstanding),
        "moved_late": sorted(moved, key=str.upper),
        "exceptions": exc,
        "warnings": warnings,
        "source": data.get("file", ""),
        "sheets_used": {role: s["sheet"] for role, s in data["sheets"].items()},
        "columns_used": {role: s["columns"] for role, s in data["sheets"].items()},
        "row_counts": {role: len(s["rows"]) for role, s in data["sheets"].items()},
    }
    report["narrative"] = narrative(report)
    return report


def plural(n, word, many=None):
    n = int(round(n))
    return f"{n:,} {word if n == 1 else (many or word + 's')}"


def narrative(r):
    total, comp, out = r["total"], len(r["completed"]), len(r["outstanding"])
    if not total:
        return "No service centre records were found in the workbook for this period."
    parts = [
        f"For the period {r['period_text']}, {plural(total, 'service centre')} were reviewed for call-over attestation."
        if total != 1 else f"For the period {r['period_text']}, 1 service centre was reviewed for call-over attestation."
    ]
    if out == 0:
        parts.append(f"All {plural(total, 'centre')} achieved 100% compliance, with no outstanding call-over returns.")
    else:
        parts.append(
            f"{plural(comp, 'centre')} ({r['compliance_rate']}) achieved 100% compliance, while "
            f"{plural(out, 'centre')} ({r['outstanding_rate']}) had outstanding returns covering "
            f"{plural(r['total_days'], 'missed working day')}."
        )
        worst = r["tier_rules"][0]["name"] if r["tier_rules"] else ""
        n_worst = r["tiers"].get(worst, 0)
        top = r["outstanding"][0]
        if n_worst:
            parts.append(
                f"{plural(n_worst, 'centre')} {'falls' if n_worst == 1 else 'fall'} in the {worst} tier "
                f"({r['tier_rules'][0]['min_days']}+ days missed), led by {top['name']} with "
                f"{plural(top['days'], 'day')} outstanding."
            )
        else:
            parts.append(f"The highest defaulter is {top['name']} with {plural(top['days'], 'day')} outstanding.")
        if r["has_region"] and r["regions"] and r["regions"][0]["outstanding"]:
            reg = r["regions"][0]
            parts.append(f"{reg['name'].title()} region recorded the most defaulting centres ({reg['outstanding']}).")
    if r["moved_late"]:
        parts.append(f"{plural(len(r['moved_late']), 'centre')} that submitted late {'has' if len(r['moved_late']) == 1 else 'have'} been moved to 100% Compliance.")
    e = r["exceptions"]
    if e:
        txt = f"{plural(e['total'], 'exception')} {'was' if e['total'] == 1 else 'were'} logged across {plural(e['centres'], 'centre')}"
        if e["has_status"]:
            txt += f", of which {fmt_int(e['pending'])} {'remains' if e['pending'] == 1 else 'remain'} pending"
        parts.append(txt + ".")
    return " ".join(parts)
