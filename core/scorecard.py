"""Centre QA scorecard: one 0–100 score per service centre per month, combining every report."""
import calendar
import datetime as dt
import io
from collections import OrderedDict

from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill

from callover.config import load_config

from .models import Centre, CentreResult, Period, RegisterItem, RegisterReport

AUDIT_TYPES = {"cctv"}  # every audited centre is a row; absent = not audited


def month_bounds(month):
    start = month.replace(day=1)
    return start, start.replace(day=calendar.monthrange(start.year, start.month)[1])


def available_months():
    months = set()
    for s, e in Period.objects.values_list("start", "end"):
        months.add(s.replace(day=1))
    for s, e in RegisterReport.objects.values_list("start", "end"):
        months.add(e.replace(day=1))
    return sorted(months, reverse=True)


def grade(score, grades):
    for threshold, letter in sorted(grades, key=lambda g: -g[0]):
        if score >= threshold:
            return letter
    return grades[-1][1] if grades else ""


def compute(month):
    cfg = load_config()
    sc = cfg.get("scorecard", {})
    comps = [c for c in sc.get("components", []) if c.get("weight", 0) > 0]
    grades = sc.get("grades", [[90, "A"], [75, "B"], [60, "C"], [0, "D"]])
    start, end = month_bounds(month)
    rows = OrderedDict()
    centres = {c.id: c for c in Centre.objects.all()}

    def row(cid):
        c = centres[cid]
        return rows.setdefault(cid, {"centre": c, "region": c.region, "parts": {}, "notes": {}})

    used = []
    for comp in comps:
        cid_ = comp["id"]
        if cid_ == "callover":
            periods = list(Period.objects.filter(report_type="callover", start__gte=start, start__lte=end))
            if not periods:
                continue
            used.append({**comp, "source": f"{len(periods)} week{'s' if len(periods) != 1 else ''} of call-over"})
            agg = {}
            for r in CentreResult.objects.filter(period__in=periods):
                a = agg.setdefault(r.centre_id, [0, 0, 0.0, r.region])
                a[0] += 1
                a[1] += 1 if r.compliant else 0
                a[2] += r.days_missed
            for cid, (seen, ok, days, region) in agg.items():
                rw = row(cid)
                rw["parts"]["callover"] = round(100.0 * ok / seen, 1)
                rw["notes"]["callover"] = f"{ok}/{seen} weeks compliant, {days:g} days missed"
                rw["region"] = rw["region"] or region
            continue
        rr = (RegisterReport.objects.filter(report_type=cid_, start__lte=end, end__gte=start).order_by("-end", "-uploaded_at").first())
        if rr is None:
            continue
        used.append({**comp, "source": f"{rr.type_name}, {rr.label_long}"})
        status_known = rr.summary.get("status_known")
        per = {}
        for it in RegisterItem.objects.filter(report=rr).exclude(centre=None):
            p = per.setdefault(it.centre_id, {"open": 0.0, "rows": 0})
            p["rows"] += 1
            if it.is_open or not status_known:
                p["open"] += 1 if cid_ in AUDIT_TYPES else it.count
        penalty = comp.get("penalty", 10)
        if cid_ in AUDIT_TYPES:
            for cid, p in per.items():
                rw = row(cid)
                rw["parts"][cid_] = 0.0 if p["open"] else 100.0
                rw["notes"][cid_] = "flagged" if p["open"] else "compliant"
        else:
            for cid, p in per.items():
                rw = row(cid)
                rw["parts"][cid_] = max(0.0, 100.0 - penalty * p["open"])
                rw["notes"][cid_] = f"{p['open']:g} open"
            for cid in list(rows):  # centres not listed in an issues report have nothing open
                if cid_ not in rows[cid]["parts"]:
                    rows[cid]["parts"][cid_] = 100.0
                    rows[cid]["notes"][cid_] = "none open"

    out = []
    for rw in rows.values():
        total_w = sum(c["weight"] for c in used if c["id"] in rw["parts"])
        if not total_w:
            continue
        score = sum(rw["parts"][c["id"]] * c["weight"] for c in used if c["id"] in rw["parts"]) / total_w
        rw["score"] = round(score, 1)
        rw["grade"] = grade(score, grades)
        rw["coverage"] = sum(1 for c in used if c["id"] in rw["parts"])
        out.append(rw)
    out.sort(key=lambda r: (-r["score"], r["centre"].name))
    for i, r in enumerate(out, 1):
        r["rank"] = i
    regions = OrderedDict()
    for r in out:
        g = regions.setdefault((r["region"] or "Unassigned").title(), [])
        g.append(r["score"])
    region_rows = sorted(({"region": k, "centres": len(v), "score": round(sum(v) / len(v), 1)} for k, v in regions.items()),
                         key=lambda x: -x["score"])
    dist = OrderedDict((g[1], 0) for g in sorted(grades, key=lambda g: -g[0]))
    for r in out:
        dist[r["grade"]] = dist.get(r["grade"], 0) + 1
    return {"month": start, "label": f"{start:%B %Y}", "rows": out, "components": used, "regions": region_rows,
            "grades": dist, "average": round(sum(r["score"] for r in out) / len(out), 1) if out else None}


def centre_score(centre):
    months = available_months()
    for m in months[:1]:
        res = compute(m)
        for r in res["rows"]:
            if r["centre"].id == centre.id:
                return {"month": res["label"], "row": r, "components": res["components"], "of": len(res["rows"])}
    return None


def workbook(res):
    wb = Workbook()
    ws = wb.active
    ws.title = "Scorecard"
    comps = res["components"]
    ws.append([f"Service Centre QA Scorecard – {res['label']}"])
    ws["A1"].font = Font(bold=True, size=14, color="C0272D")
    ws.append([])
    head = ["Rank", "Service Centre", "Region", "Overall Score", "Grade"] + [c["name"] for c in comps]
    ws.append(head)
    for c in ws[3]:
        c.fill, c.font = PatternFill("solid", fgColor="C0272D"), Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in res["rows"]:
        ws.append([r["rank"], r["centre"].name, (r["region"] or "").title(), r["score"], r["grade"]]
                  + [r["parts"].get(c["id"]) for c in comps])
    last = ws.max_row
    end_col = chr(ord("D") + len(comps) + 1)
    rule = ColorScaleRule(start_type="num", start_value=0, start_color="F8696B", mid_type="num", mid_value=75,
                          mid_color="FFEB84", end_type="num", end_value=100, end_color="63BE7B")
    ws.conditional_formatting.add(f"D4:D{last}", rule)
    if comps:
        ws.conditional_formatting.add(f"F4:{end_col}{last}", rule)
    for col, w in zip("ABCDEFGHIJK", [7, 32, 18, 14, 8, 18, 18, 18, 18, 18, 18]):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[3].height = 32
    ws.freeze_panes = "C4"
    m = wb.create_sheet("Method")
    m.append(["Component", "Weight", "Source", "How it's scored"])
    for c in m[1]:
        c.font = Font(bold=True)
    for c in comps:
        how = ("% of weeks fully compliant" if c["id"] == "callover" else
               "100 if compliant, 0 if flagged" if c["id"] in AUDIT_TYPES else
               f"100 minus {c.get('penalty', 10)} points per open item (minimum 0)")
        m.append([c["name"], c["weight"], c["source"], how])
    m.append([])
    m.append(["Overall = weighted average of the components available for each centre (weights re-balanced if a report doesn't cover it)."])
    for col, w in zip("ABCD", [30, 10, 50, 60]):
        m.column_dimensions[col].width = w
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def month_from(text):
    try:
        y, mth = (int(x) for x in text.split("-")[:2])
        return dt.date(y, mth, 1)
    except (ValueError, AttributeError):
        return None
