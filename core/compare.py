"""Compare two periods: call-over months (or weeks), or two reports of the same type. Page + deck."""
import calendar
import datetime as dt
from collections import OrderedDict

from pptx.enum.shapes import MSO_SHAPE

from callover.config import find_file, load_config
from callover.deck import BOTTOM, CW, MX, TOP, W, H, Deck

from .models import CentreResult, Period, RegisterReport


def _month(d):
    return d.replace(day=1), d.replace(day=calendar.monthrange(d.year, d.month)[1])


def callover_options():
    """Months (aggregating their weeks) and single weeks, newest first."""
    periods = list(Period.objects.filter(report_type="callover").order_by("-start"))
    months = OrderedDict()
    for p in periods:
        months.setdefault(p.start.replace(day=1), []).append(p)
    opts = [{"value": f"m:{m:%Y-%m}", "label": f"{m:%B %Y} ({len(ps)} week{'s' if len(ps) != 1 else ''})"} for m, ps in months.items()]
    opts += [{"value": f"w:{p.pk}", "label": f"Week {p.label_long}"} for p in periods]
    return opts


def _periods_for(value):
    kind, _, v = value.partition(":")
    if kind == "w":
        p = Period.objects.filter(pk=v).first()
        return ([p], p.label_long) if p else ([], "")
    try:
        start = dt.date(int(v[:4]), int(v[5:7]), 1)
    except ValueError:
        return [], ""
    s, e = _month(start)
    ps = list(Period.objects.filter(report_type="callover", start__gte=s, start__lte=e).order_by("start"))
    return ps, f"{start:%B %Y}"


def _callover_side(periods, label):
    res = CentreResult.objects.filter(period__in=periods).select_related("centre")
    cent, regions = {}, {}
    for r in res:
        c = cent.setdefault(r.centre_id, {"centre": r.centre, "seen": 0, "ok": 0, "days": 0.0, "region": r.region})
        c["seen"] += 1
        c["ok"] += 1 if r.compliant else 0
        c["days"] += r.days_missed
        g = regions.setdefault((r.region or "Unassigned").title(), [0, 0])
        g[0] += 1
        g[1] += 1 if r.compliant else 0
    tot = sum(p.total for p in periods)
    comp = sum(p.compliant for p in periods)
    exc = [p.exceptions_pending for p in periods if p.exceptions_pending is not None]
    return {"label": label, "weeks": len(periods), "rate": round(100.0 * comp / tot, 1) if tot else 0,
            "defaulting": sum(p.outstanding for p in periods) / len(periods) if periods else 0,
            "missed": sum(p.missed_days for p in periods), "pending": sum(exc) / len(exc) if exc else None,
            "centres": cent, "regions": {k: round(100.0 * v[1] / v[0], 1) for k, v in regions.items()}}


def compare_callover(a_value, b_value):
    pa, la = _periods_for(a_value)
    pb, lb = _periods_for(b_value)
    if not pa or not pb:
        return None
    A, B = _callover_side(pa, la), _callover_side(pb, lb)
    metrics = [("Compliance rate (%)", A["rate"], B["rate"], "up"),
               ("Defaulting centres (avg per week)", round(A["defaulting"], 1), round(B["defaulting"], 1), "down"),
               ("Missed call-over days (total)", A["missed"], B["missed"], "down"),
               ("Missed days per week", round(A["missed"] / A["weeks"], 1), round(B["missed"] / B["weeks"], 1), "down")]
    if A["pending"] is not None and B["pending"] is not None:
        metrics.append(("Pending exceptions (avg per week)", round(A["pending"], 1), round(B["pending"], 1), "down"))
    movers = []
    for cid in set(A["centres"]) | set(B["centres"]):
        a, b = A["centres"].get(cid), B["centres"].get(cid)
        if not a or not b:
            continue
        ra, rb = 100.0 * a["ok"] / a["seen"], 100.0 * b["ok"] / b["seen"]
        movers.append({"centre": (a or b)["centre"], "region": ((a or b)["region"] or "").title(), "a": round(ra, 1), "b": round(rb, 1),
                       "change": round(rb - ra, 1), "days_a": a["days"], "days_b": b["days"]})
    improved = sorted([m for m in movers if m["change"] > 0 or (m["change"] == 0 and m["days_b"] < m["days_a"])],
                      key=lambda m: (-m["change"], m["days_b"] - m["days_a"]))[:10]
    worsened = sorted([m for m in movers if m["change"] < 0 or (m["change"] == 0 and m["days_b"] > m["days_a"])],
                      key=lambda m: (m["change"], m["days_a"] - m["days_b"]))[:10]
    regions = sorted(({"region": k, "a": A["regions"].get(k), "b": B["regions"].get(k),
                       "change": round(B["regions"][k] - A["regions"][k], 1) if k in A["regions"] and k in B["regions"] else None}
                      for k in set(A["regions"]) | set(B["regions"]) if k != "Unassigned"),
                     key=lambda r: -(r["change"] if r["change"] is not None else -999))
    return _finish("Call-over attestation", la, lb, metrics, improved, worsened, regions, [])


def register_options():
    out = OrderedDict()
    for rr in RegisterReport.objects.order_by("report_type", "-end"):
        out.setdefault(rr.report_type, {"name": rr.type_name, "reports": []})["reports"].append(rr)
    return out


def compare_register(a_id, b_id):
    A = RegisterReport.objects.filter(pk=a_id).first()
    B = RegisterReport.objects.filter(pk=b_id).first()
    if not A or not B or A.report_type != B.report_type:
        return None
    sa, sb = A.summary, B.summary
    lb_ = sa.get("labels", {})
    unit = sa.get("unit", "item")
    metrics = [(f"Total {unit}s", sa.get("total", 0), sb.get("total", 0), "down")]
    if sa.get("status_known") and sb.get("status_known"):
        metrics += [(lb_.get("open", "Open"), sa.get("open", 0), sb.get("open", 0), "down"),
                    (lb_.get("rate", "closure rate").capitalize() + " (%)", sa.get("closure_rate") or 0, sb.get("closure_rate") or 0, "up")]
    if sa.get("over_90") is not None and sb.get("over_90") is not None and (sa.get("ageing") or sb.get("ageing")):
        metrics.append(("Older than 90 days", sa.get("over_90", 0), sb.get("over_90", 0), "down"))
    if sa.get("by_currency") and sb.get("by_currency"):
        ca, cb = sa["by_currency"][0], next((c for c in sb["by_currency"] if c["currency"] == sa["by_currency"][0]["currency"]), None)
        if cb:
            metrics.append((f"Value still open ({ca['currency']})", round(ca["open"]), round(cb["open"]), "down"))

    def by(name_list):
        return {x["name"]: x for x in name_list}
    cats_a, cats_b = by(sa.get("by_category", [])), by(sb.get("by_category", []))
    cats = sorted(({"name": k, "a": cats_a.get(k, {}).get("count", 0), "b": cats_b.get(k, {}).get("count", 0)}
                   for k in set(cats_a) | set(cats_b)), key=lambda c: -(c["b"] - c["a"]))
    for c in cats:
        c["change"] = c["b"] - c["a"]
    ca_, cb_ = by(sa.get("top_centres", [])), by(sb.get("top_centres", []))
    movers = [{"centre": None, "name": k, "region": "", "a": ca_.get(k, {}).get("count", 0), "b": cb_.get(k, {}).get("count", 0)}
              for k in set(ca_) | set(cb_)]
    for m in movers:
        m["change"] = m["b"] - m["a"]
    improved = sorted([m for m in movers if m["change"] < 0], key=lambda m: m["change"])[:10]
    worsened = sorted([m for m in movers if m["change"] > 0], key=lambda m: -m["change"])[:10]
    ra, rb = by(sa.get("by_region", [])), by(sb.get("by_region", []))
    regions = sorted(({"region": k.title(), "a": ra.get(k, {}).get("count", 0), "b": rb.get(k, {}).get("count", 0),
                       "change": rb.get(k, {}).get("count", 0) - ra.get(k, {}).get("count", 0)} for k in set(ra) | set(rb)),
                     key=lambda r: r["change"])
    return _finish(A.type_name, A.label_long, B.label_long, metrics, improved, worsened, regions, cats, count_mode=True, unit=unit)


def _finish(title, la, lb, metrics, improved, worsened, regions, cats, count_mode=False, unit=""):
    rows = []
    for name, a, b, good in metrics:
        diff = round((b or 0) - (a or 0), 1)
        rows.append({"name": name, "a": a, "b": b, "diff": diff,
                     "good": None if diff == 0 else (diff > 0) == (good == "up")})
    takeaways = []
    head = rows[0] if not count_mode else next((r for r in rows if "rate" in r["name"].lower()), rows[0])
    if head["diff"]:
        takeaways.append(f"{head['name']} {'improved' if head['good'] else 'worsened'} from {head['a']:g} to {head['b']:g} "
                         f"({head['diff']:+g}).")
    else:
        takeaways.append(f"{head['name']} was unchanged at {head['b']:g}.")
    better = sum(1 for r in rows if r["good"])
    worse = sum(1 for r in rows if r["good"] is False)
    takeaways.append(f"{better} of {len(rows)} measures improved and {worse} got worse between {la} and {lb}.")
    if improved:
        n = improved[0].get("name") or improved[0]["centre"].name
        takeaways.append(f"Biggest improvement: {n}.")
    if worsened:
        n = worsened[0].get("name") or worsened[0]["centre"].name
        takeaways.append(f"Biggest deterioration: {n}; follow up with the Area Manager.")
    if cats:
        up = [c for c in cats if c["change"] > 0][:1]
        if up:
            takeaways.append(f"'{up[0]['name']}' rose the most ({up[0]['a']:g} → {up[0]['b']:g}).")
    return {"title": title, "a": la, "b": lb, "metrics": rows, "improved": improved, "worsened": worsened,
            "regions": regions, "cats": cats[:10], "takeaways": takeaways, "count_mode": count_mode, "unit": unit}


def build_deck(res, out_path):
    cfg = load_config()
    d = Deck(cfg, find_file(cfg.get("template_file", "")))
    d.footer_text = f"{cfg.get('division', '')}  |  Period comparison  |  {res['a']} vs {res['b']}"
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, 6.4, H, "primary")
    d.rect(s, 5.55, -0.9, 2.2, 2.2, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0.7, 1.25, 5.3, 0.4, cfg.get("organisation", "").upper(), size=13, bold=True, color="white")
    d.text(s, 0.7, 2.0, 5.4, 1.6, res["title"], size=30, bold=True, color="white")
    d.text(s, 0.7, 3.7, 5.4, 1.0, f"{res['a']}\nvs {res['b']}", size=20, color="white")
    d.text(s, 7.1, 6.0, 5.6, 0.4, f"Date: {dt.date.today():%d %B %Y}", size=13, color="muted")

    s = d.new_slide("At a Glance", f"{res['a']} compared with {res['b']}")
    rows = [[m["name"], f"{m['a']:,g}" if m["a"] is not None else "—", f"{m['b']:,g}" if m["b"] is not None else "—",
             f"{m['diff']:+,g}", "Better" if m["good"] else "Worse" if m["good"] is False else "Same"] for m in res["metrics"]]
    d.table(s, MX, TOP, 7.6, BOTTOM - TOP, ["Measure", res["a"], res["b"], "Change", ""], rows, [3.4, 1.4, 1.4, 1.1, 1.1],
            ["l", "c", "c", "c", "c"], max_row_h=0.75,
            styler=lambda r, c, v: {"bold": True, "color": "good" if v == "Better" else "primary" if v == "Worse" else "muted"} if c == 4 else {})
    d.insight(s, MX + 7.9, TOP, CW - 7.9, BOTTOM - TOP, res["takeaways"][:4], title="Key takeaways")

    if res["regions"]:
        regs = res["regions"][:12]
        s = d.new_slide("By Region", ("Compliance rate (%) in each period" if not res["count_mode"] else f"Number of {res['unit']}s in each period"))
        d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [r["region"] for r in regs],
                    [(res["a"], [r["a"] or 0 for r in regs], "ash"), (res["b"], [r["b"] or 0 for r in regs], "primary")],
                    horizontal=True, legend=True, gap=50, number_format="#,##0.#", axis_size=11)
        best = max((r for r in regs if r["change"] is not None), key=lambda r: r["change"] if not res["count_mode"] else -r["change"], default=None)
        worst = min((r for r in regs if r["change"] is not None), key=lambda r: r["change"] if not res["count_mode"] else -r["change"], default=None)
        body = ["Grey is the first period, red the second."]
        if best:
            body.append(f"Most improved: {best['region']} ({best['change']:+g}).")
        if worst and worst is not best:
            body.append(f"Most deteriorated: {worst['region']} ({worst['change']:+g}).")
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, body)

    def mover_rows(items):
        out = []
        for m in items[:8]:
            name = m.get("name") or m["centre"].name
            if res["count_mode"]:
                out.append([name, f"{m['a']:g}", f"{m['b']:g}", f"{m['change']:+g}"])
            else:
                out.append([name, f"{m['a']:g}%", f"{m['b']:g}%", f"{m['change']:+g} pts"])
        return out or [["None", "", "", ""]]
    s = d.new_slide("Biggest Movers", "Service centres that improved most, and those that deteriorated most")
    hw = (CW - 0.4) / 2
    d.text(s, MX, TOP, hw, 0.4, "Improved", size=15, bold=True, color="good")
    d.table(s, MX, TOP + 0.45, hw, BOTTOM - TOP - 0.45, ["Service Centre", res["a"][:14], res["b"][:14], "Change"],
            mover_rows(res["improved"]), [2.6, 1.1, 1.1, 1.0], ["l", "c", "c", "c"], max_row_h=0.5)
    d.text(s, MX + hw + 0.4, TOP, hw, 0.4, "Deteriorated", size=15, bold=True, color="primary")
    d.table(s, MX + hw + 0.4, TOP + 0.45, hw, BOTTOM - TOP - 0.45, ["Service Centre", res["a"][:14], res["b"][:14], "Change"],
            mover_rows(res["worsened"]), [2.6, 1.1, 1.1, 1.0], ["l", "c", "c", "c"], max_row_h=0.5)

    if res["cats"]:
        cats = res["cats"][:10]
        s = d.new_slide("By Type", f"Number of {res['unit']}s of each type in each period")
        d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [c["name"][:44] for c in cats],
                    [(res["a"], [c["a"] for c in cats], "ash"), (res["b"], [c["b"] for c in cats], "primary")],
                    horizontal=True, legend=True, gap=50, axis_size=11)
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP,
                  ["Grey is the first period, red the second."] + [f"'{c['name']}': {c['a']:g} → {c['b']:g}." for c in cats[:3]])
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, W, H, "primary")
    d.rect(s, W - 3.2, H - 2.6, 4.4, 4.4, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0, 2.55, W, 1.2, "Thank You", size=54, bold=True, color="white", align="c", anchor="m")
    d.save(out_path)
    return out_path


def default_pair():
    """Sensible default: the latest two months of call-over (or the latest two weeks)."""
    opts = callover_options()
    months = [o for o in opts if o["value"].startswith("m:")]
    if len(months) >= 2:
        return months[1]["value"], months[0]["value"]
    weeks = [o for o in opts if o["value"].startswith("w:")]
    if len(weeks) >= 2:
        return weeks[1]["value"], weeks[0]["value"]
    return None, None
