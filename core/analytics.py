"""History-based insights across all saved weeks."""
import datetime as dt
from collections import defaultdict

from callover.analysis import fmt_dates

from .models import CentreResult, ExceptionItem, Period

WINDOW = 8  # weeks looked at for "repeat offenders"


def periods_asc():
    return list(Period.objects.filter(report_type="callover").order_by("start", "end"))


def short(p):
    """Week label for charts: the start date, e.g. '13 Jul'."""
    return f"{p.start.day} {p.start:%b}" + (f" {p.start:%y}" if p.start.year != dt.date.today().year else "")


def trend(periods):
    return {
        "labels": [short(p) for p in periods],
        "rate": [p.rate for p in periods],
        "outstanding": [p.outstanding for p in periods],
        "missed": [round(p.missed_days, 1) for p in periods],
        "pending": [p.exceptions_pending if p.exceptions_pending is not None else None for p in periods],
    }


def delta(cur, prev, attr, good_when="up", fmt="{:+g}"):
    """Change vs previous period, with whether that change is good."""
    if prev is None:
        return None
    a, b = getattr(cur, attr), getattr(prev, attr)
    if a is None or b is None:
        return None
    diff = round(a - b, 1)
    if diff == 0:
        return {"text": "no change", "good": None}
    good = diff > 0 if good_when == "up" else diff < 0
    return {"text": fmt.format(diff), "good": good, "up": diff > 0}


def results_by_centre(periods):
    """centre_id -> {period_id: CentreResult}"""
    ids = [p.id for p in periods]
    out = defaultdict(dict)
    for r in CentreResult.objects.filter(period_id__in=ids).select_related("centre"):
        out[r.centre_id][r.period_id] = r
    return out


def streak(history, periods):
    """How many of the most recent periods in a row the centre was outstanding (absent weeks are skipped)."""
    n = 0
    for p in reversed(periods):
        r = history.get(p.id)
        if r is None:
            continue
        if r.compliant:
            break
        n += 1
    return n


def repeat_offenders(periods, limit=12):
    recent = periods[-WINDOW:]
    if len(recent) < 2:
        return []
    by_centre = results_by_centre(recent)
    rows = []
    for cid, hist in by_centre.items():
        misses = [r for r in hist.values() if not r.compliant]
        if len(misses) < 2:
            continue
        centre = misses[0].centre
        rows.append({
            "centre": centre,
            "missed_weeks": len(misses),
            "weeks_seen": len(hist),
            "days": sum(r.days_missed for r in misses),
            "streak": streak(hist, recent),
            "dots": [("miss" if not hist[p.id].compliant else "ok") if p.id in hist else "none" for p in recent],
        })
    rows.sort(key=lambda r: (-r["missed_weeks"], -r["streak"], -r["days"], r["centre"].name))
    return rows[:limit]


def movers(cur, prev):
    """Centres that fixed themselves, and centres that newly started defaulting."""
    if not prev:
        return [], []
    now = {r.centre_id: r for r in cur.results.select_related("centre")}
    before = {r.centre_id: r for r in prev.results.all()}
    improved = [now[c].centre for c in now if not before.get(c, now[c]).compliant and now[c].compliant and c in before]
    new = [now[c] for c in now if not now[c].compliant and c in before and before[c].compliant]
    improved.sort(key=lambda c: c.name)
    new.sort(key=lambda r: (-r.days_missed, r.centre.name))
    return improved, new


def region_table(cur, prev):
    def table(period):
        agg = defaultdict(lambda: {"total": 0, "compliant": 0, "days": 0})
        for r in period.results.all():
            reg = r.region or "Unassigned"
            agg[reg]["total"] += 1
            agg[reg]["compliant"] += 1 if r.compliant else 0
            agg[reg]["days"] += r.days_missed
        return agg

    now = table(cur)
    if set(now) == {"Unassigned"}:
        return []
    before = table(prev) if prev else {}
    rows = []
    for reg, v in now.items():
        rate = 100.0 * v["compliant"] / v["total"] if v["total"] else 0
        b = before.get(reg)
        prev_rate = 100.0 * b["compliant"] / b["total"] if b and b["total"] else None
        rows.append({"region": reg, "total": v["total"], "compliant": v["compliant"],
                     "outstanding": v["total"] - v["compliant"], "days": v["days"], "rate": round(rate, 1),
                     "change": round(rate - prev_rate, 1) if prev_rate is not None else None})
    rows.sort(key=lambda r: (-r["rate"], r["outstanding"], r["region"]))
    for i, r in enumerate(rows, 1):
        r["rank"] = i
    return rows


def top_exception_types(period, limit=6):
    agg = defaultdict(float)
    for e in ExceptionItem.objects.filter(period=period):
        agg[e.exc_type or "Not specified"] += e.count
    return sorted(agg.items(), key=lambda t: -t[1])[:limit]


def centre_profile(centre):
    periods = periods_asc()
    hist = {r.period_id: r for r in centre.results.all()}
    timeline = []
    for p in periods:
        r = hist.get(p.id)
        if r is None:
            continue
        timeline.append({"period": p, "result": r,
                         "dates": fmt_dates(dt.date.fromisoformat(d) for d in r.missed_dates)})
    seen = len(timeline)
    misses = [t for t in timeline if not t["result"].compliant]
    exc = defaultdict(float)
    pending = 0.0
    for e in centre.exceptions.select_related("period"):
        exc[e.exc_type or "Not specified"] += e.count
        if e.pending and e.period_id == (periods[-1].id if periods else None):
            pending += e.count
    return {
        "timeline": timeline,
        "weeks_seen": seen,
        "weeks_missed": len(misses),
        "days_missed": sum(t["result"].days_missed for t in misses),
        "rate": round(100.0 * (seen - len(misses)) / seen, 1) if seen else 0,
        "streak": streak(hist, periods),
        "chart": {"labels": [short(t["period"]) for t in timeline],
                  "days": [t["result"].days_missed for t in timeline]},
        "exception_types": sorted(exc.items(), key=lambda t: -t[1])[:8],
        "pending_now": pending,
        "latest": timeline[-1] if timeline else None,
    }


def centre_table(query=""):
    periods = periods_asc()
    by_centre = results_by_centre(periods)
    from .models import Centre
    qs = Centre.objects.all()
    if query:
        qs = qs.filter(name__icontains=query) | qs.filter(region__icontains=query) | qs.filter(sol__icontains=query)
    latest = periods[-1] if periods else None
    rows = []
    for c in qs.distinct():
        hist = by_centre.get(c.id, {})
        if not hist:
            continue
        misses = [r for r in hist.values() if not r.compliant]
        latest_r = hist.get(latest.id) if latest else None
        rows.append({
            "centre": c,
            "weeks_seen": len(hist),
            "weeks_missed": len(misses),
            "days": sum(r.days_missed for r in misses),
            "rate": round(100.0 * (len(hist) - len(misses)) / len(hist), 1),
            "streak": streak(hist, periods),
            "latest": latest_r,
        })
    rows.sort(key=lambda r: (r["rate"], -r["days"], r["centre"].name))
    return rows
