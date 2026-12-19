"""Why call-over was missed: capture the reason from each Area Manager's reply, then see the pattern."""
from collections import OrderedDict

from django.utils import timezone

from callover.config import load_config
from callover.reader import key

from . import analytics
from .models import Centre, CentreResult

KIND_LABELS = OrderedDict([("system", "System / infrastructure"), ("process", "Process / other units"),
                           ("people", "People / discipline"), ("other", "Other")])
KIND_COLOURS = {"system": "#7A1418", "process": "#E0A030", "people": "#C0272D", "other": "#A6A6A6"}


def reason_list():
    items = load_config().get("missed_callover_reasons") or [{"name": "Other", "kind": "other"}]
    return [{"name": r["name"], "kind": r.get("kind", "other") if r.get("kind") in KIND_LABELS else "other"} for r in items]


def kind_of(reason, rl=None):
    rl = rl or reason_list()
    return next((r["kind"] for r in rl if r["name"] == reason), "other")


def results_for_followup(fu):
    keys = [key(c["name"]) for c in fu.centres]
    centres = {c.key: c for c in Centre.objects.filter(key__in=keys)}
    out = []
    for c in fu.centres:
        centre = centres.get(key(c["name"]))
        r = CentreResult.objects.filter(period=fu.period, centre=centre).first() if centre else None
        out.append({"name": c["name"], "days": c["days"], "streak": c["streak"], "result": r})
    return out


def save_for_followup(fu, post):
    saved = 0
    for item in results_for_followup(fu):
        r = item["result"]
        if r is None:
            continue
        reason = post.get(f"reason_{r.pk}", "")
        note = post.get(f"note_{r.pk}", "").strip()[:300]
        if reason != r.reason or note != r.reason_note:
            r.reason, r.reason_note = reason, note
            r.save(update_fields=["reason", "reason_note"])
        saved += 1 if reason else 0
    if saved and fu.status in ("draft", "sent"):
        fu.status = "responded"
        fu.responded_at = timezone.now()
        fu.sent_at = fu.sent_at or timezone.now()
        fu.save(update_fields=["status", "responded_at", "sent_at"])
    return saved


def analyse(weeks=26):
    rl = reason_list()
    periods = analytics.periods_asc()[-weeks:]
    misses = list(CentreResult.objects.filter(period__in=periods, compliant=False).select_related("centre", "period"))
    explained = [m for m in misses if m.reason]
    by_reason = OrderedDict((r["name"], {"name": r["name"], "kind": r["kind"], "count": 0, "days": 0.0}) for r in rl)
    by_kind = OrderedDict((k, 0) for k in KIND_LABELS)
    for m in explained:
        b = by_reason.setdefault(m.reason, {"name": m.reason, "kind": "other", "count": 0, "days": 0.0})
        b["count"] += 1
        b["days"] += m.days_missed
        by_kind[b["kind"]] += 1
    reasons = sorted((b for b in by_reason.values() if b["count"]), key=lambda b: -b["count"])
    months = OrderedDict()
    for m in explained:
        lab = f"{m.period.start:%b %Y}"
        months.setdefault(lab, OrderedDict((k, 0) for k in KIND_LABELS))[kind_of(m.reason, rl)] += 1
    regions = OrderedDict()
    for m in explained:
        reg = (m.region or m.centre.region or "Unassigned").title()
        regions.setdefault(reg, OrderedDict((k, 0) for k in KIND_LABELS))[kind_of(m.reason, rl)] += 1
    region_rows = sorted(({"region": k, **v, "total": sum(v.values())} for k, v in regions.items()), key=lambda r: -r["total"])
    repeat = {}
    for m in explained:
        repeat.setdefault((m.centre_id, m.reason), []).append(m)
    repeated = sorted(({"centre": v[0].centre, "reason": r, "times": len(v), "kind": kind_of(r, rl)}
                       for (cid, r), v in repeat.items() if len(v) >= 2), key=lambda x: (-x["times"], x["centre"].name))
    n = len(explained)
    share = {k: round(100.0 * v / n, 1) if n else 0 for k, v in by_kind.items()}
    insight = []
    if n:
        top_kind = max(by_kind, key=by_kind.get)
        insight.append(f"Of {n} explained misses, {share[top_kind]}% were {KIND_LABELS[top_kind].lower()} related"
                       + (f" (mainly '{reasons[0]['name']}', {reasons[0]['count']})." if reasons else "."))
        if top_kind == "system":
            insight.append("This points to infrastructure, not staff discipline. Raise it with IT / Operations with the "
                           "centre list as evidence.")
        elif top_kind == "people":
            insight.append("This points to discipline and staffing. Training and Area Manager follow-up are the right levers.")
        elif top_kind == "process":
            insight.append("This points to hand-offs between units. Agree cut-off times with the units involved.")
        if repeated:
            r = repeated[0]
            insight.append(f"{r['centre'].name} has given '{r['reason']}' {r['times']} times: a recurring problem that needs a fix, not another reminder.")
    unexplained = len(misses) - n
    if misses and unexplained:
        insight.append(f"{unexplained} of {len(misses)} misses ({round(100.0 * unexplained / len(misses))}%) have no reason recorded yet.")
    return {"total_misses": len(misses), "explained": n, "unexplained": len(misses) - n, "reasons": reasons, "by_kind": by_kind,
            "share": share, "months": months, "regions": region_rows[:12], "repeated": repeated[:12], "insight": insight,
            "kinds": KIND_LABELS, "colours": KIND_COLOURS}


def week_summary(period):
    rl = reason_list()
    rows = list(period.results.filter(compliant=False))
    exp = [r for r in rows if r.reason]
    kinds = OrderedDict((k, 0) for k in KIND_LABELS)
    for r in exp:
        kinds[kind_of(r.reason, rl)] += 1
    return {"misses": len(rows), "explained": len(exp), "kinds": kinds}
