import datetime as dt
import json
import os
import traceback
from urllib.parse import quote

from django.conf import settings
from django.http import FileResponse, Http404, HttpResponse, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.views.decorators.http import require_POST

from callover.register import load_types

from . import analytics, contacts, documents, followups, services
from .emailing import make_eml
from .models import AIQuestion, AISettings, Centre, Contact, FollowUp, Period, RegisterItem, RegisterReport
from .services import ReadError


def nav_context(request):
    path = request.path
    section = ("upload" if path.startswith("/upload") else "reports" if path.startswith(("/reports", "/registers"))
               else "centres" if path.startswith("/centres") else "followups" if path.startswith("/followups")
               else "contacts" if path.startswith("/contacts") else "ai" if path.startswith("/ai")
               else "fo" if path.startswith("/fo/")
               else path.strip("/").split("/")[0] if path.strip("/").split("/")[0] in
               ("scorecard", "compare", "library", "team-files", "automation", "evidence", "training", "root-causes", "brief")
               else "dashboard")
    try:
        fo = followups.open_overview()
    except Exception:
        fo = {"to_send": 0, "overdue": 0, "awaiting": 0}
    return {"app_name": settings.APP_NAME, "app_version": settings.APP_VERSION, "section": section,
            "report_count": Period.objects.count() + RegisterReport.objects.count(),
            "followup_badge": fo["to_send"] + fo["overdue"],
            "fo_open": _fo_open(request), "fo_role_label": _fo_role_label(request), "server_mode": settings.SERVER_MODE,
            "ai_on": AISettings.get().enabled or os.environ.get("QACC_AI_MOCK") == "1"}


def _fo_open(request):
    try:
        from fieldops.models import CollectionException
        from fieldops.security import branch_filter, role_of
        if not request.user.is_authenticated or role_of(request.user) not in ("admin", "qa", "supervisor", "teller"):
            return 0
        return branch_filter(request.user, CollectionException.objects.filter(status="open")).count()
    except Exception:
        return 0


def _fo_role_label(request):
    from fieldops.models import ROLES
    from fieldops.security import role_of
    return dict(ROLES).get(role_of(request.user), "") if request.user.is_authenticated else ""


def latest_registers():
    """Most recent report of each non-call-over type, for the dashboard."""
    out, seen = [], set()
    names = {t["id"]: t["name"] for t in load_types()}
    for rr in RegisterReport.objects.order_by("-end", "-uploaded_at"):
        if rr.report_type in seen:
            continue
        seen.add(rr.report_type)
        rr.display_name = names.get(rr.report_type, rr.type_name)
        out.append(rr)
    return out


def _log(exc_text):
    try:
        with open(settings.DATA_DIR / "error_log.txt", "a", encoding="utf-8") as fh:
            fh.write(f"\n==== {dt.datetime.now():%Y-%m-%d %H:%M:%S} ====\n{exc_text}\n")
    except OSError:
        pass


def ping(request):
    return JsonResponse({"app": "qacc", "ok": True})


# ------------------------------------------------------------------ dashboard
def dashboard(request):
    periods = analytics.periods_asc()
    if not periods:
        return render(request, "core/welcome.html", {"registers": latest_registers(), "reminders": automation.reminders_overview()})
    cur = periods[-1]
    prev = periods[-2] if len(periods) > 1 else None
    improved, new = analytics.movers(cur, prev)
    worst = cur.results.filter(compliant=False).select_related("centre").order_by("-days_missed", "centre__name")[:8]
    ctx = {
        "cur": cur, "prev": prev,
        "d_rate": analytics.delta(cur, prev, "rate", "up", "{:+g} pts"),
        "d_out": analytics.delta(cur, prev, "outstanding", "down"),
        "d_days": analytics.delta(cur, prev, "missed_days", "down"),
        "d_pending": analytics.delta(cur, prev, "exceptions_pending", "down"),
        "trend_json": json.dumps(analytics.trend(periods[-26:])),
        "repeat": analytics.repeat_offenders(periods),
        "window": min(analytics.WINDOW, len(periods)),
        "window_periods": periods[-analytics.WINDOW:],
        "improved": improved, "new": new,
        "regions": analytics.region_table(cur, prev),
        "worst": worst,
        "exc_types": analytics.top_exception_types(cur),
        "n_periods": len(periods),
        "fo": followups.open_overview(),
        "cur_fu": followups.summary(cur)[1],
        "registers": latest_registers(),
        "reminders": automation.reminders_overview(),
        "activity": automation.recent_activity(5),
    }
    return render(request, "core/dashboard.html", ctx)


# --------------------------------------------------------------------- upload
def upload(request):
    if request.method == "GET":
        return render(request, "core/upload.html")
    files = request.FILES.getlist("files")
    if not files:
        return render(request, "core/upload.html", {"error": "Please choose an Excel file first."})
    if len(files) > 1:
        try:
            results = services.bulk_import_any(files)
        except Exception:
            _log(traceback.format_exc())
            return render(request, "core/upload.html", {"error": "Something went wrong during the import. Details are in data\\error_log.txt."})
        return render(request, "core/bulk_done.html", {"results": results,
                                                       "ok": sum(1 for r in results if r[2])})
    try:
        token = services.stage_upload(files[0])
        kind, _ = services.classify(token)
        if kind == "register":
            return render(request, "core/preview_register.html", {"info": services.register_preview(token)})
        info = services.preview(token)
    except ReadError as exc:
        return render(request, "core/upload.html", {"error": str(exc)})
    except Exception:
        _log(traceback.format_exc())
        return render(request, "core/upload.html", {"error": "Something went wrong reading this file. Details are in data\\error_log.txt."})
    return render(request, "core/preview.html", {"info": info})


@require_POST
def upload_confirm(request):
    token = request.POST.get("token", "")
    late = request.POST.getlist("late")
    try:
        start = dt.date.fromisoformat(request.POST.get("start", ""))
        end = dt.date.fromisoformat(request.POST.get("end", ""))
    except ValueError:
        try:
            info = services.preview(token)
        except ReadError as exc:
            return render(request, "core/upload.html", {"error": str(exc)})
        return render(request, "core/preview.html", {"info": info, "error": "Please fill in both dates."})
    if end < start:
        start, end = end, start
    try:
        period = services.commit(token, late, start, end)
    except ReadError as exc:
        return render(request, "core/upload.html", {"error": str(exc)})
    except PermissionError:
        return render(request, "core/upload.html", {"error": "A file is open in PowerPoint or Excel. Close it and try again."})
    except Exception:
        _log(traceback.format_exc())
        return render(request, "core/upload.html", {"error": "Something went wrong building the report. Details are in data\\error_log.txt."})
    return redirect(f"/reports/{period.pk}/?new=1")


# -------------------------------------------------------------------- reports
def report_list(request):
    t = request.GET.get("type", "")
    periods = list(Period.objects.all()) if t in ("", "callover") else []
    regs = RegisterReport.objects.all()
    if t and t != "callover":
        regs = regs.filter(report_type=t)
    elif t == "callover":
        regs = regs.none()
    used = set(RegisterReport.objects.values_list("report_type", flat=True))
    types = [{"id": x["id"], "name": x["name"]} for x in load_types() if x["id"] in used]
    return render(request, "core/report_list.html", {"periods": periods, "registers": list(regs), "types": types, "t": t})


def report_detail(request, pk):
    period = get_object_or_404(Period, pk=pk)
    periods = analytics.periods_asc()
    idx = next((i for i, p in enumerate(periods) if p.id == period.id), None)
    prev = periods[idx - 1] if idx else None
    outstanding = period.results.filter(compliant=False).select_related("centre").order_by("-days_missed", "centre__name")
    compliant = period.results.filter(compliant=True).select_related("centre").order_by("centre__name")
    hist = analytics.results_by_centre(periods[:idx + 1] if idx is not None else [period])
    out_rows = []
    for r in outstanding:
        h = hist.get(r.centre_id, {})
        out_rows.append({"r": r, "streak": analytics.streak(h, periods[:idx + 1]) if idx is not None else 1,
                         "dates": ", ".join(dt.date.fromisoformat(d).strftime("%d %b") for d in r.missed_dates)})
    ctx = {
        "p": period, "prev": prev, "out_rows": out_rows, "compliant": compliant,
        "d_rate": analytics.delta(period, prev, "rate", "up", "{:+g} pts"),
        "d_out": analytics.delta(period, prev, "outstanding", "down"),
        "d_days": analytics.delta(period, prev, "missed_days", "down"),
        "exc_types": analytics.top_exception_types(period),
        "regions": analytics.region_table(period, prev),
        "new": request.GET.get("new") == "1",
        "rebuilt": request.GET.get("rebuilt") == "1",
        "error": request.GET.get("error", ""),
        "ai_msg": request.GET.get("ai", ""), "ai_err": request.GET.get("aierr", ""), "kind": "reports", "obj": period,
    }
    return render(request, "core/report_detail.html", ctx)


def report_download(request, pk):
    period = get_object_or_404(Period, pk=pk)
    path = settings.REPORT_DIR / period.deck_file
    if not period.deck_file or not path.exists():
        raise Http404("Deck not found. Use 'Rebuild deck'.")
    return FileResponse(open(path, "rb"), as_attachment=True, filename=period.deck_file)


@require_POST
def report_rebuild(request, pk):
    period = get_object_or_404(Period, pk=pk)
    try:
        new = services.rebuild(period)
    except ReadError as exc:
        return redirect(f"/reports/{pk}/?error={quote(str(exc))}")
    except Exception:
        _log(traceback.format_exc())
        return redirect(f"/reports/{pk}/?error=" + quote("Rebuild failed. Details are in data/error_log.txt."))
    return redirect(f"/reports/{new.pk}/?rebuilt=1")


@require_POST
def report_delete(request, pk):
    period = get_object_or_404(Period, pk=pk)
    services.delete_period(period)
    return redirect("/reports/")


# -------------------------------------------------------------------- centres
def centre_list(request):
    q = request.GET.get("q", "").strip()
    rows = analytics.centre_table(q)
    return render(request, "core/centre_list.html", {"rows": rows, "q": q,
                                                     "latest": Period.objects.filter(report_type="callover").first()})


def centre_detail(request, pk):
    centre = get_object_or_404(Centre, pk=pk)
    prof = analytics.centre_profile(centre)
    flags = []
    for rr in latest_registers():
        its = list(RegisterItem.objects.filter(report=rr, centre=centre))
        if its:
            open_n = sum(i.count for i in its if i.is_open)
            flags.append({"rr": rr, "items": its[:6], "n": len(its), "open": open_n,
                          "lb": rr.summary.get("labels", {}), "status_known": rr.summary.get("status_known")})
    from . import scorecard as _sc
    return render(request, "core/centre_detail.html", {"c": centre, "prof": prof, "flags": flags, "score": _sc.centre_score(centre),
                                                       "chart_json": json.dumps(prof["chart"])})


def handler500(request):
    return HttpResponse("Something went wrong. Details are in data/error_log.txt.", status=500)


# ------------------------------------------------------- memo + email summary
def _eml_response(data, name):
    resp = HttpResponse(data, content_type="message/rfc822")
    resp["Content-Disposition"] = f'attachment; filename="{name}"'
    return resp


def report_memo(request, pk):
    period = get_object_or_404(Period, pk=pk)
    data, name = documents.build_memo(period)
    resp = HttpResponse(data, content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    resp["Content-Disposition"] = f'attachment; filename="{name}"'
    return resp


def report_email(request, pk):
    period = get_object_or_404(Period, pk=pk)
    em = documents.summary_email(period)
    if request.GET.get("download"):
        deck = settings.REPORT_DIR / period.deck_file if period.deck_file else None
        data = make_eml(em["to"], em["cc"], em["subject"], em["html"], em["text"], [str(deck)] if deck else [])
        return _eml_response(data, f"Call-Over Summary - {period.label}.eml")
    return render(request, "core/email_preview.html", {"em": em, "back": f"/reports/{pk}/", "title": period.label_long,
                                                       "download": f"/reports/{pk}/email/?download=1"})


# --------------------------------------------------------- other report types
def register_preview(request):
    token = request.GET.get("token", "")
    try:
        info = services.register_preview(token, request.GET.get("type") or None)
    except ReadError as exc:
        return render(request, "core/upload.html", {"error": str(exc)})
    return render(request, "core/preview_register.html", {"info": info})


@require_POST
def register_confirm(request):
    token, type_id = request.POST.get("token", ""), request.POST.get("type", "")
    if type_id == "callover":
        try:
            return render(request, "core/preview.html", {"info": services.preview(token)})
        except ReadError as exc:
            return render(request, "core/upload.html", {"error": str(exc)})
    try:
        start = dt.date.fromisoformat(request.POST.get("start", ""))
        end = dt.date.fromisoformat(request.POST.get("end", ""))
    except ValueError:
        info = services.register_preview(token, type_id)
        info["error"] = "Please fill in both dates."
        return render(request, "core/preview_register.html", {"info": info})
    if end < start:
        start, end = end, start
    try:
        rr = services.register_commit(token, type_id, start, end)
    except ReadError as exc:
        return render(request, "core/upload.html", {"error": str(exc)})
    except Exception:
        _log(traceback.format_exc())
        return render(request, "core/upload.html", {"error": "Something went wrong building the report. Details are in data\\error_log.txt."})
    return redirect(f"/registers/{rr.pk}/?new=1")


def register_detail(request, pk):
    rr = get_object_or_404(RegisterReport, pk=pk)
    s = rr.summary
    items = rr.items.all()
    open_items = items.filter(is_open=True) if s.get("status_known") else items
    open_items = open_items.order_by("-age_days", "-amount", "-count")[:200]
    prev = RegisterReport.objects.filter(report_type=rr.report_type, end__lt=rr.start).order_by("-end").first()
    charts = {"cat": [[c["name"], c["count"]] for c in s.get("by_category", [])[:10]],
              "region": [[r["name"].title(), r["count"], r["open"]] for r in s.get("by_region", [])],
              "sev": [[r["name"], r["count"]] for r in s.get("by_severity", [])],
              "age": [[b["label"], b["count"]] for b in s.get("ageing", [])]}
    return render(request, "core/register_detail.html", {
        "rr": rr, "s": s, "lb": s.get("labels", {}), "open_items": open_items, "n_open_items": len(open_items),
        "prev": prev, "charts_json": json.dumps(charts), "new": request.GET.get("new") == "1",
        "rebuilt": request.GET.get("rebuilt") == "1", "error": request.GET.get("error", ""),
        "history": RegisterReport.objects.filter(report_type=rr.report_type).order_by("start"),
        "ai_msg": request.GET.get("ai", ""), "ai_err": request.GET.get("aierr", ""), "kind": "registers", "obj": rr})


def register_download(request, pk):
    rr = get_object_or_404(RegisterReport, pk=pk)
    path = settings.REPORT_DIR / rr.deck_file
    if not rr.deck_file or not path.exists():
        raise Http404("Deck not found. Use 'Rebuild deck'.")
    return FileResponse(open(path, "rb"), as_attachment=True, filename=rr.deck_file)


@require_POST
def register_rebuild(request, pk):
    rr = get_object_or_404(RegisterReport, pk=pk)
    try:
        new = services.register_rebuild(rr)
    except ReadError as exc:
        return redirect(f"/registers/{pk}/?error={quote(str(exc))}")
    except Exception:
        _log(traceback.format_exc())
        return redirect(f"/registers/{pk}/?error=" + quote("Rebuild failed. Details are in data/error_log.txt."))
    return redirect(f"/registers/{new.pk}/?rebuilt=1")


@require_POST
def register_delete(request, pk):
    services.register_delete(get_object_or_404(RegisterReport, pk=pk))
    return redirect("/reports/")


def register_email(request, pk):
    rr = get_object_or_404(RegisterReport, pk=pk)
    em = documents.register_summary_email(rr)
    if request.GET.get("download"):
        deck = settings.REPORT_DIR / rr.deck_file if rr.deck_file else None
        data = make_eml(em["to"], em["cc"], em["subject"], em["html"], em["text"], [str(deck)] if deck else [])
        return _eml_response(data, f"{rr.type_name} - {rr.label}.eml".replace("/", "-").replace("&", "and"))
    return render(request, "core/email_preview.html", {"em": em, "back": f"/registers/{pk}/", "title": f"{rr.type_name} · {rr.label_long}",
                                                       "download": f"/registers/{pk}/email/?download=1"})


# ----------------------------------------------------------------- follow-ups
def followups_page(request):
    periods = list(Period.objects.filter(report_type="callover").order_by("-start"))
    if not periods:
        return render(request, "core/followups.html", {"periods": []})
    pid = request.GET.get("period")
    period = next((p for p in periods if str(p.pk) == pid), periods[0])
    fus, stats = followups.summary(period)
    from . import reasons as _rs
    for f in fus:
        f.reason_rows = _rs.results_for_followup(f)
    missing = []
    if period.outstanding:
        from .contacts import ContactBook
        book = ContactBook()
        missing = [d for d in followups.defaulters(period) if book.find(d["centre"], d["region"]) is None]
    return render(request, "core/followups.html", {
        "periods": periods, "period": period, "fus": fus, "stats": stats, "missing": missing,
        "n_contacts": Contact.objects.count(), "msg": request.GET.get("msg", ""),
        "levels": followups.levels(), "reason_list": _rs.reason_list()})


@require_POST
def followup_generate(request):
    period = get_object_or_404(Period, pk=request.POST.get("period"))
    made, missing = followups.generate(period, regenerate=request.POST.get("regenerate") == "1")
    msg = f"{made} draft email{'s' if made != 1 else ''} created."
    if missing:
        msg += f" {len(missing)} centre{'s have' if len(missing) != 1 else ' has'} no contact yet."
    return redirect(f"/followups/?period={period.pk}&msg={quote(msg)}")


def followup_eml(request, pk):
    f = get_object_or_404(FollowUp, pk=pk)
    data = make_eml(f.to, f.cc, f.subject, f.body_html, f.body_text)
    safe = "".join(ch for ch in f.recipient if ch.isalnum() or ch in " .-_").strip() or "follow-up"
    return _eml_response(data, f"{f.level_name} - {safe} - {f.period.label}.eml")


@require_POST
def followup_update(request, pk):
    from django.utils import timezone
    f = get_object_or_404(FollowUp, pk=pk)
    status = request.POST.get("status")
    if status in dict(FollowUp.STATUSES):
        f.status = status
        if status == "sent" and not f.sent_at:
            f.sent_at = timezone.now()
        if status in ("responded", "resolved") and not f.responded_at:
            f.responded_at = timezone.now()
            f.sent_at = f.sent_at or timezone.now()
        if status == "draft":
            f.sent_at = f.responded_at = None
    if "note" in request.POST:
        f.note = request.POST.get("note", "")[:2000]
    f.save()
    if request.headers.get("x-requested-with") == "fetch":
        return JsonResponse({"ok": True, "status": f.get_status_display()})
    return redirect(f"/followups/?period={f.period_id}#fu{f.pk}")


# ------------------------------------------------------------------- contacts
def contacts_page(request):
    msg = err = ""
    if request.method == "POST" and request.FILES.get("file"):
        try:
            c, u, sk = contacts.import_contacts(request.FILES["file"])
            msg = f"Imported: {c} new, {u} updated" + (f", {sk} rows skipped (no email)." if sk else ".")
        except ReadError as exc:
            err = str(exc)
        except Exception:
            _log(traceback.format_exc())
            err = "Something went wrong reading that file. Details are in data\\error_log.txt."
    rows = list(Contact.objects.all())
    known = Centre.objects.count()
    book = contacts.ContactBook()
    covered = sum(1 for c in Centre.objects.all() if book.find(c))
    return render(request, "core/contacts.html", {"rows": rows, "msg": msg or request.GET.get("msg", ""), "err": err,
                                                  "known": known, "covered": covered,
                                                  "edit": Contact.objects.filter(pk=request.GET.get("edit") or 0).first()})


def contacts_template(request):
    resp = HttpResponse(contacts.template_workbook(),
                        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    resp["Content-Disposition"] = 'attachment; filename="Area Manager Contacts.xlsx"'
    return resp


@require_POST
def contact_save(request):
    from callover.reader import key
    scope = request.POST.get("scope", "centre")
    label = request.POST.get("label", "").strip()
    email = request.POST.get("email", "").strip()
    if not label or "@" not in email:
        return redirect("/contacts/?msg=" + quote("Please fill in the name of the centre/area/region and a valid email."))
    data = {"label": label, "name": request.POST.get("name", "").strip(), "email": email,
            "cc": request.POST.get("cc", "").strip(), "escalate_to": request.POST.get("escalate_to", "").strip()}
    pk = request.POST.get("pk")
    if pk:
        Contact.objects.filter(pk=pk).update(scope=scope, key=key(label), **data)
    else:
        Contact.objects.update_or_create(scope=scope, key=key(label), defaults=data)
    return redirect("/contacts/?msg=" + quote("Contact saved."))


@require_POST
def contact_delete(request, pk):
    Contact.objects.filter(pk=pk).delete()
    return redirect("/contacts/?msg=" + quote("Contact deleted."))


# ----------------------------------------------------------------- AI analyst
from . import ai  # noqa: E402

SUGGESTED = [
    "Which centres have missed call-over 3 or more weeks in a row?",
    "Summarise this week's call-over results for my Head of Operations in 5 bullet points.",
    "Which region has improved the most over the last 4 weeks, and which has got worse?",
    "Compare this week with last week. What changed and why should I care?",
    "Which exception types are rising?",
    "Across all my reports, which 5 service centres need the most attention right now?",
    "What should I focus on in my next meeting with Area Managers?",
    "Is our overall compliance trend improving? Show me a chart.",
]


def _ai_rows(qs):
    rows = []
    for q in qs:
        chart = ai.decode_obj(q.chart) if q.chart else None
        rows.append({"q": q, "html": ai.render_markdown(ai.decode(q.answer)), "chart_json": json.dumps(chart) if chart else ""})
    return rows


def ai_page(request):
    st = AISettings.get()
    if request.method == "POST":
        question = request.POST.get("question", "").strip()[:2000]
        if question:
            thread = int(request.POST.get("thread") or ai.current_thread())
            ai.ask(question, thread)
            return redirect(f"/ai/?thread={thread}#latest")
        return redirect("/ai/")
    thread = int(request.GET.get("thread") or ai.current_thread())
    qs = AIQuestion.objects.filter(thread=thread).order_by("created")
    return render(request, "core/ai.html", {"st": st, "rows": _ai_rows(qs), "thread": thread, "suggested": SUGGESTED,
                                            "mock": os.environ.get("QACC_AI_MOCK") == "1",
                                            "has_data": Period.objects.exists() or RegisterReport.objects.exists(),
                                            "past": AIQuestion.objects.exclude(thread=thread).order_by("-created")[:8]})


@require_POST
def ai_new(request):
    return redirect(f"/ai/?thread={ai.current_thread() + 1}")


def ai_settings(request):
    st = AISettings.get()
    msg = err = ""
    if request.method == "POST":
        if request.POST.get("action") == "test":
            try:
                reply = ai.test_connection()
                msg = f"Connected. The AI replied: “{reply}”."
            except ai.AIError as exc:
                err = str(exc)
        elif request.POST.get("action") == "remove":
            st.api_key = ""
            st.save()
            msg = "API key removed. The AI analyst is now switched off."
        else:
            key_in = request.POST.get("api_key", "").strip()
            if key_in and not key_in.startswith("•"):
                st.api_key = key_in
            st.model = request.POST.get("model", st.model) if request.POST.get("model") in dict(ai.MODELS) else st.model
            st.share_names = request.POST.get("share_names") == "on"
            st.share_amounts = request.POST.get("share_amounts") == "on"
            st.save()
            msg = "Settings saved."
    masked = ("•" * 12 + st.api_key[-4:]) if st.api_key else ""
    return render(request, "core/ai_settings.html", {"st": st, "masked": masked, "models": ai.MODELS, "msg": msg, "err": err})


def ai_context(request):
    return render(request, "core/ai_context.html", {"context": ai.build_context(), "st": AISettings.get()})


@require_POST
def ai_commentary(request, kind, pk):
    if kind not in ("reports", "registers"):
        raise Http404()
    obj = get_object_or_404(Period if kind == "reports" else RegisterReport, pk=pk)
    back = f"/{kind}/{pk}/"
    if request.POST.get("action") == "save":
        obj.ai_summary = request.POST.get("text", "").strip()[:5000]
        obj.save(update_fields=["ai_summary"])
        return redirect(back + "?" + "ai=" + quote("Commentary saved. It is now used in the memo and email summary.") + "#ai")
    if request.POST.get("action") == "clear":
        obj.ai_summary = ""
        obj.save(update_fields=["ai_summary"])
        return redirect(back + "#ai")
    try:
        obj.ai_summary = ai.commentary(obj)
        obj.save(update_fields=["ai_summary"])
    except ai.AIError as exc:
        return redirect(back + "?aierr=" + quote(str(exc)) + "#ai")
    return redirect(back + "?ai=" + quote("Draft written. Please read and edit it, then click Save.") + "#ai")


# ======================================================================= v4
from . import automation, checker, compare, evidence, library, scorecard, training  # noqa: E402
from .models import Activity, ExceptionGuide, Reminder  # noqa: E402


def _file_response(data, name, ctype):
    resp = HttpResponse(data, content_type=ctype)
    resp["Content-Disposition"] = f'attachment; filename="{name}"'
    return resp


PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _generated(name):
    folder = settings.DATA_DIR / "generated"
    folder.mkdir(exist_ok=True)
    return folder / name


# ---------------------------------------------------------------- scorecard
def scorecard_page(request):
    months = scorecard.available_months()
    month = scorecard.month_from(request.GET.get("month", "")) or (months[0] if months else None)
    res = scorecard.compute(month) if month else None
    region = request.GET.get("region", "")
    rows = res["rows"] if res else []
    if region:
        rows = [r for r in rows if (r["region"] or "").title() == region]
    return render(request, "core/scorecard.html", {"months": months, "month": month, "res": res, "rows": rows,
                                                   "region": region, "cfg_components": res["components"] if res else []})


def scorecard_xlsx(request):
    month = scorecard.month_from(request.GET.get("month", ""))
    if not month:
        raise Http404()
    res = scorecard.compute(month)
    return _file_response(scorecard.workbook(res), f"Service Centre Scorecard - {month:%Y-%m %B}.xlsx", XLSX)


# ---------------------------------------------------------------- compare
def compare_page(request):
    kind = request.GET.get("kind", "callover")
    regs = compare.register_options()
    a, b = request.GET.get("a"), request.GET.get("b")
    res = None
    if kind == "callover":
        if not (a and b):
            a, b = compare.default_pair()
        res = compare.compare_callover(a, b) if a and b else None
        options = compare.callover_options()
    else:
        group = regs.get(kind)
        options = [{"value": str(r.pk), "label": r.label_long} for r in (group["reports"] if group else [])]
        if not (a and b) and len(options) >= 2:
            a, b = options[1]["value"], options[0]["value"]
        res = compare.compare_register(a, b) if a and b else None
    if res and request.GET.get("deck"):
        path = _generated(f"Comparison - {res['title']} - {res['a']} vs {res['b']}.pptx".replace("/", "-").replace("&", "and"))
        compare.build_deck(res, str(path))
        return FileResponse(open(path, "rb"), as_attachment=True, filename=path.name)
    return render(request, "core/compare.html", {"kind": kind, "regs": regs, "options": options, "a": a, "b": b, "res": res,
                                                 "query": request.GET.urlencode()})


# ---------------------------------------------------------------- library
def library_page(request):
    msg, err = request.GET.get("msg", ""), ""
    if request.method == "POST" and request.FILES.get("file"):
        try:
            made, upd = library.import_workbook(request.FILES["file"])
            msg = f"Imported: {made} new, {upd} updated."
        except ReadError as exc:
            err = str(exc)
    q = request.GET.get("q", "").strip()
    guides = ExceptionGuide.objects.all()
    if q:
        guides = guides.filter(name__icontains=q) | guides.filter(aliases__icontains=q) | guides.filter(training_topic__icontains=q)
    return render(request, "core/library.html", {"guides": guides.distinct(), "q": q, "msg": msg, "err": err,
                                                 "edit": ExceptionGuide.objects.filter(pk=request.GET.get("edit") or 0).first(),
                                                 "new": request.GET.get("new") == "1",
                                                 "prefill": request.GET.get("name", ""), "risks": ExceptionGuide.RISKS})


@require_POST
def library_save(request):
    name = request.POST.get("name", "").strip()
    if not name:
        return redirect("/library/?msg=" + quote("The exception name is required."))
    data = {"name": name, "aliases": request.POST.get("aliases", "").strip(),
            "risk": request.POST.get("risk") if request.POST.get("risk") in ("High", "Medium", "Low") else "Medium",
            "effect": request.POST.get("effect", "").strip(), "preventive_action": request.POST.get("action", "").strip(),
            "training_topic": request.POST.get("topic", "").strip()}
    pk = request.POST.get("pk")
    if pk:
        ExceptionGuide.objects.filter(pk=pk).update(**data)
    else:
        ExceptionGuide.objects.update_or_create(name=name, defaults=data)
    return redirect("/library/?msg=" + quote(f"Saved '{name}'."))


@require_POST
def library_delete(request, pk):
    ExceptionGuide.objects.filter(pk=pk).delete()
    return redirect("/library/?msg=" + quote("Deleted."))


def library_export(request):
    return _file_response(library.export_workbook(), "Exception Library.xlsx", XLSX)


def risk_review(request, pk):
    rr = get_object_or_404(RegisterReport, pk=pk)
    path = _generated(f"QA Risk Review - {rr.label}.pptx")
    library.build_risk_review(rr, str(path))
    return FileResponse(open(path, "rb"), as_attachment=True, filename=path.name)


# ------------------------------------------------------- templates + checker
def team_files(request):
    ctx = {"options": checker.template_options(), "n_centres": Centre.objects.count()}
    if request.method == "POST" and request.FILES.get("file"):
        try:
            ctx["result"] = checker.check_file(request.FILES["file"])
        except Exception:
            _log(traceback.format_exc())
            ctx["error"] = "Couldn't check that file. Is it a valid .xlsx? Details are in data\\error_log.txt."
    return render(request, "core/team_files.html", ctx)


def template_download(request, type_id):
    data, name = checker.build_template(type_id)
    if data is None:
        raise Http404()
    return _file_response(data, name, XLSX)


def check_download(request, token):
    if not token.isalnum():
        raise Http404()
    path = settings.DATA_DIR / "checks" / f"{token}_checked.xlsx"
    if not path.exists():
        raise Http404()
    name = request.GET.get("name", "CHECKED.xlsx")
    name = "".join(ch for ch in name if ch.isalnum() or ch in " .-_()") or "CHECKED.xlsx"
    return FileResponse(open(path, "rb"), as_attachment=True, filename=name)


# --------------------------------------------------------------- automation
def automation_page(request):
    msg = request.GET.get("msg", "")
    if request.method == "POST":
        action = request.POST.get("action")
        if action == "check":
            n = automation.process_inbox(min_age_seconds=0)
            msg = f"Checked the inbox: {n} file{'s' if n != 1 else ''} handled." if n else "Checked the inbox: no new files."
        elif action == "save_reminder":
            data = {"name": request.POST.get("name", "").strip() or "Reminder",
                    "report_type": request.POST.get("report_type", "callover"),
                    "cadence": request.POST.get("cadence", "weekly"),
                    "weekday": int(request.POST.get("weekday") or 0),
                    "day_of_month": max(1, min(28, int(request.POST.get("day_of_month") or 5))),
                    "active": True}
            if request.POST.get("pk"):
                Reminder.objects.filter(pk=request.POST["pk"]).update(**data)
            else:
                Reminder.objects.create(**data)
            msg = "Reminder saved."
        elif action == "delete_reminder":
            Reminder.objects.filter(pk=request.POST.get("pk")).delete()
            msg = "Reminder deleted."
        elif action == "clear_log":
            Activity.objects.all().delete()
            msg = "Activity log cleared."
        return redirect("/automation/?msg=" + quote(msg))
    types = [{"id": "callover", "name": "Call-over attestation"}] + [{"id": t["id"], "name": t["name"]} for t in load_types()]
    return render(request, "core/automation.html", {
        "msg": msg, "inbox": automation.inbox_path_display(), "pending": automation.pending_files(),
        "activity": Activity.objects.all()[:40], "reminders": automation.reminders_overview(), "types": types,
        "edit": Reminder.objects.filter(pk=request.GET.get("edit") or 0).first(), "weekdays": Reminder.WEEKDAYS})


# ------------------------------------------------------------------ evidence
def evidence_page(request):
    today = dt.date.today()
    q_start = dt.date(today.year, 3 * ((today.month - 1) // 3) + 1, 1)
    first = Period.objects.order_by("start").first()
    if request.method == "POST":
        try:
            start = dt.date.fromisoformat(request.POST.get("start"))
            end = dt.date.fromisoformat(request.POST.get("end"))
        except (TypeError, ValueError):
            return render(request, "core/evidence.html", {"error": "Please choose both dates."})
        if end < start:
            start, end = end, start
        try:
            data, name, _ = evidence.build_pack(start, end)
        except Exception:
            _log(traceback.format_exc())
            return render(request, "core/evidence.html", {"error": "Couldn't build the pack. Details are in data\\error_log.txt."})
        return _file_response(data, name, "application/zip")
    return render(request, "core/evidence.html", {
        "start": (first.start if first else q_start), "end": today,
        "presets": [("This quarter", q_start, today), ("Last 30 days", today - dt.timedelta(days=30), today),
                    ("All time", first.start if first else q_start, today)]})


# ------------------------------------------------------------------ training
def training_page(request):
    res = training.analyse()
    return render(request, "core/training.html", {"res": res, "topics": res["topics"]})


def training_deck(request, rank):
    res = training.analyse()
    topic = next((t for t in res["topics"] if t["rank"] == rank), None)
    if not topic:
        raise Http404()
    path = _generated(f"Training - {topic['name'].replace('/', '-').replace('&', 'and')}.pptx")
    training.build_deck(topic, res["latest"], str(path))
    return FileResponse(open(path, "rb"), as_attachment=True, filename=path.name)


# ================================================================ reasons + brief
from . import brief as brief_mod, reasons as reasons_mod  # noqa: E402


@require_POST
def followup_reasons(request, pk):
    f = get_object_or_404(FollowUp, pk=pk)
    n = reasons_mod.save_for_followup(f, request.POST)
    msg = f"Saved {n} reason{'s' if n != 1 else ''}" + (" and marked as responded." if n else ".")
    return redirect(f"/followups/?period={f.period_id}&msg={quote(msg)}#fu{f.pk}")


def reasons_page(request):
    res = reasons_mod.analyse()
    chart = {"months": list(res["months"].keys()),
             "series": [{"name": res["kinds"][k], "color": res["colours"][k],
                         "data": [res["months"][m][k] for m in res["months"]]} for k in res["kinds"]],
             "reasons": [[r["name"], r["count"], res["colours"][r["kind"]]] for r in res["reasons"]]}
    return render(request, "core/reasons.html", {"res": res, "chart_json": json.dumps(chart)})


def brief_page(request):
    period = Period.objects.filter(pk=request.GET.get("period")).first() if request.GET.get("period") else None
    b = brief_mod.build(period)
    if b and request.GET.get("eml"):
        em = brief_mod.email(b)
        return _eml_response(make_eml("", "", em["subject"], em["html"], em["text"]), f"Monday brief - {b['cur'].label}.eml")
    return render(request, "core/brief.html", {"b": b, "periods": Period.objects.filter(report_type="callover").order_by("-start")[:12]})
