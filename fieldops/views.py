import datetime as dt
import io
import json
import secrets
import string
from urllib.parse import quote

from django.conf import settings
from django.contrib.auth import authenticate, get_user_model, login, logout, update_session_auth_hash
from django.contrib.auth.password_validation import validate_password
from django.core.exceptions import ValidationError
from django.db.models import Q, Sum
from django.http import Http404, HttpResponse, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from django.utils.http import url_has_allowed_host_and_scheme
from django.views.decorators.http import require_POST
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from . import services as S
from .models import (ROLES, AuditLog, Branch, Collection, CollectionException, Customer, DayCheck, Deposit, Profile,
                     SmsMessage)
from .security import QA_ROLES, audit, branch_of, home_for, role_of, roles_required

User = get_user_model()
STAFF = ("admin", "qa", "supervisor", "teller")
MANAGERS = ("admin", "qa", "supervisor")
LOCK_AFTER, LOCK_MINUTES = 5, 15


def _branch_ids(request):
    """Branches this user may see, narrowed by ?branch= for admin/QA. None = all."""
    r = role_of(request.user)
    if r in QA_ROLES:
        b = request.GET.get("branch")
        return [int(b)] if b and b.isdigit() else None
    br = branch_of(request.user)
    return [br.id] if br else []


def _scope(qs, ids, field="branch_id"):
    return qs if ids is None else qs.filter(**{f"{field}__in": ids})


def _ctx(request, **kw):
    kw.update({"role": role_of(request.user), "branches": Branch.objects.filter(active=True),
               "sel_branch": request.GET.get("branch", ""), "fo": S.cfg(), "cur": S.cfg().get("currency", "₦")})
    return kw


def _temp_password():
    alphabet = string.ascii_letters + string.digits
    return "".join(secrets.choice(alphabet) for _ in range(12)) + "!7"


def _is_loopback(request):
    return request.META.get("REMOTE_ADDR", "") in ("127.0.0.1", "::1")


# =================================================================== accounts
def login_view(request):
    first_run = not User.objects.exists()
    error = ""
    nxt = request.GET.get("next") or request.POST.get("next") or ""
    if request.method == "POST":
        username = request.POST.get("username", "").strip()
        password = request.POST.get("password", "")
        u = User.objects.filter(username__iexact=username).select_related("profile").first()
        prof = getattr(u, "profile", None) if u else None
        if prof and prof.locked_until and prof.locked_until > timezone.now():
            mins = int((prof.locked_until - timezone.now()).total_seconds() // 60) + 1
            error = f"Too many wrong attempts. Try again in {mins} minute{'s' if mins != 1 else ''}, or ask an administrator."
        else:
            user = authenticate(request, username=u.username if u else username, password=password)
            if user and user.is_active:
                if prof:
                    prof.failed_logins, prof.locked_until = 0, None
                    prof.save(update_fields=["failed_logins", "locked_until"])
                login(request, user)
                audit(request, "login", user.username)
                if nxt and url_has_allowed_host_and_scheme(nxt, allowed_hosts={request.get_host()}):
                    return redirect(nxt)
                return redirect(home_for(user))
            error = "Wrong username or password."
            if prof:
                prof.failed_logins += 1
                if prof.failed_logins >= LOCK_AFTER:
                    prof.locked_until = timezone.now() + dt.timedelta(minutes=LOCK_MINUTES)
                    prof.failed_logins = 0
                    error = f"Too many wrong attempts. The account is locked for {LOCK_MINUTES} minutes."
                prof.save(update_fields=["failed_logins", "locked_until"])
            audit(request, "login failed", username[:150])
    return render(request, "fieldops/login.html", {"error": error, "next": nxt,
                                                   "first_run": first_run and _is_loopback(request)})


def logout_view(request):
    if request.user.is_authenticated:
        audit(request, "logout", request.user.username)
    logout(request)
    return redirect(settings.LOGIN_URL)


def setup_view(request):
    """Create the first administrator. Only when no accounts exist, and only from this computer."""
    if User.objects.exists() or not _is_loopback(request):
        raise Http404()
    error = ""
    if request.method == "POST":
        username = request.POST.get("username", "").strip()
        full = request.POST.get("full_name", "").strip()
        p1, p2 = request.POST.get("password1", ""), request.POST.get("password2", "")
        if not username:
            error = "Choose a username."
        elif p1 != p2:
            error = "The two passwords don't match."
        else:
            try:
                validate_password(p1)
            except ValidationError as exc:
                error = " ".join(exc.messages)
        if not error:
            first, _, last = full.partition(" ")
            u = User.objects.create_user(username=username, password=p1, first_name=first, last_name=last)
            Profile.objects.create(user=u, role="admin", must_change_password=False)
            audit(request, "created first administrator", username, user=u)
            login(request, u)
            return redirect("/fo/admin/users/?msg=" + quote("Administrator created. Add your branches and staff next."))
    return render(request, "fieldops/setup.html", {"error": error})


def password_view(request):
    error = ""
    forced = getattr(getattr(request.user, "profile", None), "must_change_password", False)
    if request.method == "POST":
        old = request.POST.get("old", "")
        p1, p2 = request.POST.get("password1", ""), request.POST.get("password2", "")
        if not request.user.check_password(old):
            error = "Your current password is wrong."
        elif p1 != p2:
            error = "The two new passwords don't match."
        elif p1 == old:
            error = "Choose a password different from the current one."
        else:
            try:
                validate_password(p1, request.user)
            except ValidationError as exc:
                error = " ".join(exc.messages)
        if not error:
            request.user.set_password(p1)
            request.user.save()
            update_session_auth_hash(request, request.user)
            prof = getattr(request.user, "profile", None)
            if prof:
                prof.must_change_password = False
                prof.save(update_fields=["must_change_password"])
            audit(request, "changed own password", request.user.username)
            return redirect(home_for(request.user))
    tpl = "fieldops/password_mobile.html" if role_of(request.user) == "officer" else "fieldops/password.html"
    return render(request, tpl, {"error": error, "forced": forced})


def home_view(request):
    return redirect(home_for(request.user))


# ================================================================ admin: users
@roles_required("admin")
def users_page(request):
    msg, err, temp = request.GET.get("msg", ""), "", None
    if request.method == "POST":
        action = request.POST.get("action")
        try:
            if action == "branch":
                code = request.POST.get("code", "").strip().upper()
                name = request.POST.get("name", "").strip()
                if not code or not name:
                    raise S.FieldError("Branch code and name are required.")
                b, created = Branch.objects.update_or_create(code=code, defaults={"name": name, "region": request.POST.get("region", "").strip()})
                audit(request, "created branch" if created else "updated branch", f"{code} {name}")
                msg = f"Branch {name} saved."
            elif action == "user":
                username = request.POST.get("username", "").strip()
                role = request.POST.get("role")
                if not username or role not in dict(ROLES):
                    raise S.FieldError("Username and role are required.")
                if User.objects.filter(username__iexact=username).exists():
                    raise S.FieldError("That username is taken.")
                br = Branch.objects.filter(pk=request.POST.get("branch") or 0).first()
                if role in ("supervisor", "teller", "officer") and not br:
                    raise S.FieldError("Supervisors, tellers and officers need a branch.")
                code = request.POST.get("staff_code", "").strip()
                if role == "officer" and not code:
                    raise S.FieldError("Officers need a staff code (used to match deposits).")
                if code and Profile.objects.filter(staff_code__iexact=code).exists():
                    raise S.FieldError("That staff code is already used.")
                temp = _temp_password()
                first, _, last = request.POST.get("full_name", "").strip().partition(" ")
                u = User.objects.create_user(username=username, password=temp, first_name=first, last_name=last)
                Profile.objects.create(user=u, role=role, branch=br, staff_code=code, phone=request.POST.get("phone", "").strip())
                audit(request, "created user", username, f"role={role} branch={br.code if br else '-'} code={code}")
                msg = f"Account created for {username}. Give them the temporary password below; they must change it at first sign-in."
                temp = {"user": username, "pw": temp}
            elif action in ("reset", "toggle", "role"):
                u = get_object_or_404(User, pk=request.POST.get("pk"))
                if u == request.user and action != "reset":
                    raise S.FieldError("You can't change your own access here.")
                if action == "reset":
                    pw = _temp_password()
                    u.set_password(pw)
                    u.save()
                    p, _ = Profile.objects.get_or_create(user=u)
                    p.must_change_password, p.failed_logins, p.locked_until = True, 0, None
                    p.save()
                    audit(request, "reset password", u.username)
                    temp = {"user": u.username, "pw": pw}
                    msg = f"Password reset for {u.username}."
                elif action == "toggle":
                    u.is_active = not u.is_active
                    u.save(update_fields=["is_active"])
                    audit(request, "reactivated user" if u.is_active else "deactivated user", u.username)
                    msg = f"{u.username} {'reactivated' if u.is_active else 'deactivated'}."
                else:
                    p, _ = Profile.objects.get_or_create(user=u)
                    role = request.POST.get("role")
                    br = Branch.objects.filter(pk=request.POST.get("branch") or 0).first()
                    if role not in dict(ROLES):
                        raise S.FieldError("Choose a role.")
                    old = f"{p.role}/{p.branch.code if p.branch else '-'}"
                    p.role, p.branch = role, br
                    p.save(update_fields=["role", "branch"])
                    audit(request, "changed role", u.username, f"{old} -> {role}/{br.code if br else '-'}")
                    msg = f"Updated {u.username}."
        except S.FieldError as exc:
            err = str(exc)
    users = User.objects.select_related("profile__branch").order_by("profile__role", "username")
    return render(request, "fieldops/users.html", _ctx(request, users=users, roles=ROLES, msg=msg, err=err, temp=temp,
                                                       all_branches=Branch.objects.all(), now=timezone.now()))


# ============================================================ officer (phone)
@roles_required("officer")
def m_home(request):
    today = timezone.localdate()
    cols = Collection.objects.filter(officer=request.user, collection_date=today).select_related("customer")
    total = cols.filter(voided=False).aggregate(s=Sum("amount"))["s"] or S.ZERO
    paid = Deposit.objects.filter(officer=request.user, for_date=today).aggregate(s=Sum("amount"))["s"] or S.ZERO
    br = branch_of(request.user)
    customers = Customer.objects.filter(branch=br, active=True).order_by("name")
    data = [{"id": c.id, "n": c.name, "a": c.account_no, "mine": c.officer_id == request.user.id,
             "loan": bool(c.has_loan), "inst": str(c.loan_installment or ""),
             "due": c.loan_next_due.isoformat() if c.loan_next_due else ""} for c in customers]
    return render(request, "fieldops/m_home.html", {
        "cols": cols, "total": total, "paid": paid, "gap": max(S.ZERO, total - paid), "today": today,
        "customers_json": json.dumps(data), "deadline": S.deadline_for(today), "cur": S.cfg().get("currency", "₦"),
        "branch": br, "max_amount": S.cfg().get("max_single_collection", 2000000)})


@require_POST
@roles_required("officer")
def api_collect(request):
    try:
        body = json.loads(request.body or "{}")
    except ValueError:
        return JsonResponse({"ok": False, "error": "Bad request."}, status=400)
    try:
        col, created, warning = S.record_collection(
            request.user, body.get("customer"), body.get("kind"), body.get("amount"), body.get("uuid"),
            collected_at=body.get("at"), lat=body.get("lat"), lng=body.get("lng"), note=body.get("note", ""),
            offline=bool(body.get("offline")), confirm_duplicate=bool(body.get("confirm")))
    except S.FieldError as exc:
        return JsonResponse({"ok": False, "error": str(exc)}, status=400)
    if warning:
        return JsonResponse({"ok": False, "duplicate": True, "error": warning}, status=409)
    if created:
        audit(request, "recorded collection", col.receipt_no,
              f"{col.customer.account_no} {col.kind} {col.amount}" + (" (synced offline)" if col.synced_offline else ""))
    sms = col.sms.first()
    return JsonResponse({"ok": True, "created": created, "receipt": col.receipt_no, "amount": S.money(col.amount),
                         "customer": col.customer.name, "account": col.customer.account_no, "kind": col.get_kind_display(),
                         "time": f"{S.local(col.collected_at):%d %b %Y %H:%M}",
                         "sms": sms.body if sms else "", "sms_status": sms.status if sms else "none",
                         "sms_to": S.mask_phone(sms.to) if sms else ""})


@roles_required("officer")
def m_receipts(request):
    cols = Collection.objects.filter(officer=request.user).select_related("customer").order_by("-collected_at")[:100]
    return render(request, "fieldops/m_receipts.html", {"cols": cols, "cur": S.cfg().get("currency", "₦")})


def service_worker(request):
    js = """const C='qacc-fo-v1';
self.addEventListener('install',e=>{self.skipWaiting();});
self.addEventListener('activate',e=>{e.waitUntil(self.clients.claim());});
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);
 if(e.request.method!=='GET')return;
 if(u.pathname==='/fo/m/'||u.pathname.startsWith('/static/')){
  e.respondWith(fetch(e.request).then(r=>{const c=r.clone();caches.open(C).then(x=>x.put(e.request,c));return r;})
   .catch(()=>caches.match(e.request)));}});"""
    resp = HttpResponse(js, content_type="application/javascript")
    resp["Service-Worker-Allowed"] = "/fo/m/"
    return resp


# =========================================================== supervisor / QA
@roles_required(*STAFF)
def overview(request):
    ids = _branch_ids(request)
    day = S.to_date(request.GET.get("date"), allow_serial=False) if request.GET.get("date") else timezone.localdate()
    ov = S.overview(ids, day)
    rows = S.per_officer_today(ids, day)
    series = S.daily_series(ids)
    recent_ex = _scope(CollectionException.objects.filter(status="open"), ids).select_related("officer", "branch")[:8]
    return render(request, "fieldops/overview.html", _ctx(request, ov=ov, rows=rows, series_json=json.dumps(series),
                                                          recent_ex=recent_ex, day=day, msg=request.GET.get("msg", "")))


@roles_required(*MANAGERS)
@require_POST
def run_check(request):
    try:
        day = dt.date.fromisoformat(request.POST.get("date", ""))
    except ValueError:
        day = timezone.localdate()
    ids = _branch_ids(request)
    if role_of(request.user) in QA_ROLES and ids is None:
        res = S.run_day_check(day)
    else:
        res = []
        for b in Branch.objects.filter(pk__in=ids or []):
            res += S.run_day_check(day, b)
    audit(request, "ran end-of-day check", f"{day}", f"{len(res)} officers")
    short = sum(1 for r in res if r.status == "short")
    msg = f"End-of-day check for {day:%d %b %Y}: {len(res)} officer(s) checked, {short} short."
    return redirect(f"/fo/checks/?date={day.isoformat()}&msg={quote(msg)}")


@roles_required(*STAFF)
def checks_page(request):
    try:
        day = dt.date.fromisoformat(request.GET.get("date", ""))
    except ValueError:
        day = timezone.localdate() - dt.timedelta(days=1)
    ids = _branch_ids(request)
    checks = _scope(DayCheck.objects.filter(date=day), ids).select_related("officer__profile", "branch")
    days = _scope(DayCheck.objects.all(), ids).values_list("date", flat=True).distinct().order_by("-date")[:30]
    return render(request, "fieldops/checks.html", _ctx(request, day=day, checks=checks, days=days,
                                                        deadline=S.deadline_for(day), msg=request.GET.get("msg", "")))


@roles_required("admin", "qa", "supervisor", "teller")
def deposits_page(request):
    ids = _branch_ids(request)
    msg, err, problems = request.GET.get("msg", ""), "", []
    officers = Profile.objects.filter(role="officer", user__is_active=True).select_related("user", "branch")
    if ids is not None:
        officers = officers.filter(branch_id__in=ids)
    if request.method == "POST":
        try:
            if request.FILES.get("file"):
                made, problems = S.import_deposits(request.FILES["file"], request.user)
                audit(request, "imported deposits", request.FILES["file"].name, f"{made} rows")
                msg = f"Imported {made} deposit(s)."
            else:
                p = get_object_or_404(officers, pk=request.POST.get("officer"))
                amt = S.to_amount(request.POST.get("amount"))
                fd = dt.date.fromisoformat(request.POST.get("for_date"))
                paid = dt.datetime.fromisoformat(request.POST.get("paid_at"))
                paid = timezone.make_aware(paid) if timezone.is_naive(paid) else paid
                ref = request.POST.get("reference", "").strip()
                if not ref:
                    raise S.FieldError("Enter the teller slip or transaction reference.")
                if paid > timezone.now() + dt.timedelta(minutes=5):
                    raise S.FieldError("The payment time can't be in the future.")
                try:
                    d = Deposit.objects.create(officer=p.user, branch=p.branch, for_date=fd, amount=amt, paid_at=paid,
                                               reference=ref[:60], recorded_by=request.user)
                except Exception:
                    raise S.FieldError(f"Reference '{ref}' is already recorded for this branch.")
                audit(request, "recorded deposit", ref, f"{p.staff_code} for {fd} amount {amt} paid {paid:%Y-%m-%d %H:%M}")
                msg = f"Deposit of {S.money(d.amount)} recorded for {p.user.get_full_name() or p.user.username}."
        except (S.FieldError, ValueError) as exc:
            err = str(exc) if isinstance(exc, S.FieldError) else "Check the dates and amount."
    deps = _scope(Deposit.objects.all(), ids).select_related("officer__profile", "branch", "recorded_by")[:80]
    now = timezone.localtime()
    return render(request, "fieldops/deposits.html", _ctx(request, deps=deps, officers=officers, msg=msg, err=err,
                                                          problems=problems, today=now.date(), now=now))


@roles_required(*STAFF)
def exceptions_page(request):
    ids = _branch_ids(request)
    msg = request.GET.get("msg", "")
    if request.method == "POST":
        if role_of(request.user) not in MANAGERS:
            return HttpResponse("Only supervisors and QA can resolve exceptions.", status=403)
        ex = get_object_or_404(_scope(CollectionException.objects.all(), ids), pk=request.POST.get("pk"))
        note = request.POST.get("resolution", "").strip()
        if len(note) < 10:
            msg = "Write what was done to resolve it (at least 10 characters)."
        else:
            ex.status, ex.resolution, ex.resolved_by, ex.resolved_at = "resolved", note[:2000], request.user, timezone.now()
            ex.save(update_fields=["status", "resolution", "resolved_by", "resolved_at"])
            audit(request, "resolved exception", f"{ex.get_kind_display()} #{ex.pk}", note)
            msg = "Exception resolved."
        return redirect(f"/fo/exceptions/?{request.GET.urlencode()}&msg={quote(msg)}")
    qs = _scope(CollectionException.objects.all(), ids).select_related("officer__profile", "branch", "collection", "resolved_by")
    status = request.GET.get("status", "open")
    if status in ("open", "resolved"):
        qs = qs.filter(status=status)
    kind = request.GET.get("kind", "")
    if kind:
        qs = qs.filter(kind=kind)
    if request.GET.get("officer"):
        qs = qs.filter(officer_id=request.GET["officer"])
    if request.GET.get("export"):
        return _export_exceptions(qs)
    return render(request, "fieldops/exceptions.html", _ctx(request, exs=qs[:300], status=status, kind=kind,
                                                            kinds=CollectionException.KINDS, msg=msg, now=timezone.now(),
                                                            total=qs.count(), total_amount=qs.aggregate(s=Sum("amount"))["s"] or 0))


def _export_exceptions(qs):
    wb = Workbook()
    ws = wb.active
    ws.title = "Collection exceptions"
    ws.append(["Date", "Type", "Severity", "Branch", "Officer", "Staff code", "Amount", "Details", "Deadline", "Status",
               "Resolution", "Resolved by", "Resolved at"])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="C0272D")
    for e in qs:
        ws.append([e.date, e.get_kind_display(), e.severity, e.branch.name, e.officer.get_full_name() or e.officer.username,
                   getattr(e.officer.profile, "staff_code", ""), float(e.amount), e.details,
                   S.local(e.deadline).strftime("%d/%m/%Y %H:%M"), e.get_status_display(), e.resolution,
                   e.resolved_by.username if e.resolved_by else "", S.local(e.resolved_at).strftime("%d/%m/%Y %H:%M") if e.resolved_at else ""])
    buf = io.BytesIO()
    wb.save(buf)
    resp = HttpResponse(buf.getvalue(), content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    resp["Content-Disposition"] = 'attachment; filename="Field collection exceptions.xlsx"'
    return resp


@roles_required(*STAFF)
def collections_page(request):
    ids = _branch_ids(request)
    qs = _scope(Collection.objects.all(), ids).select_related("customer", "officer__profile", "branch")
    q = request.GET.get("q", "").strip()
    if q:
        qs = qs.filter(Q(receipt_no__icontains=q) | Q(customer__name__icontains=q) | Q(customer__account_no__icontains=q)
                       | Q(officer__username__icontains=q) | Q(officer__first_name__icontains=q))
    if request.GET.get("date"):
        try:
            qs = qs.filter(collection_date=dt.date.fromisoformat(request.GET["date"]))
        except ValueError:
            pass
    return render(request, "fieldops/collections.html", _ctx(request, cols=qs[:200], q=q, date=request.GET.get("date", "")))


@roles_required(*STAFF)
def collection_detail(request, pk):
    ids = _branch_ids(request)
    col = get_object_or_404(_scope(Collection.objects.all(), ids).select_related("customer", "officer__profile", "branch"), pk=pk)
    msg, err = "", ""
    if request.method == "POST":
        if role_of(request.user) not in MANAGERS:
            return HttpResponse("Only supervisors and QA can do this.", status=403)
        try:
            if request.POST.get("action") == "void":
                S.void_collection(col, request.user, request.POST.get("reason", ""))
                audit(request, "voided collection", col.receipt_no, request.POST.get("reason", ""))
                msg = "Receipt voided and an exception raised for review."
            elif request.POST.get("action") == "dispute":
                ex = S.record_dispute(col, request.user, request.POST.get("claimed"), request.POST.get("details", ""))
                audit(request, "recorded customer dispute", col.receipt_no, ex.details)
                msg = "Dispute recorded as a high-severity exception."
        except S.FieldError as exc:
            err = str(exc)
    return render(request, "fieldops/collection_detail.html", _ctx(request, col=col, sms=col.sms.all(), exs=col.exceptions.all(),
                                                                   msg=msg, err=err))


@roles_required(*STAFF)
def loans_page(request):
    ids = _branch_ids(request)
    custs = _scope(Customer.objects.all(), ids)
    msg = request.GET.get("msg", "")
    if request.method == "POST" and role_of(request.user) in MANAGERS:
        res = S.late_loans(custs)
        targets = [r["c"] for r in res["rows"] if (request.POST.get("which") == "today" and r["due_today"])
                   or (request.POST.get("which") == "overdue" and r["overdue"])
                   or str(r["c"].pk) == request.POST.get("customer")]
        for c in targets:
            S.send_loan_reminder(c, request.user)
        audit(request, "sent loan reminders", request.POST.get("which") or request.POST.get("customer"), f"{len(targets)} SMS")
        return redirect("/fo/loans/?msg=" + quote(f"{len(targets)} reminder SMS sent ({S.cfg().get('sms_provider', 'simulated')})."))
    res = S.late_loans(custs)
    return render(request, "fieldops/loans.html", _ctx(request, res=res, msg=msg))


@roles_required(*STAFF)
def customers_page(request):
    ids = _branch_ids(request)
    msg, err, problems = request.GET.get("msg", ""), "", []
    if request.method == "POST" and role_of(request.user) in MANAGERS:
        try:
            if request.FILES.get("file"):
                made, upd, problems = S.import_customers(request.FILES["file"], request.user)
                audit(request, "imported customers", request.FILES["file"].name, f"{made} new, {upd} updated")
                msg = f"Imported: {made} new, {upd} updated."
            else:
                br = get_object_or_404(Branch, pk=request.POST.get("branch"))
                if ids is not None and br.id not in ids:
                    raise S.FieldError("You can only add customers to your own branch.")
                acct, name = request.POST.get("account_no", "").strip(), request.POST.get("name", "").strip()
                if not acct or not name:
                    raise S.FieldError("Account number and name are required.")
                off = Profile.objects.filter(pk=request.POST.get("officer") or 0, role="officer").first()
                product = request.POST.get("product", "savings")
                inst = request.POST.get("installment") or None
                Customer.objects.update_or_create(account_no=acct, defaults={
                    "name": name, "phone": request.POST.get("phone", "").strip(), "branch": br,
                    "officer": off.user if off else None, "product": product,
                    "loan_installment": S.to_amount(inst) if inst else None,
                    "loan_frequency": request.POST.get("frequency", "") if inst else "",
                    "loan_next_due": dt.date.fromisoformat(request.POST["next_due"]) if request.POST.get("next_due") else None,
                    "loan_balance": S.to_amount(request.POST["balance"]) if request.POST.get("balance") else None})
                audit(request, "saved customer", acct, name)
                msg = f"Customer {name} saved."
        except (S.FieldError, ValueError) as exc:
            err = str(exc) if isinstance(exc, S.FieldError) else "Check the dates and amounts."
    qs = _scope(Customer.objects.all(), ids).select_related("branch", "officer")
    q = request.GET.get("q", "").strip()
    if q:
        qs = qs.filter(Q(name__icontains=q) | Q(account_no__icontains=q))
    officers = Profile.objects.filter(role="officer").select_related("user", "branch")
    if ids is not None:
        officers = officers.filter(branch_id__in=ids)
    return render(request, "fieldops/customers.html", _ctx(request, custs=qs[:300], total=qs.count(), q=q, msg=msg, err=err,
                                                           problems=problems, officers=officers,
                                                           my_branches=Branch.objects.filter(pk__in=ids) if ids is not None else Branch.objects.all()))


@roles_required(*STAFF)
def template_download(request, which):
    wb = Workbook()
    ws = wb.active
    if which == "customers":
        ws.title = "Customers"
        ws.append(["Account No", "Customer Name", "Phone", "Branch Code", "Officer Code", "Product", "Installment",
                   "Frequency", "Next Due", "Loan Balance"])
        ws.append(["1000234567", "Example Customer", "08031234567", "LKJ", "OFF001", "Loan", 5000, "Weekly",
                   timezone.localdate(), 60000])
        name = "Customers TEMPLATE.xlsx"
    elif which == "deposits":
        ws.title = "Deposits"
        ws.append(["Officer Code", "For Date", "Amount", "Paid At", "Reference", "Branch Code"])
        ws.append(["OFF001", timezone.localdate(), 125000, timezone.localtime().replace(tzinfo=None), "TLR-000123", "LKJ"])
        name = "Deposits TEMPLATE.xlsx"
    else:
        raise Http404()
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="C0272D")
    for col in "ABCDEFGHIJ":
        ws.column_dimensions[col].width = 18
    buf = io.BytesIO()
    wb.save(buf)
    resp = HttpResponse(buf.getvalue(), content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    resp["Content-Disposition"] = f'attachment; filename="{name}"'
    return resp


@roles_required(*MANAGERS)
def officers_page(request):
    ids = _branch_ids(request)
    users = User.objects.filter(profile__role="officer").select_related("profile__branch")
    if ids is not None:
        users = users.filter(profile__branch_id__in=ids)
    days = int(request.GET.get("days", 90)) if request.GET.get("days", "90").isdigit() else 90
    return render(request, "fieldops/officers.html", _ctx(request, rows=S.officer_stats(users, days), days=days))


@roles_required(*MANAGERS)
def sms_page(request):
    ids = _branch_ids(request)
    qs = SmsMessage.objects.select_related("collection", "customer__branch")
    if ids is not None:
        qs = qs.filter(Q(customer__branch_id__in=ids) | Q(collection__branch_id__in=ids))
    rows = [{"m": m, "to": S.mask_phone(m.to)} for m in qs[:200]]
    return render(request, "fieldops/sms.html", _ctx(request, rows=rows))


@roles_required("admin", "qa")
def audit_page(request):
    qs = AuditLog.objects.all()
    q = request.GET.get("q", "").strip()
    if q:
        qs = qs.filter(Q(username__icontains=q) | Q(action__icontains=q) | Q(target__icontains=q))
    return render(request, "fieldops/audit.html", _ctx(request, rows=qs[:400], q=q))
