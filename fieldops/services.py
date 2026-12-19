"""Field collections logic: receipts, SMS, end-of-day check, exceptions, late loans, imports."""
import calendar
import datetime as dt
import json
import re
import threading
import time
import traceback
import urllib.request
from collections import OrderedDict
from decimal import Decimal, InvalidOperation

from django.conf import settings
from django.contrib.auth import get_user_model
from django.db import IntegrityError, close_old_connections, transaction
from django.db.models import Count, Q, Sum
from django.utils import timezone

from callover.config import load_config
from callover.reader import clean, key, to_date, to_number

from .models import (Branch, Collection, CollectionException, Customer, DayCheck, Deposit, Profile, SmsMessage)

User = get_user_model()
ZERO = Decimal("0.00")


class FieldError(Exception):
    """A problem explained in plain words."""


def cfg():
    return load_config().get("fieldops", {})


def money(v):
    v = Decimal(v or 0).quantize(Decimal("0.01"))
    return f"{v:,.2f}" if v != v.to_integral() else f"{v:,.0f}"


def to_amount(value):
    try:
        v = Decimal(str(value).replace(",", "").replace("₦", "").strip()).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        raise FieldError("Enter the amount as a number, e.g. 5000.")
    if v <= 0:
        raise FieldError("The amount must be more than zero.")
    return v


def mask_phone(phone):
    d = re.sub(r"\D", "", phone or "")
    if len(d) < 7:
        return "•••" if d else ""
    return d[:4] + "•" * (len(d) - 7) + d[-3:]


def local(dtv):
    return timezone.localtime(dtv)


# ======================================================================= SMS
def _send_termii(to, body, c):
    payload = json.dumps({"to": re.sub(r"\D", "", to), "from": c.get("termii_sender_id", ""), "sms": body,
                          "type": "plain", "channel": "generic", "api_key": c.get("termii_api_key", "")}).encode()
    req = urllib.request.Request("https://api.ng.termii.com/api/sms/send", data=payload, method="POST",
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=20) as r:
        return json.load(r)


def send_sms(to, body, kind="receipt", collection=None, customer=None):
    c = cfg()
    provider = c.get("sms_provider", "simulated")
    msg = SmsMessage(to=to or "", body=body, kind=kind, provider=provider, collection=collection, customer=customer)
    if not to:
        msg.status = "no_phone"
    elif provider == "termii" and c.get("termii_api_key"):
        try:
            _send_termii(to, body, c)
            msg.status = "sent"
        except Exception as exc:  # never block a collection because SMS failed
            msg.status, msg.error = "failed", str(exc)[:300]
    else:
        msg.status, msg.provider = "simulated", "simulated"
    msg.save()
    return msg


def receipt_text(col):
    c = cfg()
    t = local(col.collected_at)
    officer = col.officer.get_full_name() or col.officer.username
    return c.get("receipt_sms", "").format(
        institution=c.get("institution_name", ""), currency=c.get("currency", "₦"), amount=money(col.amount),
        customer=col.customer.name, account=col.customer.account_no, kind=col.get_kind_display().lower(),
        date=f"{t:%d/%m/%Y}", time=f"{t:%H:%M}", receipt=col.receipt_no, officer=officer, hotline=c.get("hotline", ""))


# ================================================================ collections
def _deadline_hours():
    return int(cfg().get("exception_deadline_hours", 48))


def raise_exception(kind, officer, branch, date, amount=ZERO, details="", collection=None, unique=True):
    """Create an exception once (per officer/day/kind/collection); update the amount if it changed."""
    deadline = timezone.now() + dt.timedelta(hours=_deadline_hours())
    if unique:
        ex = CollectionException.objects.filter(kind=kind, officer=officer, date=date, collection=collection,
                                                status="open").first()
        if ex:
            if ex.amount != amount or ex.details != details:
                ex.amount, ex.details = amount, details
                ex.save(update_fields=["amount", "details"])
            return ex
    return CollectionException.objects.create(kind=kind, officer=officer, branch=branch, date=date, amount=amount,
                                              details=details, collection=collection, deadline=deadline)


def record_collection(officer, customer_id, kind, amount, client_uuid, collected_at=None, lat=None, lng=None,
                      note="", offline=False, confirm_duplicate=False, _historical=False):
    """Returns (collection, created, warning). Safe to call twice with the same client_uuid."""
    c = cfg()
    prof = getattr(officer, "profile", None)
    if not prof or prof.role != "officer" or not prof.branch:
        raise FieldError("Only field officers with a branch can record collections.")
    if not client_uuid or len(client_uuid) > 64:
        raise FieldError("Missing receipt ID from the phone. Refresh the page and try again.")
    existing = Collection.objects.filter(client_uuid=client_uuid).first()
    if existing:
        if existing.officer_id != officer.id:
            raise FieldError("This receipt belongs to another officer.")
        return existing, False, None
    customer = Customer.objects.filter(pk=customer_id, active=True).select_related("branch").first()
    if not customer:
        raise FieldError("Customer not found.")
    if customer.branch_id != prof.branch_id:
        raise FieldError("This customer belongs to another branch.")
    if kind not in dict(Collection.KINDS):
        raise FieldError("Choose savings deposit or loan repayment.")
    if kind == "loan" and not customer.has_loan:
        raise FieldError("This customer has no active loan.")
    amount = to_amount(amount)
    limit = Decimal(str(c.get("max_single_collection", 2000000)))
    if amount > limit:
        raise FieldError(f"That's above the single-collection limit of {c.get('currency', '₦')}{money(limit)}. Check the amount.")

    now = timezone.now()
    when = now
    if collected_at:
        try:
            when = dt.datetime.fromisoformat(str(collected_at).replace("Z", "+00:00"))
            if timezone.is_naive(when):
                when = timezone.make_aware(when)
        except ValueError:
            when = now
        if when > now + dt.timedelta(minutes=5):
            when = now   # phone clock ahead: trust the server
    backdated = (now - when) > dt.timedelta(hours=12) and not _historical

    window = dt.timedelta(minutes=int(c.get("duplicate_window_minutes", 10)))
    dup = Collection.objects.filter(customer=customer, amount=amount, kind=kind, voided=False,
                                    collected_at__gte=when - window, collected_at__lte=when + window).first()
    if dup and not confirm_duplicate:
        return None, False, (f"{customer.name} already has a {money(amount)} {dict(Collection.KINDS)[kind].lower()} "
                             f"recorded at {local(dup.collected_at):%H:%M} (receipt {dup.receipt_no}). Is this a second payment?")

    with transaction.atomic():
        col = Collection.objects.create(
            client_uuid=client_uuid, officer=officer, branch=prof.branch, customer=customer, kind=kind, amount=amount,
            collected_at=when, collection_date=local(when).date(), latitude=lat or None, longitude=lng or None,
            note=(note or "")[:200], synced_offline=bool(offline))
        col.receipt_no = f"{prof.branch.code}-{local(when):%y%m%d}-{col.pk:06d}"
        col.save(update_fields=["receipt_no"])
        if kind == "loan":
            apply_loan_repayment(customer, amount)
    send_sms(customer.phone, receipt_text(col), "receipt", collection=col, customer=customer)
    if dup:
        raise_exception("duplicate", officer, prof.branch, col.collection_date, amount,
                        f"Same customer and amount as receipt {dup.receipt_no} within {window.seconds // 60} minutes. "
                        "Officer confirmed it as a second payment.", collection=col)
    if backdated:
        raise_exception("backdated", officer, prof.branch, col.collection_date, amount,
                        f"Collected {local(when):%d %b %H:%M} but reached the bank system {local(now):%d %b %H:%M}.",
                        collection=col)
    return col, True, None


def void_collection(col, user, reason):
    if col.voided:
        raise FieldError("This receipt is already voided.")
    if len((reason or "").strip()) < 10:
        raise FieldError("Give a clear reason (at least 10 characters).")
    col.voided, col.void_reason, col.voided_by, col.voided_at = True, reason.strip()[:300], user, timezone.now()
    col.save(update_fields=["voided", "void_reason", "voided_by", "voided_at"])
    if col.kind == "loan":
        apply_loan_repayment(col.customer, -col.amount)
    raise_exception("void", col.officer, col.branch, col.collection_date, col.amount,
                    f"Receipt {col.receipt_no} voided by {user.get_full_name() or user.username}: {col.void_reason}",
                    collection=col)


def record_dispute(col, user, claimed, details):
    claimed = to_amount(claimed)
    diff = claimed - col.amount
    return raise_exception("dispute", col.officer, col.branch, col.collection_date, abs(diff),
                           f"Customer says they paid {money(claimed)}; receipt {col.receipt_no} shows {money(col.amount)}. "
                           f"{details}".strip(), collection=col, unique=False)


# ===================================================================== loans
def _advance(d, freq):
    if freq == "daily":
        return d + dt.timedelta(days=1)
    if freq == "weekly":
        return d + dt.timedelta(days=7)
    month = d.month % 12 + 1
    year = d.year + (1 if d.month == 12 else 0)
    return d.replace(year=year, month=month, day=min(d.day, calendar.monthrange(year, month)[1]))


def apply_loan_repayment(customer, amount):
    if not customer.has_loan:
        return
    customer.loan_balance = max(ZERO, (customer.loan_balance or ZERO) - amount)
    paid = (customer.loan_paid_towards_due or ZERO) + amount
    inst = customer.loan_installment
    if amount > 0:
        while paid >= inst and customer.loan_next_due and customer.loan_balance > 0:
            paid -= inst
            customer.loan_next_due = _advance(customer.loan_next_due, customer.loan_frequency or "monthly")
    customer.loan_paid_towards_due = max(ZERO, paid)
    customer.save(update_fields=["loan_balance", "loan_paid_towards_due", "loan_next_due"])


def late_loans(user_qs_customers, today=None):
    today = today or timezone.localdate()
    grace = int(cfg().get("loan_grace_days", 0))
    rows = []
    for cu in user_qs_customers.filter(active=True, product__in=["loan", "both"], loan_next_due__isnull=False,
                                       loan_balance__gt=0).select_related("branch", "officer"):
        days = (today - cu.loan_next_due).days
        if days < 0:
            continue
        rows.append({"c": cu, "days": days, "due_today": days == 0, "overdue": days > grace,
                     "amount_due": max(ZERO, cu.loan_installment - cu.loan_paid_towards_due)})
    rows.sort(key=lambda r: (-r["days"], r["c"].branch.name, r["c"].name))
    buckets = OrderedDict([("Due today", []), ("1–7 days", []), ("8–30 days", []), ("31–90 days", []), ("Over 90 days", [])])
    for r in rows:
        d = r["days"]
        b = "Due today" if d == 0 else "1–7 days" if d <= 7 else "8–30 days" if d <= 30 else "31–90 days" if d <= 90 else "Over 90 days"
        buckets[b].append(r)
    loans = user_qs_customers.filter(active=True, product__in=["loan", "both"], loan_balance__gt=0)
    total = loans.aggregate(s=Sum("loan_balance"))["s"] or ZERO
    par30 = sum((r["c"].loan_balance for r in rows if r["days"] > 30), ZERO)
    par1 = sum((r["c"].loan_balance for r in rows if r["days"] >= 1), ZERO)
    by_officer = OrderedDict()
    for r in rows:
        if r["days"] < 1:
            continue
        o = r["c"].officer
        k = o.id if o else 0
        e = by_officer.setdefault(k, {"officer": o, "branch": r["c"].branch, "count": 0, "balance": ZERO})
        e["count"] += 1
        e["balance"] += r["c"].loan_balance
    return {"rows": rows, "buckets": buckets, "portfolio": total, "par1": par1, "par30": par30,
            "par1_pct": round(float(par1 / total * 100), 1) if total else 0,
            "par30_pct": round(float(par30 / total * 100), 1) if total else 0,
            "by_officer": sorted(by_officer.values(), key=lambda e: -e["balance"])}


def send_loan_reminder(customer, user=None):
    c = cfg()
    o = customer.officer
    body = c.get("loan_reminder_sms", "").format(
        institution=c.get("institution_name", ""), customer=customer.name, currency=c.get("currency", "₦"),
        amount=money(max(ZERO, customer.loan_installment - customer.loan_paid_towards_due)),
        due=f"{customer.loan_next_due:%d/%m/%Y}", officer=(o.get_full_name() or o.username) if o else "your officer",
        hotline=c.get("hotline", ""))
    return send_sms(customer.phone, body, "loan_reminder", customer=customer)


# ========================================================== end-of-day check
def deadline_for(day):
    c = cfg().get("deposit_deadline", {})
    hh, mm = (int(x) for x in str(c.get("same_day_by", "17:00")).split(":"))
    base = timezone.make_aware(dt.datetime.combine(day, dt.time(hh, mm)))
    return base + dt.timedelta(minutes=int(c.get("grace_minutes", 0)))


def run_day_check(day, branch=None, user=None):
    """Compare what each officer collected on `day` with what was paid in for it. Safe to run again."""
    tol = Decimal(str(cfg().get("shortage_tolerance", 0)))
    deadline = deadline_for(day)
    now = timezone.now()
    cols = Collection.objects.filter(collection_date=day, voided=False)
    deps = Deposit.objects.filter(for_date=day)
    if branch:
        cols, deps = cols.filter(branch=branch), deps.filter(branch=branch)
    officer_ids = set(cols.values_list("officer_id", flat=True)) | set(deps.values_list("officer_id", flat=True))
    results = []
    for oid in officer_ids:
        officer = User.objects.select_related("profile__branch").get(pk=oid)
        ob = officer.profile.branch if hasattr(officer, "profile") else None
        oc = cols.filter(officer_id=oid)
        od = deps.filter(officer_id=oid)
        collected = oc.aggregate(s=Sum("amount"))["s"] or ZERO
        deposited = od.aggregate(s=Sum("amount"))["s"] or ZERO
        on_time = od.filter(paid_at__lte=deadline).aggregate(s=Sum("amount"))["s"] or ZERO
        br = ob or (oc.first() or od.first()).branch
        if collected == 0 and deposited == 0:
            status = "nothing"
        elif deposited + tol < collected:
            status = "awaiting" if now <= deadline else "short"
        elif deposited > collected + tol:
            status = "over"
        elif on_time + tol < collected:
            status = "late"
        else:
            status = "balanced"
        chk, _ = DayCheck.objects.update_or_create(officer_id=oid, date=day, defaults={
            "branch": br, "collected": collected, "deposited": deposited, "deposited_on_time": on_time,
            "receipts": oc.count(), "status": status})
        open_short = CollectionException.objects.filter(kind="shortage", officer_id=oid, date=day, status="open").first()
        if status == "short":
            raise_exception("shortage", officer, br, day, collected - deposited,
                            f"Collected {money(collected)} on {day:%d %b %Y} ({oc.count()} receipts); "
                            f"paid in {money(deposited)}. Shortage {money(collected - deposited)}.")
        elif open_short:
            open_short.status, open_short.resolved_at = "resolved", now
            open_short.resolution = f"Cleared automatically: total paid in is now {money(deposited)}."
            open_short.save(update_fields=["status", "resolved_at", "resolution"])
        if deposited + tol >= collected > on_time + tol and now > deadline:
            late = collected - on_time
            last = od.order_by("-paid_at").first()
            raise_exception("late_deposit", officer, br, day, late,
                            f"{money(late)} of {day:%d %b} collections was paid in after the "
                            f"{local(deadline):%H:%M} deadline (last deposit {local(last.paid_at):%d %b %H:%M}).")
        if status == "over":
            raise_exception("excess", officer, br, day, deposited - collected,
                            f"Paid in {money(deposited)} but receipts total {money(collected)}. "
                            "Check for unreceipted collections or a deposit posted to the wrong day.")
        results.append(chk)
    return results


def run_pending_checks(days_back=7):
    today = timezone.localdate()
    hh, mm = (int(x) for x in str(cfg().get("end_of_day_check_time", "18:00")).split(":"))
    for i in range(days_back, -1, -1):
        d = today - dt.timedelta(days=i)
        if d == today and timezone.localtime().time() < dt.time(hh, mm):
            continue
        run_day_check(d)


def start_scheduler(interval=600):
    def loop():
        while True:
            try:
                close_old_connections()
                run_pending_checks()
            except Exception:
                try:
                    with open(settings.DATA_DIR / "error_log.txt", "a", encoding="utf-8") as fh:
                        fh.write(f"\n==== day-check {dt.datetime.now():%Y-%m-%d %H:%M} ====\n{traceback.format_exc()}\n")
                except OSError:
                    pass
            time.sleep(interval)
    t = threading.Thread(target=loop, name="fieldops-day-check", daemon=True)
    t.start()
    return t


# ============================================================ officer stats
def officer_stats(user_scope_officers, days=90):
    since = timezone.localdate() - dt.timedelta(days=days)
    rows = []
    for o in user_scope_officers:
        ex = CollectionException.objects.filter(officer=o, date__gte=since)
        cols = Collection.objects.filter(officer=o, collection_date__gte=since)
        shortages = ex.filter(kind="shortage")
        r = {"officer": o, "branch": o.profile.branch, "collected": cols.filter(voided=False).aggregate(s=Sum("amount"))["s"] or ZERO,
             "receipts": cols.count(), "voids": cols.filter(voided=True).count(),
             "shortages": shortages.count(), "short_amount": shortages.aggregate(s=Sum("amount"))["s"] or ZERO,
             "late": ex.filter(kind="late_deposit").count(), "disputes": ex.filter(kind="dispute").count(),
             "open": ex.filter(status="open").count()}
        score = r["shortages"] * 3 + r["disputes"] * 3 + r["late"] + r["voids"]
        r["risk"] = "High" if score >= 6 else "Medium" if score >= 2 else "Low"
        rows.append(r)
    rows.sort(key=lambda r: ({"High": 0, "Medium": 1, "Low": 2}[r["risk"]], -r["short_amount"], -r["late"]))
    return rows


# ================================================================== imports
def _rows(file_obj):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(file_obj, data_only=True)
    except Exception:
        raise FieldError("Couldn't open that file. Use an Excel workbook (.xlsx).")
    ws = wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True) if any(clean(c) for c in r)]
    if not rows:
        raise FieldError("The sheet is empty.")
    head = [key(c) for c in rows[0]]
    return head, rows[1:]


def _col(head, *names):
    for n in names:
        for i, h in enumerate(head):
            if h == n or h.startswith(n):
                return i
    return None


def import_customers(file_obj, user):
    head, rows = _rows(file_obj)
    ix = {f: _col(head, *n) for f, n in {
        "account": ("account no", "account number", "account"), "name": ("customer name", "name"),
        "phone": ("phone", "mobile", "phone number"), "branch": ("branch code", "branch"),
        "officer": ("officer code", "officer"), "product": ("product",),
        "installment": ("installment", "instalment", "repayment amount"), "frequency": ("frequency",),
        "next_due": ("next due", "due date"), "balance": ("loan balance", "balance")}.items()}
    if ix["account"] is None or ix["name"] is None or ix["branch"] is None:
        raise FieldError("The sheet needs at least these columns: Account No, Customer Name, Branch Code.")
    branches = {key(b.code): b for b in Branch.objects.all()} | {key(b.name): b for b in Branch.objects.all()}
    officers = {key(p.staff_code): p.user for p in Profile.objects.filter(role="officer").exclude(staff_code="").select_related("user")}
    made = updated = 0
    problems = []
    for n, r in enumerate(rows, 2):
        g = lambda f: r[ix[f]] if ix[f] is not None and ix[f] < len(r) else None
        acct, name = clean(g("account")), clean(g("name"))
        if not acct or not name:
            continue
        br = branches.get(key(g("branch")))
        if not br:
            problems.append(f"Row {n}: unknown branch '{clean(g('branch'))}'.")
            continue
        off = officers.get(key(g("officer"))) if clean(g("officer")) else None
        if clean(g("officer")) and not off:
            problems.append(f"Row {n}: unknown officer code '{clean(g('officer'))}' (customer imported without an officer).")
        product = key(g("product")) or "savings"
        product = "both" if "both" in product or ("saving" in product and "loan" in product) else "loan" if "loan" in product else "savings"
        inst = to_number(g("installment"))
        bal = to_number(g("balance"))
        freq = key(g("frequency"))
        freq = freq if freq in ("daily", "weekly", "monthly") else ("monthly" if product != "savings" else "")
        defaults = {"name": name, "phone": clean(g("phone")), "branch": br, "officer": off, "product": product,
                    "loan_installment": Decimal(str(inst)) if inst else None, "loan_frequency": freq,
                    "loan_next_due": to_date(g("next_due"), allow_serial=True), "loan_balance": Decimal(str(bal)) if bal else None}
        _, created = Customer.objects.update_or_create(account_no=acct, defaults=defaults)
        made += created
        updated += not created
    return made, updated, problems


def import_deposits(file_obj, user):
    """Deposits exported from core banking / teller records: Officer Code, For Date, Amount, Paid At, Reference."""
    head, rows = _rows(file_obj)
    ix = {f: _col(head, *n) for f, n in {
        "officer": ("officer code", "officer"), "for_date": ("for date", "collection date", "date"),
        "amount": ("amount",), "paid_at": ("paid at", "deposit time", "time paid", "value date"),
        "reference": ("reference", "ref", "slip"), "branch": ("branch code", "branch")}.items()}
    if None in (ix["officer"], ix["amount"], ix["reference"], ix["for_date"]):
        raise FieldError("The sheet needs these columns: Officer Code, For Date, Amount, Reference (and ideally Paid At).")
    officers = {key(p.staff_code): p for p in Profile.objects.filter(role="officer").exclude(staff_code="").select_related("user", "branch")}
    made, problems = 0, []
    for n, r in enumerate(rows, 2):
        g = lambda f: r[ix[f]] if ix[f] is not None and ix[f] < len(r) else None
        p = officers.get(key(g("officer")))
        if not p:
            problems.append(f"Row {n}: unknown officer code '{clean(g('officer'))}'.")
            continue
        if not user_can_branch(user, p.branch):
            problems.append(f"Row {n}: officer {p.staff_code} is in another branch.")
            continue
        try:
            amt = to_amount(g("amount"))
        except FieldError as e:
            problems.append(f"Row {n}: {e}")
            continue
        fd = to_date(g("for_date"), allow_serial=True)
        if not fd:
            problems.append(f"Row {n}: 'For Date' isn't a date.")
            continue
        pa = g("paid_at")
        if isinstance(pa, dt.datetime):
            paid = timezone.make_aware(pa) if timezone.is_naive(pa) else pa
        else:
            d2 = to_date(pa, allow_serial=True)
            paid = timezone.make_aware(dt.datetime.combine(d2, dt.time(12, 0))) if d2 else timezone.now()
        try:
            Deposit.objects.create(officer=p.user, branch=p.branch, for_date=fd, amount=amt, paid_at=paid,
                                   reference=clean(g("reference"))[:60], recorded_by=user, source="import")
            made += 1
        except IntegrityError:
            problems.append(f"Row {n}: reference '{clean(g('reference'))}' was already recorded, so it was skipped.")
    return made, problems


def user_can_branch(user, branch):
    from .security import role_of
    r = role_of(user)
    if r in ("admin", "qa"):
        return True
    return getattr(getattr(user, "profile", None), "branch_id", None) == (branch.id if branch else None)


def overview(branch_ids=None, day=None):
    day = day or timezone.localdate()
    cols = Collection.objects.filter(collection_date=day, voided=False)
    deps = Deposit.objects.filter(for_date=day)
    exs = CollectionException.objects.filter(status="open")
    if branch_ids is not None:
        cols, deps, exs = cols.filter(branch_id__in=branch_ids), deps.filter(branch_id__in=branch_ids), exs.filter(branch_id__in=branch_ids)
    collected = cols.aggregate(s=Sum("amount"))["s"] or ZERO
    deposited = deps.aggregate(s=Sum("amount"))["s"] or ZERO
    return {"day": day, "collected": collected, "deposited": deposited, "not_yet": max(ZERO, collected - deposited),
            "receipts": cols.count(), "officers_active": cols.values("officer").distinct().count(),
            "open_exceptions": exs.count(), "open_amount": exs.aggregate(s=Sum("amount"))["s"] or ZERO,
            "overdue_exceptions": exs.filter(deadline__lt=timezone.now()).count(),
            "high_open": exs.filter(kind__in=["shortage", "dispute"]).count(),
            "deadline": deadline_for(day)}


def per_officer_today(branch_ids=None, day=None):
    day = day or timezone.localdate()
    profs = Profile.objects.filter(role="officer", user__is_active=True).select_related("user", "branch")
    if branch_ids is not None:
        profs = profs.filter(branch_id__in=branch_ids)
    deadline = deadline_for(day)
    out = []
    for p in profs:
        cols = Collection.objects.filter(officer=p.user, collection_date=day, voided=False)
        collected = cols.aggregate(s=Sum("amount"))["s"] or ZERO
        deposited = Deposit.objects.filter(officer=p.user, for_date=day).aggregate(s=Sum("amount"))["s"] or ZERO
        chk = DayCheck.objects.filter(officer=p.user, date=day).first()
        if collected == 0 and deposited == 0:
            state, css = "No collections", "grey"
        elif deposited >= collected:
            state, css = ("Balanced", "good") if deposited == collected else ("Over", "warn")
        elif timezone.now() <= deadline:
            state, css = "Awaiting deposit", "warn"
        else:
            state, css = "Short", "bad"
        last = cols.order_by("-collected_at").first()
        out.append({"p": p, "collected": collected, "deposited": deposited, "gap": collected - deposited,
                    "receipts": cols.count(), "state": state, "css": css, "check": chk,
                    "last": local(last.collected_at) if last else None})
    out.sort(key=lambda r: ({"Short": 0, "Awaiting deposit": 1, "Over": 2, "Balanced": 3, "No collections": 4}[r["state"]], -r["gap"]))
    return out


def daily_series(branch_ids=None, days=14):
    today = timezone.localdate()
    labels, col_s, dep_s = [], [], []
    for i in range(days - 1, -1, -1):
        d = today - dt.timedelta(days=i)
        c = Collection.objects.filter(collection_date=d, voided=False)
        p = Deposit.objects.filter(for_date=d)
        if branch_ids is not None:
            c, p = c.filter(branch_id__in=branch_ids), p.filter(branch_id__in=branch_ids)
        labels.append(f"{d:%d %b}")
        col_s.append(float(c.aggregate(s=Sum("amount"))["s"] or 0))
        dep_s.append(float(p.aggregate(s=Sum("amount"))["s"] or 0))
    return {"labels": labels, "collected": col_s, "deposited": dep_s}


__all__ = ["FieldError", "Count", "Q"]
