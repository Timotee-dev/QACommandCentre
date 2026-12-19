"""DEMO DATA ONLY: python manage.py fieldops_demo
Creates 3 branches, staff (password Demo-pass-2026!), 120 customers and 12 days of collections and deposits,
including some shortages, late deposits, a void and a dispute, then runs the end-of-day checks.
Refuses to run if real collections already exist (unless --force)."""
import datetime as dt
import random
import uuid
from decimal import Decimal

from django.contrib.auth import get_user_model
from django.core.management.base import BaseCommand, CommandError
from django.utils import timezone

from fieldops import services as S
from fieldops.models import Branch, Collection, Customer, Deposit, Profile

User = get_user_model()
PW = "Demo-pass-2026!"
FIRST = ["Aisha", "Bola", "Chidi", "Dayo", "Efe", "Funmi", "Garba", "Halima", "Ifeanyi", "Jumoke", "Kunle", "Lami", "Musa",
         "Nkechi", "Ola", "Precious", "Rotimi", "Sadia", "Tobi", "Uche", "Victoria", "Wale", "Yemi", "Zainab"]
LAST = ["Adeyemi", "Bello", "Chukwu", "Danjuma", "Eze", "Fashola", "Garba", "Hassan", "Ibrahim", "Johnson", "Kalu", "Lawal",
        "Mohammed", "Nwosu", "Okafor", "Peters", "Quadri", "Salami", "Taiwo", "Umar", "Williams", "Yusuf"]


class Command(BaseCommand):
    help = "Load demo field-collections data (for testing and demos only)."

    def add_arguments(self, parser):
        parser.add_argument("--force", action="store_true")
        parser.add_argument("--admin", help="Also create an admin with this username (demo password)")

    def handle(self, *args, **opts):
        if Collection.objects.exists() and not opts["force"]:
            raise CommandError("Collections already exist. This command is for demo data only; use --force to add anyway.")
        rnd = random.Random(26)
        if opts.get("admin"):
            u, _ = User.objects.get_or_create(username=opts["admin"], defaults={"first_name": "Demo", "last_name": "Admin"})
            u.set_password(PW)
            u.save()
            Profile.objects.update_or_create(user=u, defaults={"role": "admin", "must_change_password": False})
        qa, _ = User.objects.get_or_create(username="qa.head", defaults={"first_name": "Adaeze", "last_name": "(QA demo)"})
        qa.set_password(PW)
        qa.save()
        Profile.objects.update_or_create(user=qa, defaults={"role": "qa", "must_change_password": False})
        branches = []
        for code, name, region in (("LKJ", "Lokoja Branch", "North Central"), ("AKR", "Akure Branch", "South West"),
                                   ("ONT", "Onitsha Branch", "South East")):
            b, _ = Branch.objects.get_or_create(code=code, defaults={"name": name, "region": region})
            branches.append(b)
        officers = []
        n = 1
        for b in branches:
            for role, uname, first in (("supervisor", f"sup.{b.code.lower()}", "Supervisor"), ("teller", f"teller.{b.code.lower()}", "Teller")):
                u, _ = User.objects.get_or_create(username=uname, defaults={"first_name": first, "last_name": b.code})
                u.set_password(PW)
                u.save()
                Profile.objects.update_or_create(user=u, defaults={"role": role, "branch": b, "must_change_password": False})
            for _ in range(2):
                fn, ln = rnd.choice(FIRST), rnd.choice(LAST)
                u, _ = User.objects.get_or_create(username=f"off{n:03d}", defaults={"first_name": fn, "last_name": ln})
                u.set_password(PW)
                u.save()
                Profile.objects.update_or_create(user=u, defaults={"role": "officer", "branch": b, "staff_code": f"OFF{n:03d}",
                                                                  "must_change_password": False, "phone": f"0803{rnd.randint(1000000, 9999999)}"})
                officers.append(u)
                n += 1
        today = timezone.localdate()
        custs = []
        for i in range(120):
            off = officers[i % len(officers)]
            br = off.profile.branch
            product = rnd.choice(["savings", "savings", "loan", "both"])
            loan = product != "savings"
            inst = Decimal(rnd.choice([2000, 2500, 5000, 7500, 10000])) if loan else None
            c, _ = Customer.objects.get_or_create(account_no=f"10{i + 1:08d}", defaults={
                "name": f"{rnd.choice(FIRST)} {rnd.choice(LAST)}", "phone": f"080{rnd.randint(10000000, 99999999)}" if rnd.random() > .05 else "",
                "branch": br, "officer": off, "product": product, "loan_installment": inst,
                "loan_frequency": "weekly" if loan else "", "loan_balance": inst * rnd.randint(6, 20) if loan else None,
                "loan_next_due": today - dt.timedelta(days=rnd.choice([-3, -1, 0, 0, 2, 5, 9, 15, 40, 100])) if loan else None})
            custs.append(c)
        teller_of = {b.id: User.objects.get(username=f"teller.{b.code.lower()}") for b in branches}
        bad_short, bad_late = officers[0], officers[3]
        ref = 1000
        for back in range(12, 0, -1):
            day = today - dt.timedelta(days=back)
            if day.weekday() == 6:
                continue
            for off in officers:
                mine = [c for c in custs if c.officer_id == off.id]
                total = Decimal(0)
                for c in rnd.sample(mine, k=min(len(mine), rnd.randint(5, 10))):
                    kind = "loan" if c.has_loan and rnd.random() < .6 else "savings"
                    amt = c.loan_installment if kind == "loan" else Decimal(rnd.choice([1000, 2000, 3000, 5000, 10000, 15000]))
                    at = timezone.make_aware(dt.datetime.combine(day, dt.time(rnd.randint(9, 15), rnd.randint(0, 59))))
                    col, created, _w = S.record_collection(off, c.id, kind, amt, uuid.uuid4().hex, collected_at=at.isoformat(),
                                                           confirm_duplicate=True, _historical=True)
                    total += amt
                paid = total
                paid_time = dt.time(rnd.randint(14, 16), rnd.randint(0, 59))
                if off == bad_short and back % 3 == 0:
                    paid = total - Decimal(rnd.choice([3000, 5000, 7500]))
                if off == bad_late and back % 2 == 0:
                    paid_time = dt.time(18, rnd.randint(5, 50))
                if off == officers[5] and back == 4:
                    paid_day = day + dt.timedelta(days=1)
                else:
                    paid_day = day
                ref += 1
                Deposit.objects.create(officer=off, branch=off.profile.branch, for_date=day, amount=paid,
                                       paid_at=timezone.make_aware(dt.datetime.combine(paid_day, paid_time)),
                                       reference=f"TLR-{ref}", recorded_by=teller_of[off.profile.branch_id], source="manual")
            S.run_day_check(day)
        # a void and a dispute
        col = Collection.objects.filter(officer=officers[1]).order_by("-collected_at").first()
        sup = User.objects.get(username=f"sup.{officers[1].profile.branch.code.lower()}")
        S.void_collection(col, sup, "Recorded against the wrong customer account; re-entered correctly.")
        col2 = Collection.objects.filter(officer=bad_short, kind="savings").order_by("-collected_at")[2]
        S.record_dispute(col2, sup, col2.amount + Decimal(3000), "Customer called the hotline after receiving the SMS.")
        # today: some collections, not yet paid in
        for off in officers:
            mine = [c for c in custs if c.officer_id == off.id]
            for c in rnd.sample(mine, k=3):
                at = timezone.localtime().replace(hour=9, minute=rnd.randint(0, 59))
                S.record_collection(off, c.id, "savings", Decimal(rnd.choice([2000, 5000])), uuid.uuid4().hex,
                                    collected_at=at.isoformat(), confirm_duplicate=True)
        self.stdout.write(self.style.SUCCESS(
            f"Demo data loaded: {len(branches)} branches, {len(officers)} officers, {len(custs)} customers, "
            f"{Collection.objects.count()} collections. All demo passwords: {PW}"))
