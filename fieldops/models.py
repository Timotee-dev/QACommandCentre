"""Field collections control: officers collect cash in the field; the bank checks every naira reaches it the same day."""
from django.conf import settings
from django.db import models

ROLES = [
    ("admin", "Administrator"),
    ("qa", "Head of QA / Internal control"),
    ("supervisor", "Branch supervisor"),
    ("teller", "Teller"),
    ("officer", "Field officer"),
]


class Branch(models.Model):
    code = models.CharField(max_length=20, unique=True)
    name = models.CharField(max_length=150)
    region = models.CharField(max_length=120, blank=True)
    active = models.BooleanField(default=True)

    class Meta:
        ordering = ["name"]
        verbose_name_plural = "branches"

    def __str__(self):
        return self.name


class Profile(models.Model):
    user = models.OneToOneField(settings.AUTH_USER_MODEL, on_delete=models.CASCADE, related_name="profile")
    role = models.CharField(max_length=20, choices=ROLES, default="officer")
    branch = models.ForeignKey(Branch, on_delete=models.PROTECT, null=True, blank=True, related_name="staff")
    staff_code = models.CharField(max_length=30, blank=True)   # officer code, used when importing deposits
    phone = models.CharField(max_length=30, blank=True)
    must_change_password = models.BooleanField(default=True)
    failed_logins = models.PositiveSmallIntegerField(default=0)
    locked_until = models.DateTimeField(null=True, blank=True)

    def __str__(self):
        return f"{self.user.get_full_name() or self.user.username} ({self.get_role_display()})"


class Customer(models.Model):
    PRODUCTS = [("savings", "Savings"), ("loan", "Loan"), ("both", "Savings & loan")]
    FREQ = [("daily", "Daily"), ("weekly", "Weekly"), ("monthly", "Monthly")]
    account_no = models.CharField(max_length=30, unique=True)
    name = models.CharField(max_length=150)
    phone = models.CharField(max_length=30, blank=True)
    branch = models.ForeignKey(Branch, on_delete=models.PROTECT, related_name="customers")
    officer = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True,
                                related_name="customers")
    product = models.CharField(max_length=10, choices=PRODUCTS, default="savings")
    loan_installment = models.DecimalField(max_digits=14, decimal_places=2, null=True, blank=True)
    loan_frequency = models.CharField(max_length=10, choices=FREQ, blank=True)
    loan_next_due = models.DateField(null=True, blank=True)
    loan_balance = models.DecimalField(max_digits=14, decimal_places=2, null=True, blank=True)
    loan_paid_towards_due = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    active = models.BooleanField(default=True)
    created = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["name"]

    def __str__(self):
        return f"{self.name} ({self.account_no})"

    @property
    def has_loan(self):
        return self.product in ("loan", "both") and self.loan_installment


class Collection(models.Model):
    KINDS = [("savings", "Savings deposit"), ("loan", "Loan repayment")]
    receipt_no = models.CharField(max_length=30, unique=True, blank=True)
    client_uuid = models.CharField(max_length=64, unique=True)   # from the phone: makes offline re-sends safe
    officer = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, related_name="collections")
    branch = models.ForeignKey(Branch, on_delete=models.PROTECT, related_name="collections")
    customer = models.ForeignKey(Customer, on_delete=models.PROTECT, related_name="collections")
    kind = models.CharField(max_length=10, choices=KINDS)
    amount = models.DecimalField(max_digits=14, decimal_places=2)
    collected_at = models.DateTimeField()      # when the officer took the cash (phone time, checked)
    received_at = models.DateTimeField(auto_now_add=True)   # when the server got it
    collection_date = models.DateField(db_index=True)
    latitude = models.DecimalField(max_digits=9, decimal_places=6, null=True, blank=True)
    longitude = models.DecimalField(max_digits=9, decimal_places=6, null=True, blank=True)
    note = models.CharField(max_length=200, blank=True)
    synced_offline = models.BooleanField(default=False)
    voided = models.BooleanField(default=False)
    void_reason = models.CharField(max_length=300, blank=True)
    voided_by = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, null=True, blank=True,
                                  related_name="voided_collections")
    voided_at = models.DateTimeField(null=True, blank=True)

    class Meta:
        ordering = ["-collected_at"]


class Deposit(models.Model):
    """Cash an officer paid into the bank, recorded by a teller or supervisor (never by the officer)."""
    officer = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, related_name="deposits")
    branch = models.ForeignKey(Branch, on_delete=models.PROTECT, related_name="deposits")
    for_date = models.DateField(db_index=True)          # which day's collections this pays in
    amount = models.DecimalField(max_digits=14, decimal_places=2)
    paid_at = models.DateTimeField()
    reference = models.CharField(max_length=60)          # teller slip / core banking reference
    recorded_by = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, related_name="recorded_deposits")
    recorded_at = models.DateTimeField(auto_now_add=True)
    source = models.CharField(max_length=20, default="manual")   # manual / import

    class Meta:
        ordering = ["-paid_at"]
        constraints = [models.UniqueConstraint(fields=["branch", "reference"], name="unique_deposit_reference")]


class DayCheck(models.Model):
    """Result of the end-of-day check for one officer on one day."""
    STATUSES = [("balanced", "Balanced"), ("short", "Short"), ("over", "Over"), ("late", "Paid in late"),
                ("awaiting", "Awaiting deposit"), ("nothing", "No collections")]
    officer = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, related_name="day_checks")
    branch = models.ForeignKey(Branch, on_delete=models.PROTECT, related_name="day_checks")
    date = models.DateField(db_index=True)
    collected = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    deposited = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    deposited_on_time = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    receipts = models.PositiveIntegerField(default=0)
    status = models.CharField(max_length=10, choices=STATUSES)
    checked_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ["-date"]
        constraints = [models.UniqueConstraint(fields=["officer", "date"], name="one_check_per_officer_day")]

    @property
    def difference(self):
        return self.deposited - self.collected


class CollectionException(models.Model):
    KINDS = [("shortage", "Cash shortage"), ("late_deposit", "Late deposit"), ("excess", "Unexplained excess"),
             ("dispute", "Customer dispute"), ("void", "Voided receipt"), ("duplicate", "Possible duplicate"),
             ("backdated", "Back-dated or late-synced receipt")]
    SEVERITY = {"shortage": "High", "dispute": "High", "late_deposit": "Medium", "void": "Medium",
                "backdated": "Medium", "duplicate": "Low", "excess": "Low"}
    kind = models.CharField(max_length=20, choices=KINDS)
    officer = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, related_name="collection_exceptions")
    branch = models.ForeignKey(Branch, on_delete=models.PROTECT, related_name="collection_exceptions")
    date = models.DateField(db_index=True)
    amount = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    collection = models.ForeignKey(Collection, on_delete=models.PROTECT, null=True, blank=True, related_name="exceptions")
    details = models.TextField(blank=True)
    deadline = models.DateTimeField()
    status = models.CharField(max_length=10, choices=[("open", "Open"), ("resolved", "Resolved")], default="open")
    resolution = models.TextField(blank=True)
    resolved_by = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.PROTECT, null=True, blank=True,
                                    related_name="resolved_collection_exceptions")
    resolved_at = models.DateTimeField(null=True, blank=True)
    created = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["status", "-date", "-amount"]

    @property
    def severity(self):
        return self.SEVERITY.get(self.kind, "Medium")


class SmsMessage(models.Model):
    to = models.CharField(max_length=30)
    body = models.TextField()
    kind = models.CharField(max_length=20, default="receipt")   # receipt / loan_reminder / test
    status = models.CharField(max_length=20, default="simulated")  # simulated / sent / failed / no_phone
    provider = models.CharField(max_length=20, default="simulated")
    error = models.CharField(max_length=300, blank=True)
    collection = models.ForeignKey(Collection, on_delete=models.SET_NULL, null=True, blank=True, related_name="sms")
    customer = models.ForeignKey(Customer, on_delete=models.SET_NULL, null=True, blank=True, related_name="sms")
    created = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["-created"]


class AuditLog(models.Model):
    """Every change made in field collections and accounts: who, what, when, from where. Never edited or deleted in the app."""
    at = models.DateTimeField(auto_now_add=True, db_index=True)
    user = models.ForeignKey(settings.AUTH_USER_MODEL, on_delete=models.SET_NULL, null=True, blank=True)
    username = models.CharField(max_length=150, blank=True)
    action = models.CharField(max_length=60)
    target = models.CharField(max_length=200, blank=True)
    details = models.TextField(blank=True)
    ip = models.CharField(max_length=60, blank=True)

    class Meta:
        ordering = ["-at"]
