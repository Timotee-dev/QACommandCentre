from django.db import models


class Centre(models.Model):
    """A service centre. One row per centre, kept across all uploaded weeks."""
    key = models.CharField(max_length=200, unique=True)  # normalised name used for matching
    name = models.CharField(max_length=200)
    sol = models.CharField(max_length=50, blank=True)
    region = models.CharField(max_length=120, blank=True)
    area = models.CharField(max_length=120, blank=True)

    class Meta:
        ordering = ["name"]

    def __str__(self):
        return self.name


class Period(models.Model):
    """One uploaded call-over report (a week or a month)."""
    REPORT_TYPES = [("callover", "Call-Over Attestation")]
    report_type = models.CharField(max_length=30, choices=REPORT_TYPES, default="callover")
    start = models.DateField()
    end = models.DateField()
    label = models.CharField(max_length=60)         # e.g. "13-17 Jul 2026"
    label_long = models.CharField(max_length=80)    # e.g. "13 – 17 July 2026"
    source_name = models.CharField(max_length=255)
    uploaded_at = models.DateTimeField(auto_now=True)
    total = models.PositiveIntegerField(default=0)
    compliant = models.PositiveIntegerField(default=0)
    outstanding = models.PositiveIntegerField(default=0)
    missed_days = models.FloatField(default=0)
    exceptions_total = models.FloatField(null=True, blank=True)
    exceptions_pending = models.FloatField(null=True, blank=True)
    narrative = models.TextField(blank=True)
    warnings = models.JSONField(default=list, blank=True)
    late_centres = models.JSONField(default=list, blank=True)
    deck_file = models.CharField(max_length=255, blank=True)
    source_file = models.CharField(max_length=255, blank=True)
    ai_summary = models.TextField(blank=True)  # reviewed AI commentary, used in memo + email

    class Meta:
        ordering = ["-start", "-end"]
        constraints = [models.UniqueConstraint(fields=["report_type", "start", "end"], name="one_report_per_period")]

    def __str__(self):
        return f"{self.get_report_type_display()} {self.label}"

    @property
    def rate(self):
        return round(100.0 * self.compliant / self.total, 1) if self.total else 0.0

    @property
    def days(self):
        return (self.end - self.start).days + 1


class CentreResult(models.Model):
    """How one centre did in one period."""
    period = models.ForeignKey(Period, on_delete=models.CASCADE, related_name="results")
    centre = models.ForeignKey(Centre, on_delete=models.CASCADE, related_name="results")
    compliant = models.BooleanField(default=True)
    late = models.BooleanField(default=False)
    days_missed = models.FloatField(default=0)
    missed_dates = models.JSONField(default=list, blank=True)
    tier = models.CharField(max_length=40, blank=True)
    region = models.CharField(max_length=120, blank=True)
    reason = models.CharField(max_length=120, blank=True)      # why call-over was missed (from the Area Manager's reply)
    reason_note = models.CharField(max_length=300, blank=True)

    class Meta:
        constraints = [models.UniqueConstraint(fields=["period", "centre"], name="one_result_per_centre")]


class ExceptionItem(models.Model):
    period = models.ForeignKey(Period, on_delete=models.CASCADE, related_name="exceptions")
    centre = models.ForeignKey(Centre, on_delete=models.CASCADE, related_name="exceptions")
    exc_type = models.CharField(max_length=255, blank=True)
    count = models.FloatField(default=1)
    status = models.CharField(max_length=80, blank=True)
    pending = models.BooleanField(default=False)


# ============================================================ Phase 2: follow-ups
class Contact(models.Model):
    """Who to email about a centre. Matched by centre first, then area, then region."""
    SCOPES = [("centre", "Service centre"), ("area", "Area"), ("region", "Region")]
    scope = models.CharField(max_length=10, choices=SCOPES, default="centre")
    key = models.CharField(max_length=200)          # normalised centre/area/region name
    label = models.CharField(max_length=200)        # as typed
    name = models.CharField(max_length=150, blank=True)
    email = models.CharField(max_length=500)        # one or more, separated by ; or ,
    cc = models.CharField(max_length=500, blank=True)            # added from level 2
    escalate_to = models.CharField(max_length=500, blank=True)   # added at the top level

    class Meta:
        ordering = ["scope", "label"]
        constraints = [models.UniqueConstraint(fields=["scope", "key"], name="one_contact_per_scope_key")]

    def __str__(self):
        return f"{self.name or self.email} ({self.label})"


class FollowUp(models.Model):
    STATUSES = [("draft", "To send"), ("sent", "Sent, awaiting reply"), ("responded", "Responded"),
                ("resolved", "Resolved"), ("skipped", "Skipped")]
    period = models.ForeignKey(Period, on_delete=models.CASCADE, related_name="followups")
    contact = models.ForeignKey(Contact, on_delete=models.SET_NULL, null=True, blank=True, related_name="followups")
    recipient = models.CharField(max_length=200)
    to = models.CharField(max_length=500)
    cc = models.CharField(max_length=1000, blank=True)
    level = models.PositiveSmallIntegerField(default=1)
    level_name = models.CharField(max_length=60)
    subject = models.CharField(max_length=300)
    body_html = models.TextField()
    body_text = models.TextField()
    centres = models.JSONField(default=list)
    status = models.CharField(max_length=12, choices=STATUSES, default="draft")
    sent_at = models.DateTimeField(null=True, blank=True)
    responded_at = models.DateTimeField(null=True, blank=True)
    note = models.TextField(blank=True)
    created = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["-level", "recipient"]


# ============================================================ Phase 3: other reports
class RegisterReport(models.Model):
    """Any non-call-over QA report (exceptions, GL overage, CCTV audit, BVN equipment, charges review…)."""
    report_type = models.CharField(max_length=40)
    type_name = models.CharField(max_length=120)
    start = models.DateField()
    end = models.DateField()
    label = models.CharField(max_length=60)
    label_long = models.CharField(max_length=80)
    source_name = models.CharField(max_length=255)
    source_file = models.CharField(max_length=255, blank=True)
    deck_file = models.CharField(max_length=255, blank=True)
    summary = models.JSONField(default=dict)
    narrative = models.TextField(blank=True)
    warnings = models.JSONField(default=list, blank=True)
    columns = models.JSONField(default=dict, blank=True)
    ai_summary = models.TextField(blank=True)
    uploaded_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ["-start", "report_type"]
        constraints = [models.UniqueConstraint(fields=["report_type", "start", "end"], name="one_register_per_period")]

    def __str__(self):
        return f"{self.type_name} {self.label}"


class RegisterItem(models.Model):
    report = models.ForeignKey(RegisterReport, on_delete=models.CASCADE, related_name="items")
    centre = models.ForeignKey(Centre, on_delete=models.SET_NULL, null=True, blank=True, related_name="register_items")
    centre_name = models.CharField(max_length=200, blank=True)
    region = models.CharField(max_length=120, blank=True)
    category = models.CharField(max_length=255, blank=True)
    severity = models.CharField(max_length=60, blank=True)
    status = models.CharField(max_length=80, blank=True)
    is_open = models.BooleanField(null=True)
    count = models.FloatField(default=1)
    amount = models.FloatField(null=True, blank=True)
    currency = models.CharField(max_length=10, blank=True)
    item_date = models.DateField(null=True, blank=True)
    age_days = models.IntegerField(null=True, blank=True)
    ref = models.CharField(max_length=200, blank=True)


# ============================================================ Phase 4: AI analyst
class AISettings(models.Model):
    """Single row. The AI is off until an API key is saved."""
    api_key = models.CharField(max_length=300, blank=True)
    model = models.CharField(max_length=80, default="claude-sonnet-5-5")
    share_names = models.BooleanField(default=False)   # False: centres sent as codes like SC-017
    share_amounts = models.BooleanField(default=True)  # aggregated money totals only

    @classmethod
    def get(cls):
        obj, _ = cls.objects.get_or_create(pk=1)
        return obj

    @property
    def enabled(self):
        return bool(self.api_key.strip())


class AIQuestion(models.Model):
    thread = models.PositiveIntegerField(default=1)
    question = models.TextField()
    answer = models.TextField(blank=True)
    chart = models.JSONField(null=True, blank=True)
    error = models.TextField(blank=True)
    model = models.CharField(max_length=80, blank=True)
    tokens_in = models.PositiveIntegerField(default=0)
    tokens_out = models.PositiveIntegerField(default=0)
    created = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["created"]


# ============================================================ v4: library, automation
class ExceptionGuide(models.Model):
    """What an exception means: its risk, the effect if it crystallises, how to prevent it, and the training it points to."""
    RISKS = [("High", "High"), ("Medium", "Medium"), ("Low", "Low")]
    name = models.CharField(max_length=200, unique=True)
    aliases = models.TextField(blank=True, help_text="Other wordings, one per line")
    risk = models.CharField(max_length=10, choices=RISKS, default="Medium")
    effect = models.TextField(blank=True)
    preventive_action = models.TextField(blank=True)
    training_topic = models.CharField(max_length=120, blank=True)

    class Meta:
        ordering = ["name"]

    def __str__(self):
        return self.name


class Reminder(models.Model):
    CADENCES = [("weekly", "Weekly"), ("monthly", "Monthly")]
    WEEKDAYS = [(0, "Monday"), (1, "Tuesday"), (2, "Wednesday"), (3, "Thursday"), (4, "Friday")]
    name = models.CharField(max_length=150)
    report_type = models.CharField(max_length=40)          # "callover" or a report_types.json id
    cadence = models.CharField(max_length=10, choices=CADENCES, default="weekly")
    weekday = models.PositiveSmallIntegerField(choices=WEEKDAYS, default=0)   # weekly: due on this day
    day_of_month = models.PositiveSmallIntegerField(default=5)                # monthly: due on this day
    active = models.BooleanField(default=True)

    class Meta:
        ordering = ["cadence", "name"]


class Activity(models.Model):
    """Things the app did by itself (watch folder imports, auto-drafted follow-ups)."""
    created = models.DateTimeField(auto_now_add=True)
    kind = models.CharField(max_length=20, default="info")   # ok / problem / info
    message = models.TextField()
    link = models.CharField(max_length=200, blank=True)

    class Meta:
        ordering = ["-created"]
