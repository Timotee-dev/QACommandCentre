from django.db import migrations

GUIDES = [
    ("Call-over not done within T+1", "High",
     "call-over not done\ncallover not done\ncall over not done\nlate call-over",
     "Unauthorised or erroneous transactions go undetected beyond the window for recall, exposing the bank to fraud and financial loss.",
     "Area Managers to confirm daily call-over completion by 10am T+1; escalate non-completion to the Regional Manager the same day.",
     "Call-over discipline & daily controls"),
    ("Unauthorised GL posting", "High", "unauthorized gl posting\ngl posting without approval",
     "Funds can be diverted through internal accounts, causing loss, misstatement of financials and regulatory sanctions.",
     "Enforce maker-checker on all GL postings; review GL posting reports daily and investigate any posting without documented approval.",
     "GL & suspense account management"),
    ("Missing KYC documents", "Medium", "kyc documents missing\nincomplete kyc\nkyc deficiency",
     "Breach of CBN KYC/AML regulations, risk of fines, and accounts that can be used for fraud or money laundering.",
     "Do not activate accounts until the KYC checklist is complete and verified; run monthly KYC completeness reviews per service centre.",
     "KYC & account opening standards"),
    ("BVN mismatch on account opening", "Medium", "bvn mismatch\nbvn not linked",
     "Identity cannot be reliably verified; exposure to impersonation fraud and CBN sanctions.",
     "Validate BVN details against NIBSS before account activation; reject or escalate any mismatch.",
     "KYC & account opening standards"),
    ("Cash shortage not reported", "High", "unreported cash shortage\ncash shortage",
     "Losses are concealed, staff fraud may go undetected, and the bank's cash position is misstated.",
     "Report all cash differences the same day; reconcile teller and vault positions at close of business with dual sign-off.",
     "Cash & vault management"),
    ("Vault register not updated", "Medium", "vault register\nvault register not maintained",
     "Weak audit trail over cash movements; shortages or theft may not be traced to responsible staff.",
     "Update the vault register for every movement under dual control; Service Manager to review and sign daily.",
     "Cash & vault management"),
    ("Signature mismatch", "Low", "signature not matching\nsignature verification",
     "Fraudulent withdrawals may be honoured, leading to customer losses and claims against the bank.",
     "Verify signatures against the mandate on every instrument; refer doubtful signatures to a second officer before payment.",
     "Payments & instrument verification"),
    ("Dormant account reactivated without mandate", "High", "dormant account reactivation\nreactivated without mandate",
     "Dormant accounts are a common fraud target; unauthorised reactivation can lead to withdrawal of customer funds.",
     "Reactivate dormant accounts only with a signed customer request, fresh KYC and Service Manager approval.",
     "KYC & account opening standards"),
    ("ATM replenishment variance", "High", "atm variance\natm cash variance",
     "Unexplained ATM cash differences may indicate theft, mis-loading or reconciliation failure, leading to losses.",
     "Load ATMs under dual control, reconcile counters immediately after replenishment, and escalate any variance the same day.",
     "Cash & vault management"),
    ("Suspense account not cleared", "Medium", "suspense not cleared\nuncleared suspense\nopen suspense items",
     "Long-outstanding suspense items hide errors or fraud and distort the financial statements.",
     "Review suspense balances weekly; clear or escalate items older than 30 days with supporting evidence.",
     "GL & suspense account management"),
    ("1XPRESS transaction not reconciled", "Medium", "1xpress not reconciled\nunreconciled 1xpress",
     "Unreconciled transfers can result in duplicate payments, unclaimed balances or customer complaints.",
     "Reconcile 1XPRESS transactions daily and resolve breaks before close of business.",
     "Reconciliation discipline"),
    ("Customer file not properly arranged", "Low", "customer file\nfile not arranged",
     "Documents cannot be produced quickly for audit, regulators or disputes.",
     "Arrange customer files using the standard checklist and index; spot-check files monthly.",
     "Documentation & record keeping"),
    ("Cheque book register not updated", "Low", "cheque book register\ncheque register",
     "Cheque books may be issued or collected without trace, enabling cheque fraud.",
     "Record every cheque book issued and collected, with customer acknowledgement, and review weekly.",
     "Payments & instrument verification"),
]

REMINDERS = [
    ("Weekly call-over attestation report", "callover", "weekly", 0, 5),
    ("Monthly QA exception report (RQAM)", "exceptions", "monthly", 0, 5),
    ("Monthly GL overage review", "gl_overage", "monthly", 0, 10),
]


def seed(apps, schema_editor):
    G = apps.get_model("core", "ExceptionGuide")
    for name, risk, aliases, effect, action, topic in GUIDES:
        G.objects.get_or_create(name=name, defaults={"risk": risk, "aliases": aliases, "effect": effect,
                                                     "preventive_action": action, "training_topic": topic})
    R = apps.get_model("core", "Reminder")
    for name, rt, cad, wd, dom in REMINDERS:
        R.objects.get_or_create(name=name, defaults={"report_type": rt, "cadence": cad, "weekday": wd, "day_of_month": dom})


class Migration(migrations.Migration):
    dependencies = [("core", "0004_v4_library_automation")]
    operations = [migrations.RunPython(seed, migrations.RunPython.noop)]
