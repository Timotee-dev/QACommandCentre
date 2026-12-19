# QA Command Centre — v5 (with Field Collections Control)

Local-only Django web app for bank QA call-over attestation reporting.
Runs on `127.0.0.1` (never exposed to the network), stores history in SQLite, and builds the
branded PowerPoint deck for each week.

## Run from source (your laptop)
```
start.bat                       # first run creates .venv and installs packages
# or: python launcher.py        # starts waitress on 127.0.0.1:8765 and opens the browser
```
Sample data: `python sample/make_weeks.py 8` makes 8 weeks of fake workbooks in `sample/weeks`.

## Build for Mom's laptop
`build.bat` → `release\QACommandCentre\` (PyInstaller one-folder build, console window shows it's running).
Copy the whole folder, add a Desktop shortcut to `QACommandCentre.exe`.
Data lives in `data\` next to the .exe: SQLite DB, kept source workbooks, generated decks, error log.

## Structure
| Path | Purpose |
|---|---|
| `launcher.py` | Picks a port (8765+), runs migrations, serves with waitress, opens browser; reuses a running instance |
| `qacc/` | Django settings/urls. `QACC_DATA_DIR` env var overrides the data folder |
| `core/models.py` | Centre, Period (one per week), CentreResult (centre × week), ExceptionItem |
| `core/services.py` | Upload staging, preview, commit (replace same week), rebuild, delete, bulk import |
| `core/analytics.py` | Trends, deltas, streaks, repeat offenders, movers, region league, centre profiles |
| `core/templates`, `core/static` | UI (Chart.js bundled locally, no CDN) |
| `callover/` | Excel reader, analysis, deck builder (shared with the v1 desktop tool) |
| `config.json` | Brand, tiers, column synonyms, memo header, email summary, follow-up ladder + wording. A copy next to the .exe overrides the bundled one |
| `report_types.json` | Non-call-over report types: detection keywords, column synonyms, open/closed words, labels. Edited copy next to the .exe wins (by id) |
| `callover/register.py`, `register_deck.py` | Generic register engine (detect, read, analyse) + deck for those types |
| `core/followups.py`, `contacts.py`, `emailing.py` | Escalation ladder, contact matching (centre → area → region), .eml drafts (X-Unsent) |
| `core/documents.py` | Attestation memo (.docx) and HTML email summaries |
| `sample/make_reports.py` | Fake files for every report type + a contact list |

## v4 tools
| Module | Feature |
|---|---|
| `core/scorecard.py` | Monthly 0–100 centre score from all reports; weights/penalties in `config.json` → `scorecard`; Excel export |
| `core/compare.py` | Month/week call-over or register-vs-register comparison; movers, regions, types; deck |
| `core/library.py` | `ExceptionGuide` (risk, effect, preventive action, training topic; seeded in migration 0005); fuzzy matching; Excel import/export; risk review deck |
| `core/checker.py` | Templates with data-validation dropdowns; file checker → issue list + highlighted, commented copy |
| `core/automation.py` | Inbox watcher thread (started by `launcher.py`, 30 s; `watch_folder` in config), `Activity` log, `Reminder` due/overdue logic |
| `core/evidence.py` | Date-range zip: decks, memos, .eml summaries, sources, follow-ups + log, scorecards, index |
| `core/reasons.py` | Per-centre reason on `CentreResult` (captured on follow-ups), system/process/people analysis, Root causes page; fed into AI context |
| `core/brief.py` | One-page Monday brief (print CSS fits A4), suggested action rules, .eml version |
| `core/training.py` | Topic priority from call-over + RQAM exceptions via the library; 3Ds-style training deck |

## Field collections control (`fieldops/`)
Microfinance field collections: officers record collections on a phone page, customers get an SMS receipt,
tellers record deposits, and an end-of-day check turns shortages and late deposits into exceptions with deadlines.
| File | Purpose |
|---|---|
| `fieldops/models.py` | Branch, Profile (role/branch/staff code/lockout), Customer (savings/loan), Collection (immutable, client UUID), Deposit, DayCheck, CollectionException, SmsMessage, AuditLog |
| `fieldops/security.py` | Roles, branch scoping, `LoginRequiredMiddleware` (server mode = login everywhere), audit helper |
| `fieldops/services.py` | Receipts, SMS (simulated / Termii), duplicate & back-dating checks, voids, disputes, loan schedule + PAR, end-of-day check + scheduler, Excel imports, stats |
| `fieldops/views.py` | Accounts (login/lockout/setup/password), officer phone app + JSON API (offline queue), supervisor/QA pages, users, audit |
| `fieldops/management/commands/fieldops_demo.py` | DEMO data only (`python manage.py fieldops_demo --admin admin.demo`) |
Server mode and security: see `FIELD COLLECTIONS - SETUP FOR IT.txt`.

## Privacy choices
- Binds to 127.0.0.1 only; no external requests (no CDN, fonts or analytics).
- Ticket owner names are not stored in the database.

## Status
- **Phase 1, done:** call-over decks, history, dashboard, centre profiles.
- **Phase 2, done:** contacts (pre-filled Excel template), escalation ladder, Outlook drafts, sent/responded/overdue tracking.
- **Phase 3, done (on sample data):** exceptions (RQAM), GL overage, CCTV, BVN equipment, charges & VAT review; memo + email summaries.
  Report types were configured from descriptions of her past reports and **must be calibrated against her real files**:
  adjust `report_types.json` (column synonyms, open/closed words) rather than code.
- **Phase 4, done:** AI analyst (`core/ai.py`). Anthropic Messages API via urllib (no SDK dependency), off until a key is saved.
  Context = pseudonymised text snapshot (centres → `SC-<id>`; decoded locally), aggregates only; `/ai/context/` shows it.
  Q&A with threads, optional `<chart>` JSON rendered with Chart.js, AI commentary on reports (editable; used in memo + email).
  `QACC_AI_MOCK=1` gives simulated answers for testing without an API key. Tested against the live endpoint up to authentication only.

## Private settings
Put bank-specific settings (bank name, SMS keys, server hosts) in `config.local.json` next to `config.json`.
It overrides `config.json` and is in `.gitignore`, so it never goes to GitHub. Your data (`data/`: database,
uploads, reports, AI key, secret key) is also ignored.
