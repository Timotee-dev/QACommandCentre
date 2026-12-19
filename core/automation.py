"""Watch folder (files dropped in are imported automatically) and deadline reminders."""
import datetime as dt
import os
import shutil
import threading
import time
import traceback
from pathlib import Path

from django.conf import settings
from django.db import close_old_connections
from django.utils import timezone

from callover.config import load_config
from callover.reader import ReadError

from .models import Activity, Contact, Period, RegisterReport, Reminder

_lock = threading.Lock()


def inbox_folder():
    cfg = load_config()
    custom = (cfg.get("watch_folder") or "").strip()
    folder = Path(custom) if custom else settings.DATA_DIR / "Inbox"
    for sub in ("", "Processed", "Problems"):
        (folder / sub).mkdir(parents=True, exist_ok=True)
    return folder


def pending_files():
    folder = inbox_folder()
    return sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm")
                  and not p.name.startswith("~$"))


def _move(path, dest_dir):
    dest = dest_dir / path.name
    n = 2
    while dest.exists():
        dest = dest_dir / f"{path.stem} ({n}){path.suffix}"
        n += 1
    shutil.move(str(path), str(dest))
    return dest


class _Upload:
    """Looks enough like an uploaded file for services.stage_upload."""

    def __init__(self, path):
        self.path, self.name = path, path.name

    def chunks(self):
        with open(self.path, "rb") as fh:
            while True:
                b = fh.read(1 << 20)
                if not b:
                    break
                yield b


def process_inbox(min_age_seconds=10):
    """Import every finished file in the inbox. Returns number of files handled."""
    from . import followups, services
    if not _lock.acquire(blocking=False):
        return 0
    handled = 0
    try:
        folder = inbox_folder()
        for path in pending_files():
            if time.time() - path.stat().st_mtime < min_age_seconds:
                continue  # still being copied
            handled += 1
            try:
                (name, kind, obj, err), = services.bulk_import_any([_Upload(path)])
                if obj is None:
                    raise ReadError(err)
                _move(path, folder / "Processed")
                if kind == "callover":
                    msg = f"Imported call-over file '{path.name}' ({obj.label_long})."
                    if obj.outstanding and Contact.objects.exists() and not obj.followups.exists():
                        made, missing = followups.generate(obj)
                        msg += f" {made} follow-up email{'s' if made != 1 else ''} drafted (not sent)."
                    Activity.objects.create(kind="ok", message=msg, link=f"/reports/{obj.pk}/")
                else:
                    Activity.objects.create(kind="ok", message=f"Imported {kind} '{path.name}' ({obj.label_long}).",
                                            link=f"/registers/{obj.pk}/")
            except Exception as exc:
                moved = _move(path, folder / "Problems")
                reason = str(exc) if isinstance(exc, ReadError) else f"Unexpected problem: {exc}"
                (moved.parent / (moved.stem + " - PROBLEM.txt")).write_text(reason, encoding="utf-8")
                Activity.objects.create(kind="problem", message=f"Couldn't import '{path.name}': {reason}", link="/automation/")
    finally:
        _lock.release()
    return handled


def start_watcher(interval=30):
    def loop():
        while True:
            try:
                close_old_connections()
                process_inbox()
            except Exception:
                try:
                    with open(settings.DATA_DIR / "error_log.txt", "a", encoding="utf-8") as fh:
                        fh.write(f"\n==== watcher {dt.datetime.now():%Y-%m-%d %H:%M} ====\n{traceback.format_exc()}\n")
                except OSError:
                    pass
            time.sleep(interval)
    t = threading.Thread(target=loop, name="inbox-watcher", daemon=True)
    t.start()
    return t


# ----------------------------------------------------------------- reminders
def _has_report(report_type, start, end):
    if report_type == "callover":
        return Period.objects.filter(report_type="callover", start__gte=start, start__lte=end).first()
    return RegisterReport.objects.filter(report_type=report_type, start__lte=end, end__gte=start).first()


def reminder_status(rem, today=None):
    today = today or timezone.localdate()
    if rem.cadence == "weekly":
        monday = today - dt.timedelta(days=today.weekday())
        due = monday + dt.timedelta(days=rem.weekday)
        cover_start, cover_end = monday - dt.timedelta(days=7), monday - dt.timedelta(days=1)
        covers = f"week of {cover_start:%d %b}"
    else:
        first = today.replace(day=1)
        due = first.replace(day=min(rem.day_of_month, 28))
        cover_end = first - dt.timedelta(days=1)
        cover_start = cover_end.replace(day=1)
        covers = f"{cover_start:%B %Y}"
    found = _has_report(rem.report_type, cover_start, cover_end)
    if found:
        state, css = "Done", "good"
    elif today > due:
        state, css = f"Overdue since {due:%a %d %b}", "bad"
    elif today == due:
        state, css = "Due today", "warn"
    else:
        state, css = f"Due {due:%a %d %b}", "grey"
    link = None
    if found:
        link = f"/reports/{found.pk}/" if rem.report_type == "callover" else f"/registers/{found.pk}/"
    return {"r": rem, "due": due, "covers": covers, "state": state, "css": css, "link": link}


def reminders_overview():
    return [reminder_status(r) for r in Reminder.objects.filter(active=True)]


def recent_activity(n=8):
    return list(Activity.objects.all()[:n])


def inbox_path_display():
    return os.path.normpath(str(inbox_folder()))
