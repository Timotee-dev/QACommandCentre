"""Reading uploads, saving them as history, and building the decks."""
import json
import os
import re
import shutil
import uuid

from django.conf import settings
from django.db import transaction

from callover.analysis import analyse, detect_period, last_week, outstanding_centres
from callover.config import find_file, load_config
from callover.deck import build_deck
from callover.reader import ReadError, key, read_workbook

from .models import Centre, CentreResult, ExceptionItem, Period

__all__ = ["ReadError", "stage_upload", "preview", "commit", "rebuild", "delete_period", "bulk_import"]


def _safe(text):
    text = re.sub(r"[^\w .\-]+", "", text, flags=re.UNICODE)
    return re.sub(r"\s+", " ", text).strip() or "report"


def stage_upload(uploaded):
    """Save an uploaded file to the uploads folder and return its token."""
    name = os.path.basename(uploaded.name)
    if not name.lower().endswith((".xlsx", ".xlsm")):
        if name.lower().endswith(".xls"):
            raise ReadError(f"'{name}' is an old .xls file. Open it in Excel, Save As → Excel Workbook (.xlsx), then upload again.")
        raise ReadError(f"'{name}' is not an Excel file (.xlsx).")
    token = uuid.uuid4().hex
    path = settings.UPLOAD_DIR / f"pending_{token}.xlsx"
    with open(path, "wb") as fh:
        for chunk in uploaded.chunks():
            fh.write(chunk)
    (settings.UPLOAD_DIR / f"pending_{token}.json").write_text(json.dumps({"name": name}))
    return token


def _pending_paths(token):
    if not re.fullmatch(r"[0-9a-f]{32}", token or ""):
        raise ReadError("This upload has expired. Please upload the file again.")
    xlsx = settings.UPLOAD_DIR / f"pending_{token}.xlsx"
    meta = settings.UPLOAD_DIR / f"pending_{token}.json"
    if not xlsx.exists():
        raise ReadError("This upload has expired. Please upload the file again.")
    name = json.loads(meta.read_text())["name"] if meta.exists() else xlsx.name
    return xlsx, meta, name


def preview(token):
    cfg = load_config()
    xlsx, _, name = _pending_paths(token)
    data = read_workbook(str(xlsx), cfg)
    period = detect_period(data)
    sheets = data["sheets"]
    info = {
        "token": token,
        "name": name,
        "period_found": bool(period),
        "start": (period or last_week())[0],
        "end": (period or last_week())[1],
        "outstanding_names": outstanding_centres(data),
        "completed_count": len({key(r["centre"]) for r in sheets.get("completed", {}).get("rows", [])}),
        "exception_rows": len(sheets.get("exception", {}).get("rows", [])),
        "sheets": {role: s["sheet"] for role, s in sheets.items()},
        "columns": {role: s["columns"] for role, s in sheets.items()},
        "warnings": data["warnings"],
    }
    info["existing"] = Period.objects.filter(report_type="callover", start=info["start"], end=info["end"]).first()
    return info


def _upsert_centre(cache, name, region="", sol="", area=""):
    k = key(name)
    centre = cache.get(k)
    if centre is None:
        centre, _ = Centre.objects.get_or_create(key=k, defaults={"name": name})
        cache[k] = centre
    changed = False
    for field, value in (("region", region), ("sol", sol), ("area", area)):
        if value and getattr(centre, field) != value:
            setattr(centre, field, value)
            changed = True
    if changed:
        centre.save()
    return centre


def _save_period(source_path, source_name, late, start, end, cfg):
    data = read_workbook(str(source_path), cfg)
    report = analyse(data, cfg, late=late, period=(start, end))
    start, end = report["period"]
    exc = report["exceptions"]

    with transaction.atomic():
        old = Period.objects.filter(report_type="callover", start=start, end=end).first()
        old_files = []
        if old:
            old_files = [old.deck_file, old.source_file]
            old.delete()
        period = Period.objects.create(
            report_type="callover", start=start, end=end,
            label=report["period_short"], label_long=report["period_text"],
            source_name=source_name, total=report["total"], compliant=len(report["completed"]),
            outstanding=len(report["outstanding"]), missed_days=report["total_days"],
            exceptions_total=exc["total"] if exc else None,
            exceptions_pending=exc["pending"] if exc and exc["has_status"] else None,
            narrative=report["narrative"], warnings=report["warnings"], late_centres=list(late),
        )
        cache = {}
        results = []
        for c in report["outstanding"]:
            centre = _upsert_centre(cache, c["name"], c["region"], c["sol"], c["area"])
            results.append(CentreResult(period=period, centre=centre, compliant=False, days_missed=c["days"],
                                        missed_dates=[d.isoformat() for d in sorted(c["dates"])],
                                        tier=c["tier"], region=c["region"] or centre.region))
        for c in report["completed"]:
            centre = _upsert_centre(cache, c["name"], c.get("region", ""))
            results.append(CentreResult(period=period, centre=centre, compliant=True, late=c["late"],
                                        region=c.get("region") or centre.region))
        CentreResult.objects.bulk_create(results)

        exc_sheet = data["sheets"].get("exception")
        if exc_sheet and exc_sheet["rows"]:
            cols = exc_sheet["columns"]
            words = [key(w) for w in cfg.get("pending_status_words", [])]
            items = []
            for r in exc_sheet["rows"]:
                n = r.get("exc_count")
                n = n if (n is not None and n > 0) else (0 if "exc_count" in cols and n == 0 else 1)
                status = r.get("status", "")
                pending = True if "status" not in cols else any(w and w in key(status) for w in words)
                centre = _upsert_centre(cache, r["centre"], r.get("region", ""), r.get("sol", ""))
                items.append(ExceptionItem(period=period, centre=centre, exc_type=r.get("exc_type", "")[:255],
                                           count=n, status=status[:80], pending=pending))
            ExceptionItem.objects.bulk_create(items)

        # Keep the source workbook (so the deck can be rebuilt) and build the deck.
        base = _safe(f"{cfg.get('report_title', 'Call-Over Attestation Report')} - {report['period_short']}")
        kept = settings.UPLOAD_DIR / f"{start:%Y-%m-%d}_{end:%Y-%m-%d}__{_safe(source_name)}"
        if os.path.abspath(source_path) != os.path.abspath(kept):
            shutil.copyfile(source_path, kept)
        deck = settings.REPORT_DIR / f"{base}.pptx"
        build_deck(report, cfg, str(deck), find_file(cfg.get("template_file", "")))
        period.deck_file = deck.name
        period.source_file = kept.name
        period.save(update_fields=["deck_file", "source_file"])

    for f in old_files:
        if f and f not in (period.deck_file, period.source_file):
            for folder in (settings.REPORT_DIR, settings.UPLOAD_DIR):
                try:
                    (folder / f).unlink()
                except (FileNotFoundError, IsADirectoryError):
                    pass
    return period


def commit(token, late, start, end):
    cfg = load_config()
    xlsx, meta, name = _pending_paths(token)
    period = _save_period(xlsx, name, late, start, end, cfg)
    for p in (xlsx, meta):
        try:
            p.unlink()
        except FileNotFoundError:
            pass
    return period


def rebuild(period):
    """Rebuild after a template or settings change, from the kept source workbook."""
    cfg = load_config()
    src = settings.UPLOAD_DIR / period.source_file
    if not period.source_file or not src.exists():
        raise ReadError("The original Excel file for this report is no longer saved. Upload it again instead.")
    tmp = settings.UPLOAD_DIR / f"rebuild_{uuid.uuid4().hex}.xlsx"
    shutil.copyfile(src, tmp)
    try:
        return _save_period(tmp, period.source_name, period.late_centres, period.start, period.end, cfg)
    finally:
        tmp.unlink(missing_ok=True)


def delete_period(period):
    files = [settings.REPORT_DIR / period.deck_file if period.deck_file else None,
             settings.UPLOAD_DIR / period.source_file if period.source_file else None]
    period.delete()
    for f in files:
        if f is not None:
            f.unlink(missing_ok=True)


def bulk_import(uploaded_files):
    """Import several past weeks at once (no late-submission changes). Returns [(name, period|None, error)]."""
    cfg = load_config()
    out = []
    for up in uploaded_files:
        try:
            token = stage_upload(up)
            xlsx, meta, name = _pending_paths(token)
            data = read_workbook(str(xlsx), cfg)
            found = detect_period(data)
            if not found:
                raise ReadError("No dates in this file, so its week couldn't be worked out. Upload it on its own instead.")
            period = commit(token, [], found[0], found[1])
            out.append((up.name, period, None))
        except ReadError as exc:
            out.append((up.name, None, str(exc)))
        except Exception as exc:  # keep going with the other files
            out.append((up.name, None, f"Unexpected problem: {exc}"))
    return out


# ====================================================================== Phase 3
from callover import register as reg  # noqa: E402
from callover.register_deck import build_register_deck  # noqa: E402

from .models import RegisterItem, RegisterReport  # noqa: E402


def _is_callover(path, cfg):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True)
    except Exception:
        raise ReadError("This isn't a readable Excel workbook. It may be damaged, password-protected or saved in another "
                        "format. Open it in Excel and use Save As > Excel Workbook (.xlsx).")
    names = [key(n) for n in wb.sheetnames]
    wb.close()
    words = cfg["sheet_keywords"]
    has = {role: any(any(key(w) and key(w) in n for w in words.get(role, [])) for n in names)
           for role in ("outstanding", "completed")}
    return has["outstanding"] and has["completed"], has["outstanding"] or has["completed"]


def classify(token):
    """('callover', []) or ('register', detections). Detections: [(score, type, sheet)], best first."""
    cfg = load_config()
    xlsx, _, name = _pending_paths(token)
    strong, weak = _is_callover(str(xlsx), cfg)
    if strong:
        return "callover", []
    found = reg.detect(str(xlsx))
    if weak and (not found or found[0][0] < 12):
        return "callover", found
    return "register", found


def register_preview(token, type_id=None):
    xlsx, _, name = _pending_paths(token)
    found = reg.detect(str(xlsx))
    types = reg.load_types()
    chosen = next((t for t in types if t["id"] == type_id), None) if type_id else None
    sheet = None
    if chosen is None and found:
        _, chosen, sheet = found[0]
    elif chosen is not None:
        sheet = next((sh for _, t, sh in found if t["id"] == chosen["id"]), None)
    info = {"token": token, "name": name, "types": types, "found": found, "type": chosen, "error": None}
    if chosen is None:
        info["error"] = "I couldn't tell which report this is. Pick the report type below."
        return info
    try:
        data = reg.read(str(xlsx), chosen, sheet)
    except ReadError as exc:
        info["error"] = str(exc)
        return info
    start, end, found_dates = reg.period_from(data["items"], name)
    info.update({"data": data, "sheet": data["sheet"], "columns": data["columns"], "records": len(data["items"]),
                 "start": start, "end": end, "period_found": found_dates,
                 "existing": RegisterReport.objects.filter(report_type=chosen["id"], start=start, end=end).first(),
                 "sample_rows": [{"who": i.get("centre") or i.get("ref") or "—", "category": i.get("category") or "—",
                                  "status": i.get("status") or "—",
                                  "value": (f"{i['amount']:,.2f} {i.get('currency', '')}".strip() if i.get("amount") is not None
                                            else f"{i.get('count', 1) or 0:g}")} for i in data["items"][:6]]})
    return info


def _save_register(source_path, source_name, rtype, start, end, cfg):
    data = reg.read(str(source_path), rtype)
    s = reg.analyse(data, rtype, start, end)
    items = data["items"]
    with transaction.atomic():
        old = RegisterReport.objects.filter(report_type=rtype["id"], start=start, end=end).first()
        old_files = [old.deck_file, old.source_file] if old else []
        if old:
            old.delete()
        summary = {k: v for k, v in s.items() if k not in ("narrative",)}
        rr = RegisterReport.objects.create(
            report_type=rtype["id"], type_name=rtype["name"], start=start, end=end,
            label=s["period_short"], label_long=s["period_text"], source_name=source_name,
            summary=summary, narrative=s["narrative"], columns=data["columns"])
        cache = {}
        objs = []
        for it in items:
            centre = _upsert_centre(cache, it["centre"], it.get("region", "")) if it.get("centre") else None
            objs.append(RegisterItem(
                report=rr, centre=centre, centre_name=it.get("centre", "")[:200], region=it.get("region", "")[:120],
                category=it.get("category", "")[:255], severity=it.get("severity", "")[:60], status=it.get("status", "")[:80],
                is_open=it.get("is_open"), count=1 if rtype.get("count_rows") else (it.get("count", 1) or 0),
                amount=it.get("amount"), currency=(it.get("currency") or "")[:10], item_date=it.get("date"),
                age_days=it.get("age"), ref=it.get("ref", "")[:200]))
        RegisterItem.objects.bulk_create(objs, batch_size=500)
        base = _safe(f"{rtype.get('title', rtype['name'])} - {s['period_short']}")
        kept = settings.UPLOAD_DIR / f"{rtype['id']}_{start:%Y-%m-%d}_{end:%Y-%m-%d}__{_safe(source_name)}"
        if os.path.abspath(source_path) != os.path.abspath(kept):
            shutil.copyfile(source_path, kept)
        deck = settings.REPORT_DIR / f"{base}.pptx"
        build_register_deck(rtype, s, items, cfg, str(deck), find_file(cfg.get("template_file", "")), source_name)
        rr.deck_file, rr.source_file = deck.name, kept.name
        rr.save(update_fields=["deck_file", "source_file"])
    for f in old_files:
        if f and f not in (rr.deck_file, rr.source_file):
            for folder in (settings.REPORT_DIR, settings.UPLOAD_DIR):
                (folder / f).unlink(missing_ok=True)
    return rr


def register_commit(token, type_id, start, end):
    cfg = load_config()
    rtype = reg.type_by_id(type_id)
    if not rtype:
        raise ReadError("Unknown report type.")
    xlsx, meta, name = _pending_paths(token)
    rr = _save_register(xlsx, name, rtype, start, end, cfg)
    for p in (xlsx, meta):
        p.unlink(missing_ok=True)
    return rr


def register_rebuild(rr):
    cfg = load_config()
    rtype = reg.type_by_id(rr.report_type)
    src = settings.UPLOAD_DIR / rr.source_file
    if not rtype or not rr.source_file or not src.exists():
        raise ReadError("The original Excel file for this report is no longer saved. Upload it again instead.")
    tmp = settings.UPLOAD_DIR / f"rebuild_{uuid.uuid4().hex}.xlsx"
    shutil.copyfile(src, tmp)
    try:
        return _save_register(tmp, rr.source_name, rtype, rr.start, rr.end, cfg)
    finally:
        tmp.unlink(missing_ok=True)


def register_delete(rr):
    files = [settings.REPORT_DIR / rr.deck_file if rr.deck_file else None,
             settings.UPLOAD_DIR / rr.source_file if rr.source_file else None]
    rr.delete()
    for f in files:
        if f is not None:
            f.unlink(missing_ok=True)


def bulk_import_any(uploaded_files):
    """Several files at once: each is classified and saved with the dates found inside it.
    Returns [(file name, kind, object|None, error)]."""
    cfg = load_config()
    out = []
    for up in uploaded_files:
        try:
            token = stage_upload(up)
            kind, found = classify(token)
            xlsx, meta, name = _pending_paths(token)
            if kind == "callover":
                data = read_workbook(str(xlsx), cfg)
                period = detect_period(data)
                if not period:
                    raise ReadError("No dates in this call-over file. Upload it on its own to set the week.")
                out.append((up.name, "callover", commit(token, [], period[0], period[1]), None))
            else:
                if not found:
                    raise ReadError("Couldn't tell which report this is. Upload it on its own to pick the type.")
                _, rtype, sheet = found[0]
                data = reg.read(str(xlsx), rtype, sheet)
                start, end, ok = reg.period_from(data["items"], name)
                if not ok:
                    raise ReadError("No dates in this file. Upload it on its own to set the period.")
                rr = _save_register(xlsx, name, rtype, start, end, cfg)
                for p in (xlsx, meta):
                    p.unlink(missing_ok=True)
                out.append((up.name, rtype["name"], rr, None))
        except ReadError as exc:
            out.append((up.name, "", None, str(exc)))
        except Exception as exc:
            out.append((up.name, "", None, f"Unexpected problem: {exc}"))
    return out
