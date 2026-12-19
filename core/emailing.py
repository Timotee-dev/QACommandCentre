"""Email drafts as .eml files. Outlook opens them as a new, editable draft (X-Unsent: 1),
so nothing is ever sent automatically. She reviews and clicks Send herself."""
import html
import mimetypes
import os
import re
from email.message import EmailMessage
from email.policy import SMTP

RED, MAROON, INK, MUTED, LINE = "#C0272D", "#7A1418", "#2F2F2F", "#6B6B6B", "#E3E3E3"
FONT = "'Century Gothic', 'Segoe UI', Arial, sans-serif"


def split_emails(text):
    return [e.strip() for e in re.split(r"[;,\n]+", text or "") if e.strip()]


def join_emails(*groups):
    seen, out = set(), []
    for g in groups:
        for e in split_emails(g) if isinstance(g, str) else (g or []):
            if e.lower() not in seen:
                seen.add(e.lower())
                out.append(e)
    return "; ".join(out)


def esc(value):
    return html.escape("" if value is None else str(value))


def table_html(headers, rows, aligns=None, cell_styles=None):
    """Inline-styled table that survives Outlook. cell_styles: fn(row_index, col_index, value) -> css."""
    aligns = aligns or ["left"] * len(headers)
    th = "".join(f'<th style="background:{RED};color:#fff;padding:7px 10px;text-align:{a};font-size:12px;'
                 f'font-family:{FONT};border:1px solid {RED}">{esc(h)}</th>' for h, a in zip(headers, aligns))
    body = []
    for i, row in enumerate(rows):
        bg = "#FFFFFF" if i % 2 == 0 else "#F7F7F7"
        tds = []
        for j, (v, a) in enumerate(zip(row, aligns)):
            extra = cell_styles(i, j, v) if cell_styles else ""
            tds.append(f'<td style="padding:6px 10px;text-align:{a};font-size:12px;font-family:{FONT};'
                       f'border:1px solid {LINE};background:{bg};color:{INK};{extra}">{esc(v)}</td>')
        body.append("<tr>" + "".join(tds) + "</tr>")
    return (f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin:8px 0 16px">'
            f"<tr>{th}</tr>{''.join(body)}</table>")


def wrap_html(inner):
    return (f'<div style="font-family:{FONT};font-size:13px;color:{INK};line-height:1.5;max-width:760px">'
            f"{inner}</div>")


def paragraph(text, style=""):
    return "".join(f'<p style="margin:0 0 10px;{style}">{esc(line)}</p>' for line in str(text).split("\n") if line.strip())


def make_eml(to, cc, subject, html_body, text_body, attachments=()):
    msg = EmailMessage(policy=SMTP)
    to_list, cc_list = split_emails(to), split_emails(cc)
    if to_list:
        msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    msg["Subject"] = subject
    msg["X-Unsent"] = "1"  # Outlook: open as an unsent draft
    msg.set_content(text_body or "")
    msg.add_alternative(html_body, subtype="html")
    for path in attachments:
        if not path or not os.path.exists(path):
            continue
        ctype, _ = mimetypes.guess_type(path)
        maintype, subtype = (ctype or "application/octet-stream").split("/", 1)
        with open(path, "rb") as fh:
            msg.add_attachment(fh.read(), maintype=maintype, subtype=subtype, filename=os.path.basename(path))
    return msg.as_bytes()
