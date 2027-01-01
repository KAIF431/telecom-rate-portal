"""
Auto-Email & Daily 8:00 PM IST Summary Manager for Telecom Rate Portal (0 cost Gmail SMTP).
- Reads non-secret config (sender, editable recipients/CC, toggles) from templates/email_config.json.
- Reads SMTP App Password strictly from st.secrets or environment (SMTP_PASSWORD / EMAIL_APP_PASSWORD).
- Sends 1 email per processed & downloaded deck (attaching both .xlsx and .csv) with strict deck_id dedup.
- Records daily download counts in templates/daily_download_log.json for the 8:00 PM IST summary.
"""

import datetime
import hashlib
import html as _html
import json
import os
import re
import smtplib
import tempfile
import threading
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

APP_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(APP_DIR, "templates")
EMAIL_CONFIG_JSON = os.path.join(TEMPLATES_DIR, "email_config.json")
DAILY_LOG_JSON = os.path.join(TEMPLATES_DIR, "daily_download_log.json")
_DEFAULT_EMAIL_CONFIG_JSON = EMAIL_CONFIG_JSON
_DEFAULT_DAILY_LOG_JSON = DAILY_LOG_JSON
# Durable copy kept OUTSIDE the git checkout, so a deploy / git pull of main can never
# put the receiver email(s) back to the default.
EMAIL_CONFIG_BACKUP_JSON = os.path.join(os.path.expanduser("~"), ".telecom_hub", "email_config.json")

DEFAULT_SENDER_EMAIL = "telecomhub431@gmail.com"
DEFAULT_RECEIVER_EMAILS = ["rates@mycountrymobile.com"]
DEFAULT_DAILY_SUMMARY_TIME_IST = "20:00"
MAX_TOTAL_ATTACH_BYTES = 22 * 1024 * 1024  # raw-size guide only; the real check below uses the encoded size
# Gmail rejects messages over 25 MB as sent on the wire; base64 makes attachments ~37% bigger,
# so the check is on the encoded size with a small buffer for headers and the HTML body.
MAX_ENCODED_ATTACH_BYTES = 24 * 1024 * 1024
FORBIDDEN_CONFIG_KEYS = frozenset({"password", "app_password", "smtp_password", "secret", "token", "totp_secret"})

_LOCK = threading.RLock()
_SENT_MEMORY_IDS = set()
_IN_FLIGHT_DECK_IDS = set()  # decks whose email is being sent right now (claimed under _LOCK)
_JSON_READ_CACHE = {}         # path -> (mtime_ns, size, parsed_dict)
_LAST_EMAIL_ATTEMPT = {}      # {"status", "detail", "at_ist", "deck", "portal", "recipients"}


def resolve_deck_xl_name(item: dict, default: str = "Rate_Sheet.xlsx") -> str:
    """Excel file name of a processed deck. Vendor/Customer use 'filename', Billing uses 'xl_filename'."""
    if not isinstance(item, dict):
        return default
    for k in ("filename", "xl_filename", "xl_name"):
        v = str(item.get(k) or "").strip()
        if v:
            return v
    return default


def resolve_deck_csv_name(item: dict) -> str:
    if not isinstance(item, dict):
        return ""
    for k in ("csv_filename", "csv_name"):
        v = str(item.get(k) or "").strip()
        if v:
            return v
    return ""


def encoded_attachment_size(n_bytes: int) -> int:
    """Size of an attachment after base64 encoding with 76-char lines (as sent by email)."""
    b64 = 4 * ((int(n_bytes) + 2) // 3)
    return b64 + 2 * (b64 // 76 + 1)


def ist_now() -> datetime.datetime:
    """Returns current Asia/Kolkata (UTC+05:30) naive datetime."""
    return datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)


def _atomic_write_json(path: str, data: dict) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=os.path.dirname(path), prefix=".tmp_em_")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
            f.flush()
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(tmp, path)
        _JSON_READ_CACHE.pop(os.path.abspath(path), None)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise


def _read_json(path: str, default: dict) -> dict:
    try:
        ap = os.path.abspath(path)
        st_res = os.stat(ap)
        sig = (st_res.st_mtime_ns, st_res.st_size)
        with _LOCK:
            cached = _JSON_READ_CACHE.get(ap)
            if cached and cached[0] == sig:
                return dict(cached[1])
        with open(ap, "r", encoding="utf-8") as f:
            obj = json.load(f)
        if isinstance(obj, dict):
            with _LOCK:
                if len(_JSON_READ_CACHE) > 16:
                    _JSON_READ_CACHE.clear()
                _JSON_READ_CACHE[ap] = (sig, obj)
            return dict(obj)
    except Exception:
        pass
    return dict(default)


def parse_email_list(val) -> list:
    if isinstance(val, (list, tuple)):
        items = [str(x).strip() for x in val]
    else:
        items = re.split(r"[,;\n]+", str(val or ""))
    out = []
    seen = set()
    for raw in items:
        s = raw.strip()
        if s and "@" in s and s.lower() not in seen:
            seen.add(s.lower())
            out.append(s)
    return out


def get_secret_value(name: str, default: str = "") -> str:
    v = os.environ.get(name, "")
    if not v:
        try:
            import streamlit as st
            v = str(st.secrets.get(name, "") or "")
        except Exception:
            v = ""
    v = str(v or "").strip()
    return v if v else default


def smtp_password_configured() -> bool:
    for k in ("SMTP_PASSWORD", "EMAIL_APP_PASSWORD", "GMAIL_APP_PASSWORD"):
        if get_secret_value(k):
            return True
    return False


def _get_smtp_password() -> str:
    for k in ("SMTP_PASSWORD", "EMAIL_APP_PASSWORD", "GMAIL_APP_PASSWORD"):
        val = get_secret_value(k)
        if val:
            return val
    return ""


def normalize_time_hhmm(val, default: str = DEFAULT_DAILY_SUMMARY_TIME_IST) -> str:
    if isinstance(val, datetime.time):
        return f"{val.hour:02d}:{val.minute:02d}"
    s = str(val or "").strip()
    m12 = re.match(r"^(\d{1,2}):(\d{2})\s*(AM|PM)(?:\s*IST)?$", s, flags=re.IGNORECASE)
    if m12:
        hh, mm, ap = int(m12.group(1)), int(m12.group(2)), m12.group(3).upper()
        if 1 <= hh <= 12 and 0 <= mm <= 59:
            if ap == "AM":
                hh = 0 if hh == 12 else hh
            else:
                hh = 12 if hh == 12 else hh + 12
            return f"{hh:02d}:{mm:02d}"
    m24 = re.match(r"^(\d{1,2}):(\d{2})$", s)
    if m24:
        hh, mm = int(m24.group(1)), int(m24.group(2))
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return f"{hh:02d}:{mm:02d}"
    return default


def format_time_12h_ist(hhmm: str) -> str:
    norm = normalize_time_hhmm(hhmm)
    hh, mm = map(int, norm.split(":"))
    return f"{datetime.time(hh, mm).strftime('%I:%M %p')} IST"


def _backup_in_use() -> bool:
    return bool(EMAIL_CONFIG_BACKUP_JSON) and os.path.abspath(EMAIL_CONFIG_JSON) == os.path.abspath(_DEFAULT_EMAIL_CONFIG_JSON)


def load_email_config() -> dict:
    with _LOCK:
        raw = _read_json(EMAIL_CONFIG_JSON, {})
        if _backup_in_use():
            bk = _read_json(EMAIL_CONFIG_BACKUP_JSON, {})
            # Newest saved settings win (updated_at is 'YYYY-MM-DD HH:MM:SS IST', so text order = time order)
            if bk.get("recipients") and str(bk.get("updated_at") or "") > str(raw.get("updated_at") or ""):
                raw = bk
        sender = str(raw.get("sender_email") or get_secret_value("SMTP_USER", DEFAULT_SENDER_EMAIL)).strip()
        if not sender or "@" not in sender:
            sender = DEFAULT_SENDER_EMAIL
        recips = parse_email_list(raw.get("recipients")) or list(DEFAULT_RECEIVER_EMAILS)
        cc_list = parse_email_list(raw.get("cc"))
        sum_time = normalize_time_hhmm(raw.get("daily_summary_time_ist"), DEFAULT_DAILY_SUMMARY_TIME_IST)
        return {
            "sender_email": sender,
            "recipients": recips,
            "cc": cc_list,
            "auto_email_on_download": bool(raw.get("auto_email_on_download", True)),
            "daily_summary_enabled": bool(raw.get("daily_summary_enabled", True)),
            "daily_summary_time_ist": sum_time,
            "updated_by": str(raw.get("updated_by") or "system"),
            "updated_at": str(raw.get("updated_at") or ""),
        }


def save_email_config(sender_email: str, recipients_raw, cc_raw="", auto_on_dl=True, daily_enabled=True, daily_summary_time_ist=DEFAULT_DAILY_SUMMARY_TIME_IST, updated_by="admin") -> dict:
    recips = parse_email_list(recipients_raw)
    if not recips:
        raise ValueError("At least 1 valid Receiver Email address is required.")
    sender = str(sender_email or DEFAULT_SENDER_EMAIL).strip()
    if "@" not in sender:
        raise ValueError("Please enter a valid Sender Email address.")
    sum_time = normalize_time_hhmm(daily_summary_time_ist, DEFAULT_DAILY_SUMMARY_TIME_IST)
    cfg = {
        "sender_email": sender,
        "recipients": recips,
        "cc": parse_email_list(cc_raw),
        "auto_email_on_download": bool(auto_on_dl),
        "daily_summary_enabled": bool(daily_enabled),
        "daily_summary_time_ist": sum_time,
        "updated_by": str(updated_by or "admin"),
        "updated_at": ist_now().strftime("%Y-%m-%d %H:%M:%S IST"),
    }
    with _LOCK:
        _atomic_write_json(EMAIL_CONFIG_JSON, cfg)
        if _backup_in_use():
            try:
                _atomic_write_json(EMAIL_CONFIG_BACKUP_JSON, cfg)
            except Exception:
                pass
    return cfg


def ensure_email_files_exist() -> None:
    with _LOCK:
        if not os.path.exists(EMAIL_CONFIG_JSON):
            _atomic_write_json(EMAIL_CONFIG_JSON, {
                "sender_email": DEFAULT_SENDER_EMAIL,
                "recipients": list(DEFAULT_RECEIVER_EMAILS),
                "cc": [],
                "auto_email_on_download": True,
                "daily_summary_enabled": True,
                "daily_summary_time_ist": DEFAULT_DAILY_SUMMARY_TIME_IST,
                "updated_by": "system",
                "updated_at": ist_now().strftime("%Y-%m-%d %H:%M:%S IST"),
            })
        if not os.path.exists(DAILY_LOG_JSON):
            _atomic_write_json(DAILY_LOG_JSON, {
                "events": [],
                "sent_deck_ids": [],
                "last_summary_sent_date": "",
            })


def compute_deck_id(portal: str, xl_filename: str, xl_bytes: bytes = None, csv_bytes: bytes = None) -> str:
    h = hashlib.sha256()
    h.update(str(portal or "").strip().lower().encode("utf-8"))
    h.update(b"|")
    h.update(str(xl_filename or "").strip().encode("utf-8"))
    h.update(b"|")
    if xl_bytes:
        h.update(str(len(xl_bytes)).encode("ascii"))
        h.update(hashlib.sha256(xl_bytes[:65536] + xl_bytes[-65536:]).digest())
    elif csv_bytes:
        h.update(str(len(csv_bytes)).encode("ascii"))
        h.update(hashlib.sha256(csv_bytes[:65536]).digest())
    return h.hexdigest()[:20]


def is_deck_emailed(deck_id: str) -> bool:
    if not deck_id:
        return False
    if deck_id in _SENT_MEMORY_IDS:
        return True
    log = _read_json(DAILY_LOG_JSON, {})
    return deck_id in (log.get("sent_deck_ids") or [])


def build_deck_email_subject(xl_filename: str, ts_ist: datetime.datetime = None) -> str:
    ts = ts_ist or ist_now()
    stem = re.sub(r"\.(xlsx|xls|csv)$", "", str(xl_filename or "Rate_Sheet").strip(), flags=re.IGNORECASE).strip()
    return f"{stem}, {ts.strftime('%d-%b-%Y %I:%M %p IST')}"


def _esc(v) -> str:
    return _html.escape(str(v if v is not None else ""))


def _kv_row(label: str, value: str) -> str:
    return (
        f"<tr>"
        f"<td style='padding:7px 12px;border:1px solid #CBD5E1;background:#F8FAFC;font-weight:600;color:#334155;width:36%;'>{_esc(label)}</td>"
        f"<td style='padding:7px 12px;border:1px solid #CBD5E1;color:#0F172A;'>{_esc(value)}</td>"
        f"</tr>"
    )


def build_deck_email_html(portal: str, item: dict, actor_name: str, ts_ist: datetime.datetime = None) -> str:
    ts = ts_ist or ist_now()
    p_low = str(portal or "vendor").strip().lower()
    portal_label = {"vendor": "Vendor Portal", "customer": "Customer Portal", "billing": "Billing Portal"}.get(p_low, p_low.title())
    xl_name = resolve_deck_xl_name(item)
    csv_name = resolve_deck_csv_name(item)
    rows = [
        _kv_row("File Name", xl_name),
        _kv_row("Portal", portal_label),
        _kv_row("Processed By", actor_name or "Team"),
        _kv_row("Date & Time (IST)", ts.strftime("%d-%b-%Y %I:%M %p IST")),
    ]
    if csv_name:
        rows.append(_kv_row("CSV File", csv_name))

    extra_html = ""
    if p_low == "vendor":
        st_d = item.get("stats") or {}
        rows.append(_kv_row("Vendor Input Rows", f"{int(st_d.get('initial_rows', 0) or 0):,}"))
        rows.append(_kv_row("Clean Output Rows", f"{int(st_d.get('final_clean_rows', item.get('rows_count', 0)) or 0):,}"))
        rows.append(_kv_row("Blocked Codes (QC)", f"{int(st_d.get('qc_excluded', 0) or 0):,}"))
        rows.append(_kv_row("NANP (+1) Excluded", f"{int(st_d.get('nanp_excluded', 0) or 0):,}"))
        rows.append(_kv_row("Rates Set to -1", f"{int(st_d.get('rates_minus1_count', 0) or 0):,}"))
        rows.append(_kv_row("Duplicates Removed", f"{int(st_d.get('dedup_excluded', 0) or 0):,}"))
        if item.get("effective_date_display"):
            rows.append(_kv_row("Effective Date", item.get("effective_date_display")))
        if st_d.get("billing_mode"):
            rows.append(_kv_row("Billing Mode", st_d.get("billing_mode")))
    elif p_low == "customer":
        st_d = item.get("stats") or {}
        rows.append(_kv_row("Clean Output Rows", f"{int(st_d.get('clean_rows', st_d.get('final_clean_rows', 0)) or 0):,}"))
        rows.append(_kv_row("NANP (+1) Excluded", f"{int(st_d.get('nanp_excluded_count', st_d.get('nanp_excluded', 0)) or 0):,}"))
        rows.append(_kv_row("Rows Updated", f"{int(st_d.get('total_rows_updated', 0) or 0):,}"))
        if st_d.get("total_new_rows_added"):
            rows.append(_kv_row("New Rows Imported", f"{int(st_d.get('total_new_rows_added', 0) or 0):,}"))
        if item.get("effective_date"):
            rows.append(_kv_row("Effective Date", item.get("effective_date")))
        changes = list(item.get("change_summary") or []) + [
            {
                "destination": a.get("destination"),
                "scope": a.get("scope", "All"),
                "old_rate": "Imported (" + str(a.get("source", "Master")) + ")",
                "new_rate": a.get("new_rate", ""),
                "rows_updated": a.get("rows_added", 0),
                "pulse": a.get("pulse", ""),
            }
            for a in (item.get("added_from_master_summary") or [])
        ]
        if changes:
            c_rows = []
            for ch in changes[:50]:
                c_rows.append(
                    "<tr>"
                    f"<td style='padding:6px 10px;border:1px solid #CBD5E1;'>{_esc(ch.get('destination', ''))}</td>"
                    f"<td style='padding:6px 10px;border:1px solid #CBD5E1;'>{_esc(ch.get('scope', 'All'))}</td>"
                    f"<td style='padding:6px 10px;border:1px solid #CBD5E1;'>{_esc(ch.get('old_rate', '-'))}</td>"
                    f"<td style='padding:6px 10px;border:1px solid #CBD5E1;font-weight:700;color:#0E7490;'>{_esc(ch.get('new_rate', ''))}</td>"
                    f"<td style='padding:6px 10px;border:1px solid #CBD5E1;'>{_esc(ch.get('pulse', ''))}</td>"
                    f"<td style='padding:6px 10px;border:1px solid #CBD5E1;text-align:right;'>{int(ch.get('rows_updated', 0) or 0):,}</td>"
                    "</tr>"
                )
            extra_html = (
                "<p style='margin:16px 0 6px 0;font-weight:700;color:#0C4A6E;'>Destination Rate Changes:</p>"
                "<table style='border-collapse:collapse;width:100%;max-width:720px;font-size:13px;'>"
                "<thead><tr style='background:#0E7490;color:#FFFFFF;'>"
                "<th style='padding:7px 10px;text-align:left;border:1px solid #0E7490;'>Destination</th>"
                "<th style='padding:7px 10px;text-align:left;border:1px solid #0E7490;'>Scope</th>"
                "<th style='padding:7px 10px;text-align:left;border:1px solid #0E7490;'>Old Rate</th>"
                "<th style='padding:7px 10px;text-align:left;border:1px solid #0E7490;'>New Rate</th>"
                "<th style='padding:7px 10px;text-align:left;border:1px solid #0E7490;'>Billing</th>"
                "<th style='padding:7px 10px;text-align:right;border:1px solid #0E7490;'>Rows</th>"
                "</tr></thead>"
                f"<tbody>{''.join(c_rows)}</tbody></table>"
            )
    elif p_low == "billing":
        rows.append(_kv_row("Source Sheet", item.get("source_name") or ""))
        rows.append(_kv_row("Total Clean Rows", f"{int(item.get('total_rows', 0) or 0):,}"))
        rows.append(_kv_row("Billing Rows Changed", f"{int(item.get('changed_count', 0) or 0):,}"))
        rows.append(_kv_row("Protected Countries Skipped", f"{int(item.get('protected_count', 0) or 0):,}"))
        rows.append(_kv_row("Effective Date", item.get("date_applied_label") or "Kept"))
        s_map = item.get("summary_map") or []
        if s_map:
            rows.append(_kv_row("Billing Transitions", " | ".join([f"{k}: {v:,}" for k, v in s_map])))

    return (
        "<div style='font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#0F172A;line-height:1.5;'>"
        "<p style='margin:0 0 12px 0;'>Hello Team,</p>"
        "<p style='margin:0 0 12px 0;'>Please find attached the standardized Excel and CSV rate sheets. Summary below:</p>"
        "<table style='border-collapse:collapse;width:100%;max-width:720px;font-size:13px;'>"
        f"{''.join(rows)}"
        "</table>"
        f"{extra_html}"
        "<p style='margin:16px 0 0 0;color:#64748B;font-size:12px;'>Sent automatically from Telecom Hub Rate Portal.</p>"
        "</div>"
    )


def send_html_email(subject: str, html_body: str, attachments: list = None, cfg: dict = None, smtp_password: str = "") -> tuple:
    cfg = cfg or load_email_config()
    pw = str(smtp_password or "").strip() or _get_smtp_password()
    if not pw:
        return False, "SMTP_PASSWORD missing in Streamlit Secrets / Environment."
    sender = cfg.get("sender_email") or DEFAULT_SENDER_EMAIL
    to_list = parse_email_list(cfg.get("recipients"))
    cc_list = parse_email_list(cfg.get("cc"))
    if not to_list:
        return False, "No valid recipient email configured."

    msg = MIMEMultipart()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    # Pick attachments by their size AFTER base64 encoding (what Gmail actually counts)
    to_attach = []
    skipped_large = []
    total_enc = encoded_attachment_size(len(html_body.encode("utf-8")))
    for att_name, att_bytes in (attachments or []):
        if not att_name or not att_bytes:
            continue
        enc_len = encoded_attachment_size(len(att_bytes))
        if total_enc + enc_len > MAX_ENCODED_ATTACH_BYTES:
            skipped_large.append(f"{os.path.basename(att_name)} ({len(att_bytes)/(1024*1024):.1f} MB)")
            continue
        to_attach.append((att_name, att_bytes))
        total_enc += enc_len

    if skipped_large:
        html_body = html_body + (
            "<p style='margin:12px 0 0 0;padding:8px 12px;border:1px solid #FCD34D;background:#FFFBEB;color:#92400E;"
            "font-family:Arial,Helvetica,sans-serif;font-size:13px;'>"
            "Note: these files were too large to attach (Gmail 25 MB limit) and are NOT included in this email: "
            f"{_esc(', '.join(skipped_large))}. Please download them from the portal.</p>"
        )
    msg.attach(MIMEText(html_body, "html", "utf-8"))
    for att_name, att_bytes in to_attach:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(att_bytes)
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(att_name)}"')
        msg.attach(part)

    all_rcpts = list(dict.fromkeys(to_list + cc_list))
    host = get_secret_value("SMTP_HOST", "smtp.gmail.com")
    raw_msg = msg.as_string()
    note = f"Sent to {', '.join(to_list)}"
    if skipped_large:
        note += f" (NOT attached, over the 25 MB email limit: {', '.join(skipped_large)})"
    last_err = None
    for mode, port in (("ssl", 465), ("starttls", 587)):
        delivered = False
        try:
            if mode == "ssl":
                with smtplib.SMTP_SSL(host, port, timeout=15) as srv:
                    srv.login(sender, pw)
                    srv.sendmail(sender, all_rcpts, raw_msg)
                    delivered = True
            else:
                with smtplib.SMTP(host, port, timeout=15) as srv:
                    srv.starttls()
                    srv.login(sender, pw)
                    srv.sendmail(sender, all_rcpts, raw_msg)
                    delivered = True
            return True, note
        except Exception as ex:
            if delivered:
                # sendmail() already succeeded; only closing the connection failed. Never send twice.
                return True, note
            last_err = str(ex)
    return False, f"SMTP send failed: {last_err}"


def record_download_event(
    portal: str,
    filename: str,
    actor_username: str,
    actor_name: str,
    deck_id: str,
    ts_ist: datetime.datetime = None,
    mark_sent: bool = True,
    email_status: str = "",
    email_error: str = "",
    email_recipients: str = "",
) -> bool:
    """
    Logs one download per deck for the daily summary (even when Auto-Email is off or SMTP fails).
    mark_sent=True also records the deck as emailed. Returns True when the log file changed.
    """
    ts = ts_ist or ist_now()
    eff_status = str(email_status or ("sent" if mark_sent else "")).strip().lower()
    eff_err = str(email_error or "").strip()[:240]
    eff_rcpt = str(email_recipients or "").strip()[:160]
    with _LOCK:
        log = _read_json(DAILY_LOG_JSON, {"events": [], "sent_deck_ids": [], "last_summary_sent_date": ""})
        sent_ids = list(log.get("sent_deck_ids") or [])
        events = [dict(e) for e in (log.get("events") or []) if isinstance(e, dict)]
        existing_ev = next((ev for ev in events if ev.get("deck_id") == deck_id), None)
        need_sent = bool(mark_sent and deck_id and deck_id not in sent_ids)
        status_changed = bool(
            existing_ev is not None and eff_status and (
                existing_ev.get("email_status") != eff_status
                or (eff_err and existing_ev.get("email_error") != eff_err)
            )
        )
        if existing_ev is not None and not need_sent and not status_changed:
            return False
        if need_sent:
            sent_ids.append(deck_id)
        if len(sent_ids) > 500:
            sent_ids = sent_ids[-500:]
        if existing_ev is None:
            new_ev = {
                "deck_id": deck_id,
                "date_ist": ts.strftime("%Y-%m-%d"),
                "time_ist": ts.strftime("%H:%M:%S"),
                "username": str(actor_username or "").strip().lower(),
                "display_name": str(actor_name or actor_username or "").strip(),
                "portal": str(portal or "vendor").strip().lower(),
                "filename": str(filename or "").strip(),
            }
            if eff_status:
                new_ev["email_status"] = eff_status
            if eff_err:
                new_ev["email_error"] = eff_err
            if eff_rcpt:
                new_ev["email_recipients"] = eff_rcpt
            events.append(new_ev)
        elif status_changed:
            existing_ev["email_status"] = eff_status
            if eff_err:
                existing_ev["email_error"] = eff_err
            else:
                existing_ev.pop("email_error", None)
            if eff_rcpt:
                existing_ev["email_recipients"] = eff_rcpt
        # Retain last 45 days cleanly
        cutoff = (ts - datetime.timedelta(days=45)).strftime("%Y-%m-%d")
        events = [ev for ev in events if str(ev.get("date_ist", "")) >= cutoff]
        log["events"] = events
        log["sent_deck_ids"] = sent_ids
        _atomic_write_json(DAILY_LOG_JSON, log)
        return True


def _set_last_email_attempt(status: str, detail: str, deck: str = "", portal: str = "", recipients: str = "") -> None:
    with _LOCK:
        _LAST_EMAIL_ATTEMPT.clear()
        _LAST_EMAIL_ATTEMPT.update({
            "status": str(status or ""),
            "detail": str(detail or "")[:240],
            "at_ist": ist_now().strftime("%Y-%m-%d %I:%M:%S %p IST"),
            "deck": str(deck or ""),
            "portal": str(portal or ""),
            "recipients": str(recipients or ""),
        })


def get_recent_audit_events(limit: int = 1000, days: int = 7, today_ist: datetime.date = None, min_date_ist: str = "2027-01-01") -> list:
    """Returns newest download + email audit events from the rolling 7-day window (floored at min_date_ist)."""
    today_d = today_ist or ist_now().date()
    rolling_start = (today_d - datetime.timedelta(days=max(0, int(days)))).strftime("%Y-%m-%d")
    start_str = max(rolling_start, str(min_date_ist or "").strip())
    end_str = today_d.strftime("%Y-%m-%d")

    log = _read_json(DAILY_LOG_JSON, {"events": [], "sent_deck_ids": []})
    events = [
        ev for ev in (log.get("events") or [])
        if isinstance(ev, dict) and start_str <= str(ev.get("date_ist") or "")[:10] <= end_str
    ]
    sent_set = set(log.get("sent_deck_ids") or []) | set(_SENT_MEMORY_IDS)
    out = []
    for ev in reversed(events[-max(1, int(limit)):]):
        did = ev.get("deck_id", "")
        raw_st = str(ev.get("email_status") or "").strip().lower()
        if did in sent_set or raw_st == "sent":
            st_lbl = "Sent"
        elif raw_st == "missing_password":
            st_lbl = "Failed (No SMTP Secret)"
        elif raw_st == "disabled":
            st_lbl = "Skipped (Disabled)"
        elif raw_st == "error":
            st_lbl = "Failed (SMTP Error)"
        else:
            st_lbl = "Not Sent"
        out.append({
            "Date": ev.get("date_ist", ""),
            "Time (IST)": ev.get("time_ist", ""),
            "User": ev.get("display_name") or ev.get("username") or "",
            "Portal": str(ev.get("portal") or "").title(),
            "Deck File": ev.get("filename", ""),
            "Email Status": st_lbl,
            "Recipients": ev.get("email_recipients", ""),
            "Note / Error": ev.get("email_error", ""),
            "deck_id": did,
        })
    return out


def get_email_health_summary() -> dict:
    """Compact live Auto-Email + Daily Summary diagnostic snapshot for Super Admin."""
    cfg = load_email_config()
    log = _read_json(DAILY_LOG_JSON, {"events": [], "sent_deck_ids": [], "last_summary_sent_date": ""})
    today = ist_now().strftime("%Y-%m-%d")
    sent_set = set(log.get("sent_deck_ids") or []) | set(_SENT_MEMORY_IDS)
    today_evs = [ev for ev in (log.get("events") or []) if isinstance(ev, dict) and ev.get("date_ist") == today]
    sent_today = sum(1 for ev in today_evs if ev.get("deck_id") in sent_set or ev.get("email_status") == "sent")
    failed_today = len(today_evs) - sent_today
    with _LOCK:
        last_att = dict(_LAST_EMAIL_ATTEMPT)
    return {
        "smtp_configured": smtp_password_configured(),
        "recipients": cfg.get("recipients") or [],
        "auto_email_on_download": bool(cfg.get("auto_email_on_download", True)),
        "daily_summary_enabled": bool(cfg.get("daily_summary_enabled", True)),
        "daily_summary_time_ist": cfg.get("daily_summary_time_ist", DEFAULT_DAILY_SUMMARY_TIME_IST),
        "last_summary_sent_date": str(log.get("last_summary_sent_date") or ""),
        "total_today": len(today_evs),
        "sent_today": sent_today,
        "failed_today": failed_today,
        "last_attempt": last_att,
    }


def dispatch_download_email_once(portal: str, item: dict, actor_username: str, actor_name: str, xl_bytes: bytes = None, csv_bytes: bytes = None, smtp_password: str = "") -> dict:
    """
    Sends 1 email per processed deck on download (attaching both .xlsx and .csv), deduplicated by deck_id.
    The deck is claimed under _LOCK before sending, so two clicks at once can never send two emails,
    while other decks are not blocked during the slow SMTP send.
    Every download is logged for the daily summary, even when Auto-Email is off or sending fails.
    """
    ensure_email_files_exist()
    xl_name = resolve_deck_xl_name(item)
    csv_name = resolve_deck_csv_name(item)
    deck_id = compute_deck_id(portal, xl_name, xl_bytes=xl_bytes, csv_bytes=csv_bytes)

    with _LOCK:
        if is_deck_emailed(deck_id):
            return {"status": "already_sent", "deck_id": deck_id, "detail": "Email already sent for this deck.", "log_changed": False}
        if deck_id in _IN_FLIGHT_DECK_IDS:
            return {"status": "in_progress", "deck_id": deck_id, "detail": "Email for this deck is already being sent.", "log_changed": False}
        _IN_FLIGHT_DECK_IDS.add(deck_id)

    try:
        ts = ist_now()
        cfg = load_email_config()
        rcpt_str = ", ".join(cfg.get("recipients") or [])
        if not cfg.get("auto_email_on_download", True):
            changed = record_download_event(portal, xl_name, actor_username, actor_name, deck_id, ts_ist=ts, mark_sent=False, email_status="disabled", email_recipients=rcpt_str)
            return {"status": "disabled", "deck_id": deck_id, "detail": "Auto-email on download is disabled.", "log_changed": changed}

        subject = build_deck_email_subject(xl_name, ts_ist=ts)
        body_html = build_deck_email_html(portal, item, actor_name, ts_ist=ts)
        atts = []
        if xl_bytes:
            atts.append((xl_name, xl_bytes))
        if csv_bytes and csv_name:
            atts.append((csv_name, csv_bytes))

        if smtp_password:
            ok, detail = send_html_email(subject, body_html, attachments=atts, cfg=cfg, smtp_password=smtp_password)
        else:
            ok, detail = send_html_email(subject, body_html, attachments=atts, cfg=cfg)
        if ok:
            with _LOCK:
                _SENT_MEMORY_IDS.add(deck_id)
            _set_last_email_attempt("sent", detail, deck=xl_name, portal=portal, recipients=rcpt_str)
            changed = record_download_event(portal, xl_name, actor_username, actor_name, deck_id, ts_ist=ts, mark_sent=True, email_status="sent", email_recipients=rcpt_str)
            return {"status": "sent", "deck_id": deck_id, "detail": detail, "log_changed": changed}
        has_pw = bool(str(smtp_password or "").strip()) or smtp_password_configured()
        err_status = "missing_password" if not has_pw else "error"
        _set_last_email_attempt(err_status, detail, deck=xl_name, portal=portal, recipients=rcpt_str)
        changed = record_download_event(portal, xl_name, actor_username, actor_name, deck_id, ts_ist=ts, mark_sent=False, email_status=err_status, email_error=detail, email_recipients=rcpt_str)
        return {"status": err_status, "deck_id": deck_id, "detail": detail, "log_changed": changed}
    finally:
        with _LOCK:
            _IN_FLIGHT_DECK_IDS.discard(deck_id)


def _event_dt_ist(ev: dict):
    """Parses date_ist + time_ist from a log event into a naive IST datetime, or None."""
    d_s = str(ev.get("date_ist") or "").strip()
    if not d_s:
        return None
    t_s = str(ev.get("time_ist") or "00:00:00").strip() or "00:00:00"
    try:
        return datetime.datetime.strptime(f"{d_s} {t_s}", "%Y-%m-%d %H:%M:%S")
    except Exception:
        try:
            return datetime.datetime.strptime(d_s, "%Y-%m-%d")
        except Exception:
            return None


def _summarize_events(events: list) -> tuple:
    by_user = {}
    for ev in events:
        u = str(ev.get("display_name") or ev.get("username") or "Unknown").strip()
        p = str(ev.get("portal") or "vendor").strip().lower()
        row = by_user.setdefault(u, {"User": u, "Vendor": 0, "Customer": 0, "Billing": 0, "Total": 0})
        if p == "customer":
            row["Customer"] += 1
        elif p == "billing":
            row["Billing"] += 1
        else:
            row["Vendor"] += 1
        row["Total"] += 1
    rows = sorted(by_user.values(), key=lambda r: (-r["Total"], r["User"].lower()))
    totals = {
        "Vendor": sum(r["Vendor"] for r in rows),
        "Customer": sum(r["Customer"] for r in rows),
        "Billing": sum(r["Billing"] for r in rows),
        "Total": sum(r["Total"] for r in rows),
    }
    return rows, totals


def aggregate_daily_counts(target_date_ist: str = None, log_obj: dict = None) -> tuple:
    d_str = target_date_ist or ist_now().strftime("%Y-%m-%d")
    log = log_obj if isinstance(log_obj, dict) else _read_json(DAILY_LOG_JSON, {})
    events = [ev for ev in (log.get("events") or []) if str(ev.get("date_ist")) == d_str]
    rows, totals = _summarize_events(events)
    return d_str, rows, totals


def aggregate_rolling_counts(end_dt_ist: datetime.datetime = None, hours: int = 24, log_obj: dict = None) -> tuple:
    """Aggregates all rate updates within the trailing `hours` window ending at end_dt_ist (default now)."""
    end_dt = end_dt_ist or ist_now()
    start_dt = end_dt - datetime.timedelta(hours=max(1, int(hours)))
    log = log_obj if isinstance(log_obj, dict) else _read_json(DAILY_LOG_JSON, {})
    matched = []
    for ev in (log.get("events") or []):
        ev_dt = _event_dt_ist(ev)
        if ev_dt is not None and start_dt <= ev_dt <= end_dt:
            matched.append(ev)
    rows, totals = _summarize_events(matched)
    return start_dt, end_dt, rows, totals


def build_daily_summary_html(target_date_ist: str, rows: list, totals: dict, time_label: str = None, window_label: str = None) -> str:
    t_lbl = time_label or format_time_12h_ist(DEFAULT_DAILY_SUMMARY_TIME_IST)
    win_txt = window_label or f"Same-Day {t_lbl} Report"
    tr_list = []
    for r in rows:
        tr_list.append(
            "<tr>"
            f"<td style='padding:7px 12px;border:1px solid #CBD5E1;font-weight:600;'>{_esc(r['User'])}</td>"
            f"<td style='padding:7px 12px;border:1px solid #CBD5E1;text-align:center;'>{r['Vendor']}</td>"
            f"<td style='padding:7px 12px;border:1px solid #CBD5E1;text-align:center;'>{r['Customer']}</td>"
            f"<td style='padding:7px 12px;border:1px solid #CBD5E1;text-align:center;'>{r['Billing']}</td>"
            f"<td style='padding:7px 12px;border:1px solid #CBD5E1;text-align:center;font-weight:700;color:#0E7490;'>{r['Total']}</td>"
            "</tr>"
        )
    if not tr_list:
        tr_list.append(
            "<tr><td colspan='5' style='padding:10px 12px;border:1px solid #CBD5E1;text-align:center;color:#64748B;'>No sheets downloaded in this window.</td></tr>"
        )
    total_row = (
        "<tr style='background:#F0F9FF;font-weight:800;color:#0C4A6E;'>"
        "<td style='padding:8px 12px;border:1px solid #CBD5E1;'>Grand Total</td>"
        f"<td style='padding:8px 12px;border:1px solid #CBD5E1;text-align:center;'>{totals['Vendor']}</td>"
        f"<td style='padding:8px 12px;border:1px solid #CBD5E1;text-align:center;'>{totals['Customer']}</td>"
        f"<td style='padding:8px 12px;border:1px solid #CBD5E1;text-align:center;'>{totals['Billing']}</td>"
        f"<td style='padding:8px 12px;border:1px solid #CBD5E1;text-align:center;'>{totals['Total']}</td>"
        "</tr>"
    )
    return (
        "<div style='font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#0F172A;line-height:1.5;'>"
        "<p style='margin:0 0 12px 0;'>Hello Team,</p>"
        f"<p style='margin:0 0 12px 0;'>Daily Rate Sheet Summary for <b>{_esc(target_date_ist)} (IST)</b> &mdash; {_esc(win_txt)}:</p>"
        "<table style='border-collapse:collapse;width:100%;max-width:620px;font-size:13px;'>"
        "<thead><tr style='background:#0E7490;color:#FFFFFF;'>"
        "<th style='padding:8px 12px;text-align:left;border:1px solid #0E7490;'>User</th>"
        "<th style='padding:8px 12px;text-align:center;border:1px solid #0E7490;'>Vendor</th>"
        "<th style='padding:8px 12px;text-align:center;border:1px solid #0E7490;'>Customer</th>"
        "<th style='padding:8px 12px;text-align:center;border:1px solid #0E7490;'>Billing</th>"
        "<th style='padding:8px 12px;text-align:center;border:1px solid #0E7490;'>Total</th>"
        "</tr></thead>"
        f"<tbody>{''.join(tr_list)}{total_row}</tbody>"
        "</table>"
        f"<p style='margin:16px 0 0 0;color:#64748B;font-size:12px;'>Sent automatically from Telecom Hub ({_esc(t_lbl)} IST).</p>"
        "</div>"
    )


def _log_in_production_path() -> bool:
    try:
        return os.path.abspath(DAILY_LOG_JSON) == os.path.abspath(_DEFAULT_DAILY_LOG_JSON)
    except Exception:
        return False


def send_daily_summary_email(target_date_ist: str = None, force: bool = False, now_ist: datetime.datetime = None, rolling_hours: int = 24) -> tuple:
    ensure_email_files_exist()
    if _log_in_production_path():
        try:
            pull_shared_email_state()
        except Exception:
            pass
    cfg = load_email_config()
    cur_dt = now_ist or ist_now()
    sched_hhmm = normalize_time_hhmm(cfg.get("daily_summary_time_ist"), DEFAULT_DAILY_SUMMARY_TIME_IST)
    t_lbl = format_time_12h_ist(sched_hhmm)
    if not force and not cfg.get("daily_summary_enabled", True):
        return False, "Daily summary is disabled in Auto-Email settings."
    log = _read_json(DAILY_LOG_JSON, {"events": [], "sent_deck_ids": [], "last_summary_sent_date": ""})
    today_str = cur_dt.strftime("%Y-%m-%d")
    d_str = target_date_ist or today_str
    last_sent = str(log.get("last_summary_sent_date") or "").strip()

    if not force:
        cur_hhmm = cur_dt.strftime("%H:%M")
        # Catch up yesterday's missed 8 PM summary on live server if a full day was missed
        if target_date_ist is None and cur_hhmm < sched_hhmm and last_sent:
            yest_str = (cur_dt.date() - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
            if last_sent < yest_str:
                d_str = yest_str
        if d_str == today_str and cur_hhmm < sched_hhmm:
            return False, f"Not due yet for {d_str}: {cur_hhmm} IST < scheduled {sched_hhmm} IST"
        if last_sent >= d_str:
            return False, f"Daily summary for {d_str} was already sent."

    if force:
        # Manual "Send Today's Summary Now": full cumulative same-day totals (00:00 AM -> Now IST)
        d_str, rows, totals = aggregate_daily_counts(target_date_ist=d_str, log_obj=log)
        now_lbl = cur_dt.strftime("%I:%M %p IST")
        win_lbl = f"Cumulative Today (12:00 AM - {now_lbl})"
        subject = f"Daily Rate Sheet Summary - {d_str} (Today up to {now_lbl})"
    else:
        # Scheduled 8 PM summary: full trailing 24-hour window ending at scheduled time
        if d_str == today_str:
            win_end = cur_dt
        else:
            sh, sm = (int(x) for x in sched_hhmm.split(":"))
            win_end = datetime.datetime.combine(datetime.date.fromisoformat(d_str), datetime.time(sh, sm, 59))
        st_dt, en_dt, rows, totals = aggregate_rolling_counts(end_dt_ist=win_end, hours=rolling_hours, log_obj=log)
        win_lbl = f"Last {int(rolling_hours)} Hours ({st_dt.strftime('%d-%b %I:%M %p')} - {en_dt.strftime('%d-%b %I:%M %p IST')})"
        subject = f"Daily Rate Sheet Summary - {d_str} ({t_lbl} - Last {int(rolling_hours)}h)"

    body_html = build_daily_summary_html(d_str, rows, totals, time_label=t_lbl, window_label=win_lbl)
    ok, detail = send_html_email(subject, body_html, attachments=None, cfg=cfg)
    # A manual "Send Now" (force=True) must not stop the scheduled summary later that day
    if ok and not force:
        with _LOCK:
            fresh = _read_json(DAILY_LOG_JSON, log)
            if str(fresh.get("last_summary_sent_date") or "") < d_str:
                fresh["last_summary_sent_date"] = d_str
                _atomic_write_json(DAILY_LOG_JSON, fresh)
    return ok, detail


DATA_BRANCH_REPO_DEFAULT = "KAIF431/telecom-rate-portal"


def _fetch_public_data_branch_json(rel_path: str, timeout: int = 10):
    """Reads a non-secret JSON from the public GitHub `data` branch (no token needed). None if absent."""
    import urllib.request
    repo = get_secret_value("GITHUB_REPO", DATA_BRANCH_REPO_DEFAULT) or DATA_BRANCH_REPO_DEFAULT
    url = f"https://raw.githubusercontent.com/{repo}/data/{rel_path}"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "telecom-hub-portal", "Cache-Control": "no-cache"})
        with urllib.request.urlopen(req, timeout=timeout) as res:
            obj = json.loads(res.read().decode("utf-8"))
        return obj if isinstance(obj, dict) else None
    except Exception:
        return None


def merge_shared_email_state(remote_cfg=None, remote_log=None) -> dict:
    """
    Brings in settings and download events saved by the other site (e.g. Streamlit Cloud) via the data branch:
    - email config: the newer save (updated_at) wins
    - download log: events are merged by deck_id; the latest 'summary sent' date is kept (prevents double emails)
    """
    out = {"config_updated": False, "events_added": 0}
    with _LOCK:
        if isinstance(remote_cfg, dict) and not (set(str(k).lower() for k in remote_cfg) & FORBIDDEN_CONFIG_KEYS):
            if parse_email_list(remote_cfg.get("recipients")) and \
                    str(remote_cfg.get("updated_at") or "") > str(load_email_config().get("updated_at") or ""):
                _atomic_write_json(EMAIL_CONFIG_JSON, remote_cfg)
                if _backup_in_use():
                    try:
                        _atomic_write_json(EMAIL_CONFIG_BACKUP_JSON, remote_cfg)
                    except Exception:
                        pass
                out["config_updated"] = True
        if isinstance(remote_log, dict):
            log = _read_json(DAILY_LOG_JSON, {"events": [], "sent_deck_ids": [], "last_summary_sent_date": ""})
            events = list(log.get("events") or [])
            have = {ev.get("deck_id") for ev in events}
            for ev in remote_log.get("events") or []:
                if isinstance(ev, dict) and ev.get("deck_id") and ev.get("deck_id") not in have:
                    events.append(ev)
                    have.add(ev.get("deck_id"))
                    out["events_added"] += 1
            sent_ids = list(log.get("sent_deck_ids") or [])
            sent_set = set(sent_ids)
            sent_added = False
            for sid in remote_log.get("sent_deck_ids") or []:
                if sid and sid not in sent_set:
                    sent_ids.append(sid)
                    sent_set.add(sid)
                    sent_added = True
            if len(sent_ids) > 500:
                sent_ids = sent_ids[-500:]
            last_sent = max(str(log.get("last_summary_sent_date") or ""), str(remote_log.get("last_summary_sent_date") or ""))
            if out["events_added"] or sent_added or last_sent != str(log.get("last_summary_sent_date") or ""):
                events.sort(key=lambda e: (str(e.get("date_ist") or ""), str(e.get("time_ist") or "")))
                log["events"] = events
                log["sent_deck_ids"] = sent_ids
                log["last_summary_sent_date"] = last_sent
                _atomic_write_json(DAILY_LOG_JSON, log)
    return out


def pull_shared_email_state() -> dict:
    return merge_shared_email_state(
        _fetch_public_data_branch_json("templates/email_config.json"),
        _fetch_public_data_branch_json("templates/daily_download_log.json"),
    )


_SCHEDULER_STARTED = False


def start_daily_summary_scheduler(on_sent=None, interval_sec: int = 300) -> bool:
    """
    Starts ONE background thread per process that checks every few minutes and sends today's
    summary once the saved daily_summary_time_ist (IST) has passed. send_daily_summary_email()
    records the sent date, so the email goes out at most once per day.
    """
    global _SCHEDULER_STARTED
    with _LOCK:
        if _SCHEDULER_STARTED:
            return False
        _SCHEDULER_STARTED = True

    def _loop():
        import time as _time
        while True:
            wait = interval_sec
            try:
                try:
                    pull_shared_email_state()
                except Exception as ex_pull:
                    print(f"[daily_summary] could not read shared settings :: {ex_pull}")
                ok, detail = send_daily_summary_email()
                if ok:
                    print(f"[daily_summary] sent :: {detail}")
                    if on_sent:
                        try:
                            on_sent()
                        except Exception:
                            pass
                elif not str(detail).startswith(("Not due yet", "Daily summary for", "Daily summary is disabled")):
                    print(f"[daily_summary] not sent :: {detail}")
                    wait = max(interval_sec, 1800)  # back off after a real failure (e.g. SMTP)
            except Exception as ex:
                print(f"[daily_summary] scheduler error :: {ex}")
                wait = max(interval_sec, 1800)
            _time.sleep(wait)

    threading.Thread(target=_loop, name="daily_summary_scheduler", daemon=True).start()
    return True
