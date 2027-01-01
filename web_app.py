import os
import datetime
import io
import csv
import re
import gc
import time
import json
import base64
import tempfile
import html as _html
import zipfile
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import auth_manager as am
import billing_manager as bm
import base_rate_manager as brm
import email_manager as em
import auth_gate

em.ensure_email_files_exist()

import core_engine
from core_engine import (
    load_qc_exception_codes,
    TEMPLATE_DIR
)

# Output directory for reliable caching of generated Excel files
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "generated_output")
os.makedirs(OUTPUT_DIR, exist_ok=True)
OUTPUT_MAX_AGE_SEC = 24 * 3600


def unique_output_path(file_name):
    """Disk path in OUTPUT_DIR with a random prefix, so two users (or tabs) never overwrite each other's files.
    The download name shown to the user stays file_name."""
    import uuid as _uuid
    return os.path.join(OUTPUT_DIR, f"{_uuid.uuid4().hex[:12]}_{os.path.basename(str(file_name))}")


def extract_date_from_filename(filename):
    """
    Effective date written in a vendor file name, or None.
    Accepts DD-MM-YYYY / DD.MM.YYYY / DD_MM_YYYY, YYYYMMDD and MMDDYYYY / DDMMYYYY.
    Digits must not touch other digits, so '..._12012026.xlsx' works; an impossible date
    (e.g. 31-02-2026) is skipped instead of stopping the batch.
    """
    name = str(filename or "")

    def _mk(y, m, d):
        try:
            return datetime.date(int(y), int(m), int(d))
        except (ValueError, TypeError):
            return None

    for m_dmy in re.finditer(r'(?<!\d)([0-3]?\d)[-_./]([0-1]?\d)[-_./](202\d)(?!\d)', name):
        d_v = _mk(m_dmy.group(3), m_dmy.group(2), m_dmy.group(1))
        if d_v:
            return d_v
    for m_ymd in re.finditer(r'(?<!\d)(202\d)(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])(?!\d)', name):
        d_v = _mk(m_ymd.group(1), m_ymd.group(2), m_ymd.group(3))
        if d_v:
            return d_v
    for m_8 in re.finditer(r'(?<!\d)(\d{2})(\d{2})(202\d)(?!\d)', name):
        p1, p2, yr = int(m_8.group(1)), int(m_8.group(2)), int(m_8.group(3))
        d_v = _mk(yr, p1, p2) if 1 <= p1 <= 12 else None
        if d_v is None and 1 <= p2 <= 12:
            d_v = _mk(yr, p2, p1)
        if d_v:
            return d_v
    return None


def prune_generated_output(max_age_sec=OUTPUT_MAX_AGE_SEC):
    """Deletes generated files older than max_age_sec (24h) so generated_output does not grow forever."""
    removed = 0
    try:
        cutoff = time.time() - max_age_sec
        for f_n in os.listdir(OUTPUT_DIR):
            f_p = os.path.join(OUTPUT_DIR, f_n)
            try:
                if os.path.isfile(f_p) and os.path.getmtime(f_p) < cutoff:
                    os.remove(f_p)
                    removed += 1
            except OSError:
                pass
    except OSError:
        pass
    return removed

def read_disk_bytes(p):
    """Reads file bytes from disk on demand, preventing memory bloat in st.session_state."""
    if p and os.path.exists(p):
        try:
            with open(p, "rb") as f:
                return f.read()
        except Exception:
            pass
    return b""

def load_excel_safely(f_content, fname):
    """Safely loads Excel files (.xlsx, .xls, .xlsm, .xlsb) using calamine with xlrd/openpyxl fallback."""
    f_content.seek(0)
    try:
        return pd.ExcelFile(f_content, engine='calamine')
    except Exception:
        pass
    f_content.seek(0)
    try:
        engine = 'xlrd' if fname.lower().endswith('.xls') else None
        return pd.ExcelFile(f_content, engine=engine)
    except Exception:
        f_content.seek(0)
        return pd.ExcelFile(f_content)

def load_csv_safely(f_content, nrows=None):
    """
    Safely loads any CSV file, including ragged vendor sheets with multi-line metadata headers,
    inconsistent column counts, unusual delimiters (comma, semicolon, tab, pipe),
    multi-encoding fallbacks (utf-8, latin-1, cp1252), and European decimal commas.
    """
    f_content.seek(0)
    raw = f_content.read()
    text = ""
    if isinstance(raw, bytes):
        for enc in ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']:
            try:
                text = raw.decode(enc)
                break
            except Exception:
                continue
        if not text:
            text = raw.decode('latin-1', errors='replace')
    else:
        text = str(raw)

    f_content.seek(0)

    # Detect best delimiter by counting candidates across the first 10 non-empty lines
    lines = [l for l in text.splitlines() if l.strip()][:10]
    best_sep = ','
    if lines:
        counts = {sep: sum(l.count(sep) for l in lines) for sep in [';', '\t', '|', ',']}
        if counts[';'] > counts[','] and counts[';'] >= len(lines):
            best_sep = ';'
        elif counts['\t'] > counts[','] and counts['\t'] >= len(lines):
            best_sep = '\t'
        elif counts['|'] > counts[','] and counts['|'] >= len(lines):
            best_sep = '|'

    try:
        return pd.read_csv(io.StringIO(text), sep=best_sep, header=None, low_memory=False, nrows=nrows)
    except Exception:
        pass

    for sep in [best_sep, ',', ';', '\t', '|']:
        try:
            reader = csv.reader(io.StringIO(text), delimiter=sep)
            rows = []
            for i, r in enumerate(reader):
                if nrows and i >= nrows:
                    break
                rows.append(r)
            if rows:
                max_cols = max(len(r) for r in rows)
                if max_cols > 1:
                    padded = [r + [''] * (max_cols - len(r)) for r in rows]
                    return pd.DataFrame(padded)
        except Exception:
            pass

    reader = csv.reader(io.StringIO(text))
    rows = []
    for i, r in enumerate(reader):
        if nrows and i >= nrows:
            break
        rows.append(r)
    if not rows:
        return pd.DataFrame()
    max_cols = max(len(r) for r in rows)
    padded = [r + [''] * (max_cols - len(r)) for r in rows]
    return pd.DataFrame(padded)


# Portal canonical slug helpers (saved per token inside auth_gate._store - survives F5 only inside that tab)
PORTAL_LABELS = {
    "vendor": "Vendor Portal",
    "customer": "Customer Portal",
    "billing": "Billing Portal",
    "team_chat": "TH Connect",
    "super_admin": "Super Admin",
}

def _portal_slug(val):
    s = str(val or "").strip().lower()
    if "th connect" in s or "connect" in s or "team" in s or "chat" in s:
        return "team_chat"
    if "billing" in s:
        return "billing"
    if "customer" in s:
        return "customer"
    if "super" in s or "admin" in s:
        return "super_admin"
    return "vendor"

def _restore_saved_portal_for_token(token_str):
    slug = auth_gate.get_portal(token_str, default="vendor") if token_str else "vendor"
    slug = _portal_slug(slug) if slug else "vendor"
    return PORTAL_LABELS.get(slug, "Vendor Portal")

def _persist_active_portal(portal_label):
    slug = _portal_slug(portal_label)
    tok = st.session_state.get("tp_tok") or st.session_state.get("active_token")
    if tok:
        auth_gate.set_portal(tok, slug)

def _current_request_ua() -> str:
    try:
        if hasattr(st, "context") and hasattr(st.context, "headers") and st.context.headers:
            return str(st.context.headers.get("User-Agent") or "")
    except Exception:
        pass
    return ""

def clear_current_session():
    for z_key in ["batch_zip_xl_path", "batch_zip_csv_path"]:
        z_p = st.session_state.get(z_key)
        if z_p and os.path.exists(z_p):
            try:
                os.remove(z_p)
            except Exception:
                pass
        st.session_state[z_key] = None
    st.session_state.processed_results = None
    st.session_state.elapsed_time = None
    gc.collect()
    auth_gate.logout()

def save_user_processed_cache(username, results, elapsed_time):
    try:
        cache_file = os.path.join(OUTPUT_DIR, f"last_results_{username}.json")
        data = {
            "elapsed_time": elapsed_time,
            "items": []
        }
        for r in results:
            data["items"].append({
                "filename": r["filename"],
                "original_filename": r.get("original_filename", r.get("vendor_name", "")),
                "csv_filename": r.get("csv_filename", ""),
                "vendor_name": r.get("vendor_name", ""),
                "cached_path": r.get("cached_path", ""),
                "cached_csv_path": r.get("cached_csv_path", ""),
                "stats": r.get("stats", {}),
                "rows_count": r.get("rows_count", 0),
                "saved_paths": r.get("saved_paths", [])
            })
        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass

def clear_user_processed_cache(username):
    try:
        cache_file = os.path.join(OUTPUT_DIR, f"last_results_{username}.json")
        if os.path.exists(cache_file):
            os.remove(cache_file)
        # Also clean any stale batch zip files for this user
        # Exact username token only: clearing 'ali' must never delete files of 'aliba'
        u_pat = re.compile(r"(?:^|_)" + re.escape(str(username or "")) + r"(?:_|\.zip$)")
        for fname in os.listdir(OUTPUT_DIR):
            if username and fname.startswith("batch_") and fname.endswith(".zip") and u_pat.search(fname[len("batch_"):]):
                try:
                    os.remove(os.path.join(OUTPUT_DIR, fname))
                except Exception:
                    pass
    except Exception:
        pass

def _load_brand_logo_uri(filename: str, fallback_uri: str) -> str:
    try:
        p = os.path.join(_STATIC_DIR, filename)
        if os.path.exists(p):
            with open(p, "rb") as f:
                return "data:image/png;base64," + base64.b64encode(f.read()).decode("ascii")
    except Exception:
        pass
    return fallback_uri


_STATIC_DIR = os.path.join(os.path.dirname(__file__), "static")
_PAGE_ICON_PATH = os.path.join(_STATIC_DIR, "th-icon-192-v6.png")
_FALLBACK_LOGO_SVG = (
    "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E"
    "%3Cdefs%3E%3ClinearGradient id='g' x1='0' y1='0' x2='1' y2='1'%3E"
    "%3Cstop offset='0%25' stop-color='%230C4A6E'/%3E%3Cstop offset='100%25' stop-color='%230E7490'/%3E"
    "%3C/linearGradient%3E%3C/defs%3E"
    "%3Crect width='64' height='64' rx='16' fill='url(%23g)'/%3E"
    "%3Ctext x='32' y='42' text-anchor='middle' font-family='Inter,Arial,sans-serif' "
    "font-size='27' font-weight='800' fill='%23FFFFFF'%3ETH%3C/text%3E%3C/svg%3E"
)
_BRAND_FAVICON = _load_brand_logo_uri("favicon.png", _FALLBACK_LOGO_SVG)
_BRAND_LOGO_IMG = _load_brand_logo_uri("logo-96.png", _BRAND_FAVICON)

st.set_page_config(
    page_title="Telecom Hub",
    page_icon=_PAGE_ICON_PATH if os.path.exists(_PAGE_ICON_PATH) else _BRAND_FAVICON,
    layout="wide",
    initial_sidebar_state="expanded"
)

_BRAND_MARKER = "<!-- telecom-hub-branding-v2 -->"
_BRAND_PWA_TAG = "<!-- th-pwa-logo-v6 -->"
_BRAND_HEAD = (
    f"{_BRAND_PWA_TAG}"
    '<meta name="theme-color" content="#0E7490" />'
    '<meta name="apple-mobile-web-app-capable" content="yes" />'
    '<meta name="apple-mobile-web-app-status-bar-style" content="default" />'
    '<meta name="apple-mobile-web-app-title" content="Telecom Hub" />'
    '<link rel="manifest" href="./app/static/manifest.json?v=6" />'
    '<link rel="apple-touch-icon" href="./app/static/th-apple-icon-v6.png" />'
    "<style>"
    "html,body{background:#F0F9FF;margin:0;}"
    "@keyframes thSpin{to{transform:rotate(360deg);}}"
    "@keyframes thSpinRev{to{transform:rotate(-360deg);}}"
    "@keyframes thPulse{0%,100%{transform:scale(1);opacity:.95;}50%{transform:scale(1.07);opacity:1;}}"
    "@keyframes thRipple{0%{transform:scale(.85);opacity:.55;}100%{transform:scale(1.65);opacity:0;}}"
    "@keyframes thBar{0%{transform:translateX(-110%);}100%{transform:translateX(260%);}}"
    "#th-splash{position:fixed;inset:0;z-index:2147483647;display:flex;flex-direction:column;align-items:center;justify-content:center;"
    "background:radial-gradient(circle at 50% 42%,#FFFFFF 0%,#F0F9FF 55%,#E0F2FE 100%);"
    "font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;color:#0C4A6E;transition:opacity .32s ease,visibility .32s ease;}"
    "#th-splash.th-hide{opacity:0;visibility:hidden;pointer-events:none;}"
    ".th-orb-wrap{position:relative;width:88px;height:88px;display:flex;align-items:center;justify-content:center;}"
    ".th-ring-outer{position:absolute;inset:0;border-radius:50%;border:2.5px solid rgba(14,116,144,.14);border-top-color:#0E7490;border-right-color:#38BDF8;animation:thSpin 1.1s linear infinite;}"
    ".th-ring-inner{position:absolute;inset:10px;border-radius:50%;border:2px dashed rgba(14,116,144,.28);border-bottom-color:#0284C7;animation:thSpinRev 2.2s linear infinite;}"
    ".th-pulse-halo{position:absolute;inset:12px;border-radius:50%;background:rgba(56,189,248,.18);animation:thRipple 1.6s ease-out infinite;}"
    ".th-globe{position:relative;display:flex;align-items:center;justify-content:center;animation:thPulse 1.5s ease-in-out infinite;}"
    ".th-logo-badge{width:48px;height:48px;border-radius:13px;overflow:hidden;display:flex;align-items:center;justify-content:center;box-shadow:0 4px 14px rgba(14,116,144,.32);}"
    ".th-title{margin-top:16px;font-size:1.3rem;font-weight:800;letter-spacing:.35px;color:#0C4A6E;}"
    ".th-sub{margin-top:4px;font-size:.82rem;font-weight:600;color:#0E7490;letter-spacing:.2px;}"
    ".th-bar-track{margin-top:16px;width:168px;height:4px;border-radius:999px;background:rgba(14,116,144,.12);overflow:hidden;}"
    ".th-bar-fill{width:46%;height:100%;border-radius:999px;background:linear-gradient(90deg,#38BDF8,#0E7490,#0284C7);animation:thBar 1.25s cubic-bezier(.4,0,.2,1) infinite;}"
    "</style>"
)
# Splash sits next to #root (React would wipe it if it were inside) and fades out smoothly as soon as
# the app's first real content (text, input or button) appears, or after 15 seconds at most.
_BRAND_SPLASH_SCRIPT = (
    "<script id=\"th-splash-js\">(function(){var t0=Date.now();var iv=setInterval(function(){"
    "var s=document.getElementById('th-splash');"
    "if(!s){clearInterval(iv);return;}"
    "if(document.querySelector('[data-testid=\"stMarkdownContainer\"],[data-testid=\"stTextInput\"],[data-testid=\"stButton\"]')||Date.now()-t0>15000){"
    "clearInterval(iv);s.classList.add('th-hide');setTimeout(function(){if(s&&s.parentNode)s.parentNode.removeChild(s);},340);}},90);})();</script>"
)
_BRAND_SPLASH = (
    '<div id="th-splash">'
    '<div class="th-orb-wrap">'
    '<div class="th-pulse-halo"></div>'
    '<div class="th-ring-outer"></div>'
    '<div class="th-ring-inner"></div>'
    f'<div class="th-globe"><div class="th-logo-badge"><img src="{_BRAND_LOGO_IMG}" alt="TH" style="width:48px;height:48px;display:block;object-fit:cover;"/></div></div>'
    '</div>'
    '<div class="th-title">Telecom Hub</div>'
    '<div class="th-sub">Syncing portals &amp; rate engine...</div>'
    '<div class="th-bar-track"><div class="th-bar-fill"></div></div>'
    '</div>'
)


@st.cache_resource
def _brand_initial_page():
    """
    Before the app script runs, the browser gets Streamlit's own index.html, whose tab title is
    'Streamlit' on a blank white page. Rewrite that file once per process so the very first paint
    already shows 'Telecom Hub', the TH monogram favicon/PWA manifest, and loading bar. Safe no-op on failure.
    """
    try:
        idx_p = os.path.join(os.path.dirname(st.__file__), "static", "index.html")
        with open(idx_p, "r", encoding="utf-8") as f:
            html_src = f.read()
        if _BRAND_PWA_TAG in html_src or '<div id="root"></div>' not in html_src:
            return False
        new_src = html_src
        if "<!-- telecom-hub-branding-v2 -->" in new_src or "<!-- telecom-hub-branding -->" in new_src:
            new_src = re.sub(r"<!-- telecom-hub-branding(?:-v2)? -->.*?<style>.*?</style>", "", new_src, count=1, flags=re.S)
            new_src = re.sub(r'<div id="th-splash".*?<script[^>]*>.*?</script>', "", new_src, count=1, flags=re.S)
        if "<title>Telecom Hub</title>" in new_src:
            new_src = new_src.replace("<title>Telecom Hub</title>", f"<title>Telecom Hub</title>\n    {_BRAND_MARKER}\n    {_BRAND_HEAD}", 1)
        elif "<title>Streamlit</title>" in new_src:
            new_src = new_src.replace("<title>Streamlit</title>", f"<title>Telecom Hub</title>\n    {_BRAND_MARKER}\n    {_BRAND_HEAD}", 1)
        else:
            return False
        new_src = re.sub(r'href="(?:\./favicon\.png|data:image/(?:svg\+xml|png;base64)[^"]*)"', f'href="{_BRAND_FAVICON}"', new_src, count=1)
        new_src = new_src.replace('<div id="root"></div>', f'<div id="root"></div>\n    {_BRAND_SPLASH}{_BRAND_SPLASH_SCRIPT}', 1)
        tmp_p = idx_p + ".tmp_brand"
        with open(tmp_p, "w", encoding="utf-8") as f:
            f.write(new_src)
        os.replace(tmp_p, idx_p)
        return True
    except Exception:
        return False


_brand_initial_page()


def _inject_runtime_pwa_head():
    """Ensure favicon (TH logo), PWA manifest, apple-touch-icon, and theme-color apply even on hosted Streamlit Cloud."""
    if st.session_state.get("_th_pwa_head_done"):
        return
    st.session_state["_th_pwa_head_done"] = True
    fav_js = json.dumps(_BRAND_FAVICON)
    components.html(
        f"""<script>
        (function() {{
          try {{
            var d = window.parent && window.parent.document;
            if (!d || !d.head) return;
            var fav = {fav_js};
            var icons = d.head.querySelectorAll("link[rel='icon'], link[rel='shortcut icon']");
            if (icons.length) {{
              icons.forEach(function(el) {{ el.setAttribute('type', 'image/png'); el.setAttribute('href', fav); }});
            }} else {{
              var l = d.createElement('link'); l.rel = 'icon'; l.type = 'image/png'; l.href = fav;
              d.head.appendChild(l);
            }}
            var setLink = function(rel, href) {{
              var el = d.head.querySelector("link[rel='" + rel + "']");
              if (!el) {{ el = d.createElement('link'); el.rel = rel; d.head.appendChild(el); }}
              el.setAttribute('href', href);
            }};
            var addMeta = function(name, content) {{
              var m = d.head.querySelector("meta[name='" + name + "']");
              if (!m) {{ m = d.createElement('meta'); m.name = name; d.head.appendChild(m); }}
              m.setAttribute('content', content);
            }};
            setLink('manifest', './app/static/manifest.json?v=6');
            setLink('apple-touch-icon', './app/static/th-apple-icon-v6.png');
            addMeta('theme-color', '#0E7490');
            addMeta('apple-mobile-web-app-capable', 'yes');
            addMeta('apple-mobile-web-app-title', 'Telecom Hub');
          }} catch (e) {{}}
        }})();
        </script>""",
        height=0,
    )


_inject_runtime_pwa_head()

# Custom Styling (Theme 4: Deep Ocean Teal & Frost - Cloud Terminal / Tech Precision)
st.markdown("""
<style>
    /* ===== TH COLOR TOKENS (single source of truth) ===== */
    :root {
        --th-primary: #0E7490;
        --th-primary-dark: #0C4A6E;
        --th-primary-light: #0891B2;
        --th-primary-100: #E0F2FE;
        --th-primary-200: #BAE6FD;
        --th-primary-50: #F0F9FF;
        --th-bg: #F0F9FF;
        --th-surface: #FFFFFF;
        --th-border: #BAE6FD;
        --th-border-strong: #7DD3FC;
        --th-text: #0F172A;
        --th-text-muted: #475569;
        --th-success: #16A34A;
        --th-success-bg: #F0FDF4;
        --th-success-border: #BBF7D0;
        --th-warning: #D97706;
        --th-warning-bg: #FEF3C7;
        --th-warning-border: #FDE68A;
        --th-danger: #DC2626;
        --th-danger-bg: #FEF2F2;
        --th-danger-border: #FECACA;
        --th-info: #0284C7;
        --th-info-bg: #EFF6FF;
        --th-info-border: #BFDBFE;
        --th-radius-sm: 6px;
        --th-radius-md: 8px;
        --th-radius-lg: 10px;
        --th-shadow-sm: 0 1px 4px rgba(12, 74, 110, 0.04);
        --th-shadow-md: 0 4px 12px rgba(14, 116, 144, 0.12);
        --th-shadow-lg: 0 8px 22px rgba(14, 116, 144, 0.16);
        --th-transition-fast: 0.14s ease;
        --th-transition-normal: 0.2s ease;
        --th-transition-slow: 0.3s ease;
    }

    /* ===== FULL-SCREEN LAYOUT ===== */
    html, body {
        overflow-x: hidden !important;
        max-width: 100vw !important;
    }
    [data-testid="stAppViewContainer"] {
        width: 100% !important;
        max-width: 100vw !important;
        overflow-x: hidden !important;
    }
    [data-testid="stAppViewContainer"] > section.main {
        width: 100% !important;
        max-width: 100% !important;
        flex: 1 1 auto !important;
        padding-left: 0 !important;
        overflow-x: hidden !important;
    }
    [data-testid="stElementContainer"][height="0px"],
    [data-testid="stElementContainer"]:has(iframe[height="0"]),
    div.element-container:has(iframe[height="0"]) {
        display: none !important;
        height: 0 !important;
        margin: 0 !important;
        padding: 0 !important;
    }
    .block-container,
    div[data-testid="stMainBlockContainer"],
    div.stMainBlockContainer {
        width: 100% !important;
        max-width: 100% !important;
        padding-top: 0.75rem !important;
        padding-bottom: 1.5rem !important;
        padding-left: 2.2rem !important;
        padding-right: 1.5rem !important;
        box-sizing: border-box !important;
    }
    @media (max-width: 768px) {
        .block-container,
        div[data-testid="stMainBlockContainer"],
        div.stMainBlockContainer {
            padding-top: 3.7rem !important;
            padding-left: 0.7rem !important;
            padding-right: 0.7rem !important;
            padding-bottom: 1.4rem !important;
        }
    }
    .stApp {
        background-color: var(--th-bg) !important;
    }
    .main-title {
        font-size: 1.65rem;
        font-weight: 700;
        color: var(--th-primary-dark) !important;
        margin-bottom: 0.25rem;
    }
    [data-testid="stFileUploaderDropzoneInstructions"],
    [data-testid="stFileUploaderDropzoneInstructions"] *,
    [data-testid="stFileUploaderDropzoneInstructions"] small,
    [data-testid="stFileUploaderDropzoneInstructions"] > div > span:nth-of-type(2) {
        display: none !important;
    }
    [data-testid="stHeadingActionElements"],
    [data-testid="stMarkdownContainer"] h1 a,
    [data-testid="stMarkdownContainer"] h2 a,
    [data-testid="stMarkdownContainer"] h3 a,
    [data-testid="stMarkdownContainer"] h4 a,
    [data-testid="stMarkdownContainer"] h5 a,
    [data-testid="stMarkdownContainer"] h6 a {
        display: none !important;
        pointer-events: none !important;
    }
    /* Hide Streamlit default Deploy button, 3-dots menu, footer, and Manage App button */
    #MainMenu, [data-testid="stMainMenu"] {visibility: hidden !important; display: none !important;}
    footer {visibility: hidden !important; display: none !important;}
    .stDeployButton {display: none !important;}
    [data-testid="stToolbarActions"] {display: none !important; visibility: hidden !important;}
    [data-testid="stDecoration"] {display: none !important; visibility: hidden !important; height: 0 !important;}
    [data-testid="stStatusWidget"] {visibility: hidden !important; display: none !important;}
    [data-testid="manage-app-button"] {display: none !important; visibility: hidden !important;}
    [data-testid="stManageApp"] {display: none !important; visibility: hidden !important;}
    button:has([data-testid="stIconManageApp"]) {display: none !important; visibility: hidden !important;}
    div[class*="manageApp"], div[class*="ManageApp"] {display: none !important; visibility: hidden !important;}
    .viewerBadge_container__1QSob, div[class*="viewerBadge"] {display: none !important; visibility: hidden !important;}
    
    /* Eliminate Ghost Lines (Top Horizontal Line & Collapsed Sidebar Vertical Line) */
    header, header[data-testid="stHeader"] {
        background: transparent !important;
        border: none !important;
        border-bottom: none !important;
        box-shadow: none !important;
        outline: none !important;
        height: 48px !important;
        z-index: 999998 !important;
    }
    /* When Sidebar is Expanded */
    section[data-testid="stSidebar"][aria-expanded="true"],
    [data-testid="stSidebar"][aria-expanded="true"] {
        min-width: 256px !important;
        max-width: 272px !important;
        width: 264px !important;
        margin-left: 0px !important;
        left: 0px !important;
        transform: none !important;
        visibility: visible !important;
        display: block !important;
        box-sizing: border-box !important;
        overflow-x: hidden !important;
        background-color: var(--th-surface) !important;
        border-right: 1.5px solid var(--th-border) !important;
        z-index: 999999 !important;
    }

    /* When Sidebar is Collapsed - 100% OFF-SCREEN and HIDDEN */
    section[data-testid="stSidebar"][aria-expanded="false"],
    [data-testid="stSidebar"][aria-expanded="false"] {
        min-width: 0px !important;
        max-width: 0px !important;
        width: 0px !important;
        margin-left: -500px !important;
        transform: translateX(-500px) !important;
        border: none !important;
        border-right: none !important;
        box-shadow: none !important;
        visibility: hidden !important;
        display: none !important;
        overflow: hidden !important;
    }
    
    [data-testid="stToolbar"] {
        background: transparent !important;
        visibility: visible !important;
        display: flex !important;
    }

    /* Steady, Stylish Fixed Corner Sidebar Expand Button - Never Jumps */
    [data-testid="stExpandSidebarButton"],
    button[data-testid="stExpandSidebarButton"],
    header [data-testid="stExpandSidebarButton"] {
        display: inline-flex !important;
        visibility: visible !important;
        opacity: 1 !important;
        position: fixed !important;
        top: 10px !important;
        left: 12px !important;
        background: var(--th-primary) !important;
        color: #FFFFFF !important;
        border: 1.5px solid var(--th-primary-light) !important;
        border-radius: 8px !important;
        box-shadow: 0 2px 8px rgba(14, 116, 144, 0.3) !important;
        z-index: 99999999 !important;
        width: 36px !important;
        height: 36px !important;
        min-width: 36px !important;
        min-height: 36px !important;
        align-items: center !important;
        justify-content: center !important;
        cursor: pointer !important;
        pointer-events: auto !important;
        transition: background-color 0.15s ease, transform 0.15s ease !important;
    }
    [data-testid="stExpandSidebarButton"]:hover,
    button[data-testid="stExpandSidebarButton"]:hover {
        background: var(--th-primary-light) !important;
        transform: scale(1.04) !important;
    }
    [data-testid="stExpandSidebarButton"] svg,
    [data-testid="stExpandSidebarButton"] span {
        fill: #FFFFFF !important;
        stroke: #FFFFFF !important;
        color: #FFFFFF !important;
        width: 20px !important;
        height: 20px !important;
    }
    
    /* Sidebar Close Button Inside Expanded Sidebar */
    section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] {
        position: static !important;
        background: transparent !important;
        color: var(--th-primary) !important;
        box-shadow: none !important;
        border: none !important;
        cursor: pointer !important;
    }
    section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] svg {
        fill: var(--th-primary) !important;
        stroke: var(--th-primary) !important;
        color: var(--th-primary) !important;
    }

    /* Simple Clean PORTALS Radio List + Full-Width Official Templates + Bottom-Pinned Profile/Logout */
    section[data-testid="stSidebar"] [data-testid="stSidebarHeader"] {
        padding: 0.65rem 0.9rem 0.2rem 0.9rem !important;
        margin-bottom: 0 !important;
        min-height: 0 !important;
    }
    section[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
        padding: 0 !important;
        scrollbar-gutter: auto !important;
        display: flex !important;
        flex-direction: column !important;
        width: 100% !important;
        height: 100% !important;
        box-sizing: border-box !important;
    }
    section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {
        padding: 0.35rem 0.9rem 0.9rem 0.9rem !important;
        flex: 1 1 auto !important;
        display: flex !important;
        flex-direction: column !important;
        align-items: stretch !important;
        width: 100% !important;
        box-sizing: border-box !important;
    }
    section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] > div,
    section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] [data-testid="stVerticalBlock"] {
        flex: 1 1 auto !important;
        display: flex !important;
        flex-direction: column !important;
        align-items: stretch !important;
        width: 100% !important;
        max-width: 100% !important;
        gap: 0.45rem !important;
    }
    section[data-testid="stSidebar"] [data-testid="stElementContainer"],
    section[data-testid="stSidebar"] div.element-container,
    section[data-testid="stSidebar"] [data-testid="stButton"],
    section[data-testid="stSidebar"] [data-testid="stLayoutWrapper"] {
        width: 100% !important;
        max-width: 100% !important;
        box-sizing: border-box !important;
    }
    /* Clean PORTALS Radio List matching media_1796294794444_a0f54f7c.png */
    section[data-testid="stSidebar"] div[role="radiogroup"] {
        display: flex !important;
        flex-direction: column !important;
        gap: 4px !important;
        background: transparent !important;
        border: none !important;
        padding: 0 !important;
        width: 100% !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label {
        padding: 5px 10px !important;
        border-radius: 6px !important;
        font-size: 0.88rem !important;
        color: var(--th-text) !important;
        background: transparent !important;
        border: none !important;
        border-left: 3px solid transparent !important;
        box-shadow: none !important;
        transition: transform var(--th-transition-fast), background var(--th-transition-fast), color var(--th-transition-fast), border-color var(--th-transition-fast) !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        background: var(--th-bg) !important;
        color: var(--th-primary) !important;
        transform: translateX(3px) !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] [data-selected="true"],
    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
        background: var(--th-primary-100) !important;
        color: var(--th-primary-dark) !important;
        border-left: 3px solid var(--th-primary) !important;
        font-weight: 600 !important;
    }
    /* Single-Line Full-Width Sidebar Expander */
    section[data-testid="stSidebar"] [data-testid="stExpander"] {
        width: 100% !important;
        max-width: 100% !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 8px !important;
        background: #FFFFFF !important;
    }
    section[data-testid="stSidebar"] [data-testid="stExpander"] summary {
        font-size: 0.84rem !important;
        font-weight: 600 !important;
        color: var(--th-text) !important;
        padding: 0.48rem 0.75rem !important;
        white-space: nowrap !important;
    }
    /* Pin Profile + Logout cleanly to bottom of Sidebar */
    section[data-testid="stSidebar"] [data-testid="stElementContainer"]:has(.sb-profile-footer),
    section[data-testid="stSidebar"] div.element-container:has(.sb-profile-footer) {
        margin-top: auto !important;
        padding-top: 12px !important;
        border-top: 1px solid #E2E8F0 !important;
    }
    section[data-testid="stSidebar"] .st-key-sb_btn_logout button {
        width: 100% !important;
        border: 1px solid #FECACA !important;
        color: var(--th-danger) !important;
        background: var(--th-danger-bg) !important;
        font-size: 0.82rem !important;
        font-weight: 600 !important;
        min-height: 36px !important;
        border-radius: 8px !important;
    }
    section[data-testid="stSidebar"] .st-key-sb_btn_logout button:hover {
        background: var(--th-danger-bg) !important;
        border-color: var(--th-danger) !important;
        color: #991B1B !important;
    }

    /* Keep stale widgets solid during reruns so forms never blank out or flash */
    [data-stale="true"] {
        opacity: 1 !important;
        transition: none !important;
    }

    /* Highlighted Effective Date selector ONLY when a future date is active */
    [class*="st-key-cust_date_selector"] > label,
    [class*="st-key-cust_new_date_selector"] > label {
        color: #0F172A !important;
        font-weight: 600 !important;
    }

    /* Segmented Pill Navigation Control (Main Canvas Only - Streamlit 1.65 compatible) */
    section[data-testid="stMain"] [data-testid="stRadioGroup"],
    section[data-testid="stMain"] div[role="radiogroup"],
    section.main div[role="radiogroup"] {
        background: var(--th-primary-100) !important;
        border: 1px solid var(--th-border) !important;
        border-radius: 8px !important;
        padding: 3px !important;
        display: inline-flex !important;
        gap: 3px !important;
        margin-bottom: 8px !important;
    }
    section[data-testid="stMain"] [data-testid="stRadioOption"] > div > div:first-child,
    section[data-testid="stMain"] div[role="radiogroup"] label > div:first-child,
    section[data-testid="stMain"] div[role="radiogroup"] input[type="radio"] {
        display: none !important;
    }
    section[data-testid="stMain"] [data-testid="stRadioOption"],
    section[data-testid="stMain"] div[role="radiogroup"] label {
        padding: 6px 14px !important;
        border-radius: 6px !important;
        font-weight: 500 !important;
        font-size: 0.88rem !important;
        color: var(--th-text-muted) !important;
        cursor: pointer !important;
        transition: all 0.15s ease !important;
        margin: 0 !important;
        background: transparent !important;
    }
    section[data-testid="stMain"] [data-testid="stRadioOption"][data-selected="true"],
    section[data-testid="stMain"] div[role="radiogroup"] label:has(input:checked) {
        background: #FFFFFF !important;
        color: var(--th-primary-dark) !important;
        font-weight: 600 !important;
        box-shadow: 0 1px 3px rgba(14, 116, 144, 0.16) !important;
    }

    /* Clean SaaS Card Container Styling (no re-entry fade jumps on reruns) */
    /* Full-bleed edge-to-edge TH Connect iframe (supports both Streamlit height="760px" wrapper and iframe[height="760"]) */
    [data-testid="stElementContainer"][height="760px"],
    div.element-container[height="760px"],
    [data-testid="stElementContainer"]:has(iframe[height="760"]) {
        height: 100dvh !important;
        max-height: 100dvh !important;
        min-height: 0 !important;
        width: 100% !important;
        margin: 0 !important;
        padding: 0 !important;
        overflow: hidden !important;
    }
    iframe[height="760"],
    [data-testid="stElementContainer"][height="760px"] > iframe[data-testid="stIFrame"] {
        height: 100% !important;
        min-height: 0 !important;
        width: 100% !important;
        border: none !important;
        display: block !important;
    }
    [data-testid="stVerticalBlockBorderWrapper"],
    [data-testid="stLayoutWrapper"] > [data-testid="stVerticalBlock"][style*="border"] {
        background: #FFFFFF !important;
        border: 1px solid var(--th-border) !important;
        border-radius: 10px !important;
        box-shadow: var(--th-shadow-sm) !important;
        padding: 14px 18px !important;
        margin-bottom: 10px !important;
        transition: border-color var(--th-transition-normal), box-shadow var(--th-transition-normal) !important;
    }
    [data-testid="stVerticalBlockBorderWrapper"]:hover,
    [data-testid="stLayoutWrapper"] > [data-testid="stVerticalBlock"][style*="border"]:hover {
        border-color: var(--th-border-strong) !important;
        box-shadow: var(--th-shadow-md) !important;
    }
    [data-testid="stMarkdownContainer"] hr {
        margin: 8px 0 !important;
        border: none !important;
        border-top: 1px solid #E2E8F0 !important;
    }

    /* Executive Deck Result Card & Structured KPI Strip */
    .deck-result-card {
        background: #FFFFFF !important;
        border: 1px solid var(--th-border) !important;
        border-radius: 10px !important;
        box-shadow: 0 1px 4px rgba(12, 74, 110, 0.04) !important;
        padding: 16px 20px !important;
        margin-bottom: 12px !important;
    }
    .deck-title-bar {
        display: flex !important;
        justify-content: space-between !important;
        align-items: center !important;
        flex-wrap: wrap !important;
        gap: 8px !important;
        margin-bottom: 12px !important;
        padding-bottom: 10px !important;
        border-bottom: 1px solid var(--th-primary-100) !important;
    }
    .deck-name {
        font-size: 1.02rem !important;
        font-weight: 700 !important;
        color: var(--th-primary-dark) !important;
        word-break: break-all !important;
    }
    .kpi-strip {
        display: flex !important;
        flex-wrap: wrap !important;
        gap: 10px !important;
    }
    .kpi-chip {
        padding: 8px 14px !important;
        border-radius: 8px !important;
        display: flex !important;
        flex-direction: column !important;
        min-width: 110px !important;
        flex: 1 1 0px !important;
    }
    .kpi-label {
        font-size: 0.68rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.05em !important;
        text-transform: uppercase !important;
        margin-bottom: 2px !important;
    }
    .kpi-val {
        font-size: 1.25rem !important;
        font-weight: 800 !important;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif !important;
        line-height: 1.2 !important;
    }
    .kpi-neutral {
        background: var(--th-bg) !important;
        border: 1px solid var(--th-border) !important;
    }
    .kpi-neutral .kpi-label { color: var(--th-text-muted) !important; }
    .kpi-neutral .kpi-val { color: var(--th-primary-dark) !important; }

    .kpi-success {
        background: #F0FDF4 !important;
        border: 1px solid #BBF7D0 !important;
    }
    .kpi-success .kpi-label { color: #166534 !important; }
    .kpi-success .kpi-val { color: #15803D !important; }

    .kpi-danger {
        background: var(--th-danger-bg) !important;
        border: 1px solid #FECACA !important;
    }
    .kpi-danger .kpi-label { color: #991B1B !important; }
    .kpi-danger .kpi-val { color: #DC2626 !important; }

    /* Compact 4-Pill KPI Strip & Semantic Surface Helpers */
    .th-kpi-strip {
        display: grid !important;
        grid-template-columns: repeat(4, minmax(0, 1fr)) !important;
        gap: 8px !important;
        margin: 6px 0 10px 0 !important;
    }
    .th-kpi-pill {
        background: var(--th-surface) !important;
        border: 1px solid var(--th-border) !important;
        border-radius: 10px !important;
        padding: 7px 11px !important;
        display: flex !important;
        align-items: center !important;
        justify-content: space-between !important;
        gap: 8px !important;
        min-width: 0 !important;
    }
    .th-kpi-pill-lbl {
        font-size: 0.72rem !important;
        font-weight: 700 !important;
        color: var(--th-text-muted) !important;
        white-space: nowrap !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
    }
    .th-kpi-pill-val {
        font-size: 0.94rem !important;
        font-weight: 800 !important;
        color: var(--th-primary-dark) !important;
        white-space: nowrap !important;
    }
    .th-kpi-pill.is-ok .th-kpi-pill-val { color: #16A34A !important; }
    .th-kpi-pill.is-warn .th-kpi-pill-val { color: #D97706 !important; }
    .th-kpi-pill.is-bad .th-kpi-pill-val { color: #DC2626 !important; }
    @media (max-width: 768px) {
        .th-kpi-strip {
            grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
            gap: 6px !important;
        }
    }

    /* Subtle professional micro-animations (pure animations, preserving exact site colors) */
    @keyframes fadeInUp {
        from {
            opacity: 0;
            transform: translateY(6px);
        }
        to {
            opacity: 1;
            transform: translateY(0);
        }
    }
    @keyframes thOnlinePulse {
        0%, 100% { box-shadow: 0 0 0 0 rgba(34, 197, 94, 0.55); transform: scale(1); }
        50% { box-shadow: 0 0 0 5px rgba(34, 197, 94, 0); transform: scale(1.08); }
    }
    @keyframes thToastIn {
        from { opacity: 0; transform: translateX(18px); }
        to { opacity: 1; transform: translateX(0); }
    }
    @keyframes thGlassSweep {
        0% { background-position: -180% 0; }
        100% { background-position: 220% 0; }
    }
    .sb-online-dot {
        width: 9px !important;
        height: 9px !important;
        border-radius: 50% !important;
        background: #22C55E !important;
        border: 1.5px solid #FFFFFF !important;
        animation: thOnlinePulse 2s ease-in-out infinite !important;
    }
    [data-testid="stToast"] {
        animation: thToastIn 0.22s ease-out both !important;
    }
    button[data-baseweb="tab"] {
        transition: color var(--th-transition-fast), border-color var(--th-transition-fast), background var(--th-transition-fast) !important;
    }
    .th-banner-shimmer {
        background-image: linear-gradient(110deg, transparent 35%, rgba(255, 255, 255, 0.65) 50%, transparent 65%);
        background-size: 220% 100%;
        animation: thGlassSweep 1.3s ease-out 1;
    }
    @keyframes thTopSweep {
        0% { background-position: 200% 0; }
        100% { background-position: -200% 0; }
    }
    @keyframes thSpinnerRing {
        to { transform: rotate(360deg); }
    }
    /* Smooth Ocean Teal animated top bar during portal switches & reruns */
    [data-testid="stAppViewContainer"]:has([data-testid="stStatusWidget"])::before {
        content: "";
        position: fixed;
        top: 0;
        left: 0;
        right: 0;
        height: 3px;
        z-index: 999999;
        background: linear-gradient(90deg, var(--th-primary-100) 0%, #38BDF8 35%, var(--th-primary) 50%, #38BDF8 65%, var(--th-primary-100) 100%);
        background-size: 200% 100%;
        animation: thTopSweep 1.15s linear infinite;
    }
    [data-testid="stStatusWidget"] {
        background: var(--th-bg) !important;
        border: 1px solid var(--th-border) !important;
        border-radius: 999px !important;
        padding: 2px 10px !important;
        color: var(--th-primary-dark) !important;
        box-shadow: 0 2px 8px rgba(14, 116, 144, 0.12) !important;
    }
    [data-testid="stSpinner"] > div > i,
    [data-testid="stSpinner"] svg {
        border-top-color: var(--th-primary) !important;
        animation: thSpinnerRing 0.85s linear infinite !important;
    }
    [data-testid="stSpinner"] {
        background: linear-gradient(135deg, var(--th-bg) 0%, #FFFFFF 100%) !important;
        border: 1px solid var(--th-border) !important;
        border-radius: 10px !important;
        padding: 10px 14px !important;
        color: var(--th-primary-dark) !important;
        font-weight: 600 !important;
    }
    button[kind="primary"] {
        position: relative !important;
        overflow: hidden !important;
        background: linear-gradient(135deg, #0E7490 0%, #0891B2 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid var(--th-primary) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    button[kind="primary"]::after {
        content: "";
        position: absolute;
        top: 0;
        left: -75%;
        width: 50%;
        height: 100%;
        background: linear-gradient(90deg, transparent, rgba(255, 255, 255, 0.24), transparent);
        transform: skewX(-22deg);
        transition: left 0.45s ease;
        pointer-events: none;
    }
    button[kind="primary"]:hover::after {
        left: 130%;
    }
    button[kind="primary"]:hover {
        background: linear-gradient(135deg, #155E75 0%, #0E7490 100%) !important;
        color: #FFFFFF !important;
        transform: translateY(-1.5px) !important;
        box-shadow: 0 4px 12px rgba(14, 116, 144, 0.28) !important;
    }
    button[kind="secondary"] {
        border: 1px solid var(--th-border-strong) !important;
        color: var(--th-primary-dark) !important;
        background: #FFFFFF !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    button[kind="secondary"]:hover {
        background-color: var(--th-bg) !important;
        border-color: var(--th-primary) !important;
        color: #083344 !important;
        transform: translateY(-1.5px) !important;
        box-shadow: 0 4px 10px rgba(14, 116, 144, 0.08) !important;
    }
    [data-testid="stFileUploaderDropzone"] {
        transition: transform 0.2s ease, border-color 0.2s ease, box-shadow 0.2s ease !important;
        background: var(--th-bg) !important;
        border: 2px dashed var(--th-border) !important;
        border-radius: 8px !important;
    }
    [data-testid="stFileUploaderDropzone"]:hover {
        transform: translateY(-2px) !important;
        border-color: var(--th-primary) !important;
        box-shadow: 0 6px 14px rgba(14, 116, 144, 0.1) !important;
    }

    /* Responsive App-Like Mobile Layout (320px / 360px / 390px) */
    @media (max-width: 768px) {
        header, header[data-testid="stHeader"] {
            height: 52px !important;
            min-height: 52px !important;
            background: rgba(240, 249, 255, 0.92) !important;
            backdrop-filter: blur(10px) !important;
            -webkit-backdrop-filter: blur(10px) !important;
            border-bottom: 1px solid var(--th-border) !important;
        }
        header[data-testid="stHeader"]::after {
            content: "Telecom Hub";
            position: fixed;
            top: 0;
            left: 16px;
            height: 52px;
            display: flex;
            align-items: center;
            font-size: 0.98rem;
            font-weight: 800;
            letter-spacing: -0.01em;
            color: var(--th-primary-dark);
            pointer-events: none;
        }
        [data-testid="stAppViewContainer"]:has(section[data-testid="stSidebar"]) header[data-testid="stHeader"]::after {
            left: 56px;
        }
        [data-testid="stExpandSidebarButton"],
        button[data-testid="stExpandSidebarButton"],
        header [data-testid="stExpandSidebarButton"] {
            top: 8px !important;
            left: 10px !important;
        }
        section[data-testid="stSidebar"][aria-expanded="true"],
        [data-testid="stSidebar"][aria-expanded="true"] {
            width: 280px !important;
            min-width: 260px !important;
            max-width: 84vw !important;
            box-shadow: 8px 0 28px rgba(15, 23, 42, 0.22) !important;
        }
        .main-title {
            font-size: 1.24rem !important;
            line-height: 1.25 !important;
            margin-bottom: 0.35rem !important;
        }
        section[data-testid="stMain"] [data-testid="stHorizontalBlock"] {
            gap: 0.55rem !important;
        }
        section[data-testid="stMain"] [data-testid="stColumn"]:empty,
        section[data-testid="stMain"] [data-testid="stColumn"]:not(:has([data-testid])) {
            display: none !important;
        }
        button[kind="primary"],
        button[kind="secondary"],
        [data-testid="stDownloadButton"] button,
        [data-testid="stPopover"] button {
            min-height: 44px !important;
            font-size: 0.88rem !important;
            border-radius: 10px !important;
        }
        .stApp input,
        .stApp textarea,
        .stApp [data-baseweb="select"] > div {
            font-size: 16px !important;
            border-radius: 10px !important;
        }
        [data-testid="stVerticalBlockBorderWrapper"],
        [data-testid="stLayoutWrapper"] > [data-testid="stVerticalBlock"][style*="border"],
        .deck-result-card {
            padding: 12px 12px !important;
            border-radius: 12px !important;
        }
        .deck-name {
            font-size: 0.92rem !important;
        }
        .kpi-strip {
            gap: 8px !important;
        }
        .kpi-chip {
            flex: 1 1 calc(50% - 4px) !important;
            min-width: 115px !important;
            padding: 7px 10px !important;
        }
        .kpi-val {
            font-size: 1.05rem !important;
        }
        [role="tablist"] {
            overflow-x: auto !important;
            flex-wrap: nowrap !important;
            scrollbar-width: none !important;
            -webkit-overflow-scrolling: touch !important;
            gap: 4px !important;
        }
        [role="tablist"]::-webkit-scrollbar {
            display: none !important;
        }
        button[data-baseweb="tab"] {
            white-space: nowrap !important;
            flex-shrink: 0 !important;
            font-size: 0.84rem !important;
            padding: 8px 10px !important;
        }
        section[data-testid="stMain"] div[role="radiogroup"] {
            width: 100% !important;
            display: flex !important;
            overflow-x: auto !important;
            flex-wrap: nowrap !important;
            scrollbar-width: none !important;
        }
        section[data-testid="stMain"] div[role="radiogroup"] label {
            flex: 1 0 auto !important;
            text-align: center !important;
            white-space: nowrap !important;
            font-size: 0.82rem !important;
            padding: 7px 10px !important;
        }
        [data-testid="stDataFrame"],
        [data-testid="stTable"] {
            max-width: 100% !important;
            overflow-x: auto !important;
        }
    }
</style>
""", unsafe_allow_html=True)

# ----------------- AUTHENTICATION CHECK (Strict 3-state gate: PENDING -> RESTORE/AUTHED -> ANON) -----------------
if "pending_totp_user" not in st.session_state:
    st.session_state.pending_totp_user = None

if "email_otp_sent_for" not in st.session_state:
    st.session_state.email_otp_sent_for = None


def _render_login_box():
    """Renders existing Password + Authy 2FA Login UI. Returns (user_dict, new_token) upon passing 2FA."""
    login_c1, login_c2, login_c3 = st.columns([1, 1.8, 1])
    with login_c2:
        st.markdown(f"""
        <div style="background: radial-gradient(circle at top right, rgba(224,242,254,0.65), rgba(255,255,255,0.96) 65%); backdrop-filter: blur(8px); padding: 26px 30px; border-radius: 14px; border: 1.5px solid var(--th-border); box-shadow: var(--th-shadow-lg); margin-top: 24px; margin-bottom: 18px;">
            <div style="text-align: center; margin-bottom: 16px;">
                <img src="{_BRAND_LOGO_IMG}" alt="Telecom Hub" style="width: 58px; height: 58px; border-radius: 14px; box-shadow: 0 6px 16px rgba(14, 116, 144, 0.28); margin-bottom: 8px; display: inline-block; object-fit: cover;" />
                <div style="font-size: 1.55rem; font-weight: 800; color: #0C4A6E; margin-top: 2px;">Telecom Hub Portal</div>
                <div style="font-size: 0.86rem; color: var(--th-text-muted);">Authorized access with Password + Authy 2FA.</div>
            </div>
        """, unsafe_allow_html=True)

        # Check if user is in Step 2 (Authy / Authenticator Code)
        if st.session_state.pending_totp_user is not None:
            pending = st.session_state.pending_totp_user
            st.markdown(f"#### 📱 Step 2: Authy Verification")
            st.info(f"User: **{pending['name']}** (`{pending['username']}`)")
            st.caption("Enter the current 6-digit verification code from Admin's Authy app:")

            totp_input = st.text_input("6-Digit Authy Code", max_chars=6, key="login_totp", placeholder="e.g. 123456")
            st.write("")

            c_btn1, c_btn2 = st.columns([1.5, 1])
            if c_btn1.button("🚀 Verify & Log In", type="primary", use_container_width=True):
                if totp_input and len(totp_input.strip()) == 6:
                    ok_t, session_data = am.complete_totp_login(pending, totp_input, user_agent=_current_request_ua())
                    if ok_t:
                        new_tok = auth_gate.create_session(session_data)
                        session_data["token"] = new_tok
                        st.session_state.pending_totp_user = None
                        st.markdown("</div>", unsafe_allow_html=True)
                        return session_data, new_tok
                    else:
                        st.error(session_data)
                else:
                    st.warning("Please enter a valid 6-digit code.")

            if c_btn2.button("⬅️ Back", use_container_width=True):
                st.session_state.pending_totp_user = None
                st.rerun()

        else:
            tab_login, tab_forgot = st.tabs(["🔑 Sign In", "❓ Forgot Password"])

            with tab_login:
                u_name = st.text_input("Username", key="login_u", placeholder="e.g. kaif")
                p_word = st.text_input("Password", type="password", key="login_p", placeholder="Enter your password")
                st.write("")
                if st.button("👉 Continue to Authy 2FA", type="primary", use_container_width=True):
                    if u_name and p_word:
                        ok_cred, res_cred = am.verify_credentials(u_name, p_word)
                        if ok_cred:
                            st.session_state.pending_totp_user = res_cred
                            st.rerun()
                        else:
                            st.error(res_cred)
                    else:
                        st.warning("Both Username and Password are required.")

            with tab_forgot:
                st.markdown("**Choose Password Reset Option:**")
                reset_opt = st.radio(
                    "Select Method:",
                    ["👤 Option 1: Request Admin to Reset Password", f"📧 Option 2: Reset via OTP to {am.ADMIN_EMAIL}"],
                    label_visibility="collapsed"
                )

                if "Option 1" in reset_opt:
                    st.caption("Your password reset request will be submitted directly to Admin for approval:")
                    req_u = st.text_input("Your Username", key="req_u_admin")
                    req_note = st.text_area("Note / Reason for Admin", placeholder="e.g. Forgot my password, please reset.", key="req_note_admin")
                    if st.button("📩 Send Request to Admin", use_container_width=True, type="primary"):
                        if req_u:
                            ok_req, msg_req = am.request_password_reset(req_u, req_note)
                            if ok_req:
                                st.success(msg_req)
                            else:
                                st.error(msg_req)
                        else:
                            st.warning("Please enter your username.")

                else:
                    st.caption(f"A 6-digit verification OTP will be sent to Admin email (`{am.ADMIN_EMAIL}`):")
                    otp_u = st.text_input("Your Username", key="otp_u_email")
                    
                    if st.button("📤 Send OTP to Email", use_container_width=True):
                        if otp_u:
                            ok_o, msg_o, code_val = am.generate_email_otp(otp_u)
                            if ok_o:
                                st.session_state.email_otp_sent_for = otp_u
                                st.success(msg_o)
                            else:
                                st.error(msg_o)
                        else:
                            st.warning("Please enter your username first.")

                    if st.session_state.email_otp_sent_for:
                        st.divider()
                        st.markdown(f"**Reset Password for `{st.session_state.email_otp_sent_for}`:**")
                        user_entered_otp = st.text_input("Enter 6-digit OTP received on email:", max_chars=6, key="entered_otp")
                        new_p_input = st.text_input("Enter New Password:", type="password", key="new_p_input")
                        
                        if st.button("✅ Verify OTP & Save New Password", type="primary", use_container_width=True):
                            if user_entered_otp and new_p_input:
                                ok_v, msg_v = am.verify_email_otp(st.session_state.email_otp_sent_for, user_entered_otp)
                                if ok_v:
                                    am.update_password(st.session_state.email_otp_sent_for, new_p_input)
                                    st.session_state.email_otp_sent_for = None
                                    st.success("🎉 Password changed successfully! You can now log in with your new password.")
                                    time.sleep(1.5)
                                    st.rerun()
                                else:
                                    st.error(msg_v)
                            else:
                                st.warning("Both OTP and New Password are required.")

        st.markdown("</div>", unsafe_allow_html=True)
    return None, None


# [auth-stability-patch v1] -- lets auth_gate restore a signed session after restart/redeploy
def _auth_gate_user_loader(username):
    uname_low = str(username or "").strip().lower()
    if not uname_low:
        return None
    db = None
    for _attempt in range(3):
        try:
            with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "users_db.json"), "r", encoding="utf-8") as _f:
                db = json.load(_f)
            break
        except Exception:
            time.sleep(0.15)
    users = (db.get("users", db) if isinstance(db, dict) else None)
    rec = users.get(uname_low) if isinstance(users, dict) else None
    if rec is None:
        if uname_low == "kaif":
            return {"username": "kaif", "name": "Kaif", "role": "super_admin", "email": "", "avatar": ""}
        return None
    if rec.get("status", "active") != "active" or rec.get("active", True) is False or rec.get("disabled", False):
        return None
    return {
        "username": rec.get("username", uname_low),
        "name": rec.get("name", uname_low),
        "role": "super_admin" if uname_low == "kaif" else str(rec.get("role") or "user").strip().lower(),
        "email": rec.get("email", ""),
        "avatar": rec.get("avatar", ""),
    }


@st.cache_resource
def _boot_daily_summary_before_auth():
    """Starts the daily 8 PM IST scheduler on always-on server even before any user logs in."""
    try:
        mode = str(em.get_secret_value("DAILY_SUMMARY_SCHEDULER", "") or "").strip().lower()
        enabled = (mode == "on") or (mode != "off" and os.name == "nt")
        if not enabled:
            return False
        return em.start_daily_summary_scheduler()
    except Exception:
        return False


_boot_daily_summary_before_auth()

auth_gate.set_user_loader(_auth_gate_user_loader)

st.session_state.user = auth_gate.auth_gate(_render_login_box)

# User is authenticated — refresh role, name, avatar & active status live from users_db.json
def _load_users_db_safe():
    db_p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "users_db.json")
    try:
        with open(db_p, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def _lookup_user_record(db, username):
    if db is None or not username:
        return None
    uname_low = str(username).strip().lower()
    if isinstance(db, dict):
        users = db.get("users", db)
        if isinstance(users, dict):
            return users.get(uname_low) or users.get(username)
        db = users
    if isinstance(db, list):
        for u in db:
            if isinstance(u, dict) and str(u.get("username", "")).strip().lower() == uname_low:
                return u
    return None


def get_fresh_user_record(username):
    u = _lookup_user_record(_load_users_db_safe(), username)
    if not u:
        return None
    if u.get("status", "active") != "active" or u.get("active", True) is False or u.get("disabled", False):
        return None
    return u


def get_fresh_role(username):
    u = get_fresh_user_record(username)
    if not u:
        return None
    uname_low = str(username or "").strip().lower()
    r = str(u.get("role") or "user").strip().lower()
    return "super_admin" if uname_low == "kaif" else r


def role_flags(cu):
    uname_low = str((cu or {}).get("username") or "").strip().lower()
    user_role = str((cu or {}).get("role") or "user").strip().lower()
    s_admin = (uname_low == "kaif" or user_role == "super_admin")
    adm = s_admin or (user_role == "admin")
    return s_admin, adm


def can_replace_sheet(role, key):
    r = str(role or "user").strip().lower()
    if r == "super_admin":
        return key in bm.SHEET_REGISTRY
    if r == "admin":
        return key in ADMIN_ALLOWED_SHEET_KEYS
    return False


ADMIN_ALLOWED_SHEET_KEYS = set(bm.SHEET_REGISTRY.keys())
STALE_SESSION_RESULT_KEYS = (
    "billing_portal_results",
    "processed_results",
    "elapsed_time",
    "cust_tab2_results",
    "unprocessed_results",
    "vendor_audit_results",
)


def _get_secret(name, default=None):
    val = os.environ.get(name, "").strip()
    if not val:
        try:
            val = str(st.secrets.get(name, "")).strip()
        except Exception:
            val = ""
    return val if val else default


def github_configured():
    return bool(_get_secret("GITHUB_TOKEN"))


UPLOADS_OFF_MESSAGE = (
    "Uploads are off on this link because GITHUB_TOKEN is not set here. "
    "Upload the sheet on the link that has GITHUB_TOKEN; it reaches this link automatically within about 5 minutes."
)


def _gh_api(method, url, token, json_body=None):
    import urllib.request, urllib.error, json as _json
    data = _json.dumps(json_body).encode("utf-8") if json_body is not None else None
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "Kaif-Telecom-Portal",
    }
    if data is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            raw = resp.read().decode("utf-8")
            return _json.loads(raw) if raw else {}
    except urllib.error.HTTPError as he:
        err_txt = ""
        try:
            err_txt = he.read().decode("utf-8", errors="replace")[:300]
        except Exception:
            pass
        raise RuntimeError(f"GitHub HTTP {he.code} on {method} {url.split('/repos/')[-1]}: {err_txt}")


def _ensure_github_branch(base, token, target_branch, fallback_branch="main"):
    try:
        return _gh_api("GET", f"{base}/git/ref/heads/{target_branch}", token)
    except RuntimeError as ex:
        if "HTTP 404" not in str(ex) or target_branch == fallback_branch:
            raise
        src_ref = _gh_api("GET", f"{base}/git/ref/heads/{fallback_branch}", token)
        src_sha = src_ref["object"]["sha"]
        return _gh_api("POST", f"{base}/git/refs", token, {"ref": f"refs/heads/{target_branch}", "sha": src_sha})


import logging

_AUTH_SECURITY_LOG = logging.getLogger("telecom_portal.security")
COSMETIC_KEYS_WHITELIST = frozenset({"avatar", "name", "display_name"})
DATA_BRANCH_ALLOWED_BASENAMES = frozenset({"user_cosmetics.json", "email_config.json", "daily_download_log.json"})
DATA_BRANCH_FORBIDDEN_KEYS = frozenset({"role", "password", "password_hash", "totp_secret", "app_password", "smtp_password", "secret", "token"})
USER_COSMETICS_JSON = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "user_cosmetics.json")


def _write_sanitized_cosmetics_file() -> str:
    """Writes ONLY cosmetic keys (avatar, display_name) for known users to templates/user_cosmetics.json."""
    db = _load_users_db_safe() or {}
    payload = {"users": {}}
    for uname, rec in (db.get("users") or {}).items():
        if isinstance(rec, dict):
            entry = {}
            if rec.get("avatar"):
                entry["avatar"] = str(rec["avatar"]).strip()
            disp = rec.get("display_name") or rec.get("name")
            if disp:
                entry["display_name"] = str(disp).strip()
            if entry:
                payload["users"][str(uname).strip().lower()] = entry
    bm._atomic_write_json(USER_COSMETICS_JSON, payload)
    return USER_COSMETICS_JSON


def _validate_data_branch_payload_safe(paths):
    """Hard security barrier: blocks users_db.json or any secret/role field from ever reaching branch='data'."""
    for p in paths:
        if not p:
            continue
        bname = os.path.basename(str(p)).lower()
        if bname not in DATA_BRANCH_ALLOWED_BASENAMES:
            raise PermissionError(f"Blocked push of non-cosmetic file '{bname}' to data branch.")
        if os.path.exists(p):
            try:
                raw_obj = json.loads(open(p, "r", encoding="utf-8").read())
            except Exception as ex:
                raise PermissionError(f"Blocked unreadable data-branch file '{bname}': {ex}")
            if bname == "user_cosmetics.json":
                for uname, rec in (raw_obj.get("users") or {}).items():
                    if not isinstance(rec, dict):
                        raise PermissionError(f"Invalid record structure for '{uname}' on data branch.")
                    bad_keys = set(rec.keys()) - COSMETIC_KEYS_WHITELIST
                    if bad_keys:
                        raise PermissionError(f"Blocked non-whitelisted keys {sorted(bad_keys)} for '{uname}' on data branch.")
            elif isinstance(raw_obj, dict):
                bad_top = set(str(k).lower() for k in raw_obj.keys()) & DATA_BRANCH_FORBIDDEN_KEYS
                if bad_top:
                    raise PermissionError(f"Blocked forbidden keys {sorted(bad_top)} in '{bname}' on data branch.")


def sync_to_github(paths, message, branch=None):
    """Pushes changed files in ONE atomic GitHub commit (data branch strictly accepts cosmetic JSON only)."""
    token = _get_secret("GITHUB_TOKEN")
    if not token:
        return {"status": "missing_token", "detail": "GITHUB_TOKEN not found in st.secrets or environment."}
    repo = _get_secret("GITHUB_REPO", "KAIF431/telecom-rate-portal")
    main_branch = _get_secret("GITHUB_BRANCH", "main")
    target_branch = branch or main_branch
    if target_branch == "data":
        _validate_data_branch_payload_safe(paths)
    base = f"https://api.github.com/repos/{repo}"
    root = os.path.dirname(os.path.abspath(__file__))
    try:
        for attempt in (1, 2):
            ref = _ensure_github_branch(base, token, target_branch, main_branch)
            head = ref["object"]["sha"]
            tree_sha = _gh_api("GET", f"{base}/git/commits/{head}", token)["tree"]["sha"]
            entries = []
            for p in paths:
                if not p or not os.path.exists(p):
                    continue
                with open(p, "rb") as f:
                    b64 = base64.b64encode(f.read()).decode("ascii")
                blob = _gh_api("POST", f"{base}/git/blobs", token, {"content": b64, "encoding": "base64"})
                rel = os.path.relpath(p, root).replace(os.sep, "/")
                entries.append({"path": rel, "mode": "100644", "type": "blob", "sha": blob["sha"]})
            if not entries:
                return {"status": "failed", "detail": "No valid files found to push."}
            tree = _gh_api("POST", f"{base}/git/trees", token, {"base_tree": tree_sha, "tree": entries})
            commit = _gh_api("POST", f"{base}/git/commits", token, {
                "message": message,
                "tree": tree["sha"],
                "parents": [head],
            })
            try:
                _gh_api("PATCH", f"{base}/git/refs/heads/{target_branch}", token, {"sha": commit["sha"]})
                return {"status": "ok", "detail": f"Saved to {repo}@{target_branch} ({commit['sha'][:7]})."}
            except RuntimeError:
                if attempt == 2:
                    raise
    except Exception as ex:
        return {"status": "failed", "detail": str(ex).replace(token, "***")}
    return {"status": "failed", "detail": "Unknown GitHub sync error."}


def merge_cosmetics_whitelisted(local_db: dict, remote_payload: dict) -> dict:
    """
    Strictly whitelisted merge from GitHub `data` branch:
    - Merges ONLY cosmetic keys (avatar, display_name, name) for EXISTING users in local_db.
    - NEVER accepts role, password, password_hash, totp_secret, username, or new user creation from data branch.
    - Logs warnings and ignores unknown users or unwhitelisted keys.
    """
    out = dict(local_db) if isinstance(local_db, dict) else {"users": {}, "reset_requests": []}
    l_users = {k: dict(v) for k, v in (out.get("users") or {}).items() if isinstance(v, dict)}
    r_users = (remote_payload.get("users") or {}) if isinstance(remote_payload, dict) else {}

    for uname, r_rec in r_users.items():
        uk = str(uname or "").strip().lower()
        if uk not in l_users:
            _AUTH_SECURITY_LOG.warning("Security: ignoring unknown user '%s' from data branch", uname)
            continue
        if not isinstance(r_rec, dict):
            _AUTH_SECURITY_LOG.warning("Security: ignoring malformed record for '%s' on data branch", uname)
            continue
        for k, v in r_rec.items():
            if k not in COSMETIC_KEYS_WHITELIST:
                _AUTH_SECURITY_LOG.warning("Security: ignoring non-whitelisted key '%s' for user '%s' from data branch", k, uname)
                continue
            if k == "avatar" and v:
                l_users[uk]["avatar"] = str(v).strip()
            elif k in ("display_name", "name") and v:
                l_users[uk]["name"] = str(v).strip()

    out["users"] = l_users
    return out


@st.cache_resource
def bootstrap_users_db_from_data_branch():
    """Fetches ONLY cosmetic profile data (avatar/display_name) from GitHub data branch once per server boot."""
    token = _get_secret("GITHUB_TOKEN")
    if not token:
        return False
    repo = _get_secret("GITHUB_REPO", "KAIF431/telecom-rate-portal")
    for candidate_path in ("templates/user_cosmetics.json", "users_db.json"):
        url = f"https://api.github.com/repos/{repo}/contents/{candidate_path}?ref=data"
        try:
            res = _gh_api("GET", url, token)
            content_b64 = res.get("content", "")
            if not content_b64:
                continue
            remote_payload = json.loads(base64.b64decode(content_b64).decode("utf-8"))
            local_db = _load_users_db_safe() or {"users": {}, "reset_requests": []}
            merged = merge_cosmetics_whitelisted(local_db, remote_payload)
            am.save_db(merged)
            return True
        except Exception:
            continue
    return False


@st.cache_resource
def bootstrap_email_data_from_branch():
    """Restores email_config.json & daily_download_log.json from GitHub data branch once per server boot."""
    token = _get_secret("GITHUB_TOKEN")
    if not token:
        return False
    repo = _get_secret("GITHUB_REPO", "KAIF431/telecom-rate-portal")
    ok_any = False
    for rel_path, target_p in (
        ("templates/email_config.json", em.EMAIL_CONFIG_JSON),
        ("templates/daily_download_log.json", em.DAILY_LOG_JSON),
    ):
        url = f"https://api.github.com/repos/{repo}/contents/{rel_path}?ref=data"
        try:
            res = _gh_api("GET", url, token)
            b64 = res.get("content", "")
            if not b64:
                continue
            payload = json.loads(base64.b64decode(b64).decode("utf-8"))
            if isinstance(payload, dict) and not (set(str(k).lower() for k in payload.keys()) & DATA_BRANCH_FORBIDDEN_KEYS):
                em._atomic_write_json(target_p, payload)
                ok_any = True
        except Exception:
            continue
    return ok_any


def _sync_email_files_bg(paths, commit_msg):
    """Best-effort async merge-and-sync of non-secret email config / daily log to data branch (never overwrites)."""
    import threading
    if not github_configured():
        return
    path_list = list(paths or [])

    def _run_merge_push():
        try:
            # Always merge remote events from the other link BEFORE pushing so 10am-2pm & 2pm-7pm never overwrite
            if any(os.path.basename(str(p)) == "daily_download_log.json" for p in path_list):
                try:
                    em.pull_shared_email_state()
                except Exception:
                    pass
            sync_to_github(path_list, commit_msg, branch="data")
        except Exception:
            pass

    threading.Thread(target=_run_merge_push, daemon=True).start()


def _on_portal_download_click(portal, item, xl_disk_path=None, csv_disk_path=None):
    """Triggered when user clicks Download: locks dedup & sends Auto-Email in background for instant 0.1s download."""
    import threading
    try:
        if not isinstance(item, dict):
            return
        xl_b = item.get("xl_bytes") or (read_disk_bytes(xl_disk_path) if xl_disk_path else b"")
        csv_b = item.get("csv_bytes") or (read_disk_bytes(csv_disk_path) if csv_disk_path else b"")
        xl_name = em.resolve_deck_xl_name(item)
        deck_id = em.compute_deck_id(portal, xl_name, xl_bytes=xl_b, csv_bytes=csv_b)
        sent_set = st.session_state.setdefault("_emailed_deck_ids", set())
        if deck_id in sent_set or item.get("_email_sent_for_id") == deck_id:
            return
        cu = st.session_state.get("user") or {}
        u_login = (cu.get("username") or "kaif").strip().lower()
        u_disp = (cu.get("name") or u_login).strip()
        # Pre-read SMTP secret on the main Streamlit thread because worker threads lack ScriptRunContext
        smtp_pw_snap = (
            _get_secret("SMTP_PASSWORD")
            or _get_secret("EMAIL_APP_PASSWORD")
            or _get_secret("GMAIL_APP_PASSWORD")
            or ""
        )
        # Optimistically lock this deck in session so double-clicks never double-send while SMTP runs async
        sent_set.add(deck_id)
        item["_email_sent_for_id"] = deck_id
        item_copy = {k: v for k, v in item.items() if k not in ("df_clean", "xl_bytes", "csv_bytes")}

        def _bg_dispatch():
            try:
                res = em.dispatch_download_email_once(
                    portal, item_copy, u_login, u_disp, xl_bytes=xl_b, csv_bytes=csv_b, smtp_password=smtp_pw_snap
                )
                if res.get("status") in ("error", "missing_password"):
                    logging.getLogger("telecom_portal").warning(
                        "Auto-Email failed (%s) for %s [%s]: %s",
                        res.get("status"), xl_name, portal, res.get("detail", ""),
                    )
                if res.get("log_changed"):
                    try:
                        em.pull_shared_email_state()
                    except Exception:
                        pass
                    sync_to_github([em.DAILY_LOG_JSON], f"Log {portal} download by {u_login}", branch="data")
            except Exception as _bg_ex:
                logging.getLogger("telecom_portal").warning("Auto-Email hook error for %s: %s", xl_name, _bg_ex)

        threading.Thread(target=_bg_dispatch, daemon=True).start()
    except Exception as ex:
        st.session_state["_em_flash_notice"] = ("warning", f"⚠️ Sheet downloaded (email hook note: {ex})")


def _is_deck_email_locked(portal, item, xl_disk_path=None):
    if not isinstance(item, dict):
        return False
    xl_name = em.resolve_deck_xl_name(item, default="")
    if item.get("_email_sent_for_id") and item.get("_email_sent_for_id") in st.session_state.get("_emailed_deck_ids", set()):
        return True
    xl_b = item.get("xl_bytes")
    if not xl_b and xl_disk_path:
        xl_b = read_disk_bytes(xl_disk_path)
    if xl_b and xl_name:
        did = em.compute_deck_id(portal, xl_name, xl_bytes=xl_b)
        return did in st.session_state.get("_emailed_deck_ids", set()) or em.is_deck_emailed(did)
    return False


def refresh_current_user_role():
    """Live-syncs current user's role/name/avatar from users_db.json on every rerun."""
    cu = st.session_state.get("user")
    if not cu or not isinstance(cu, dict):
        return cu or {}
    uname = (cu.get("username") or "").strip().lower()
    rec = get_fresh_user_record(uname)
    if rec is None and _load_users_db_safe() is None:
        # users_db.json momentarily unreadable (being rewritten): never log a user out for that
        return cu
    if rec is None:
        if uname != "kaif":
            clear_current_session()
            st.warning("Your account is no longer active. Please log in again.")
            st.stop()
        return cu
    fresh_role = "super_admin" if uname == "kaif" else str(rec.get("role") or "user").strip().lower()
    updates = {"role": fresh_role}
    if rec.get("name"):
        updates["name"] = rec["name"]
    if rec.get("avatar"):
        updates["avatar"] = rec["avatar"]
    cu.update(updates)
    auth_gate.update_user_in_store(uname, updates)
    st.session_state["user"] = cu
    st.session_state["tp_user"] = cu
    return cu


def clear_all_caches():
    if hasattr(bm, "clear_all_module_caches"):
        bm.clear_all_module_caches()
    elif hasattr(bm, "invalidate_cache"):
        bm.invalidate_cache()
    if hasattr(brm, "invalidate_base_rate_cache"):
        brm.invalidate_base_rate_cache()
    if hasattr(core_engine, "invalidate_core_caches"):
        core_engine.invalidate_core_caches()
    elif hasattr(core_engine, "invalidate_qc_cache"):
        core_engine.invalidate_qc_cache()
    try:
        st.cache_data.clear()
    except Exception:
        pass
    g = globals()
    for _ck in ("_MASTER_SHEETS_CACHE", "_BREAKOUT_MEM_CACHE", "_DF_INDEX_CACHE", "_PULSE_MEM_CACHE", "_SPELL_MEM_CACHE"):
        if isinstance(g.get(_ck), dict):
            g[_ck].clear()
    if "_master_dest_cache" in g:
        g["_master_dest_cache"] = None
    if "_master_code_map_cache" in g:
        g["_master_code_map_cache"] = None
    if "_master_code_map_sig" in g:
        g["_master_code_map_sig"] = None


def purge_stale_session_results():
    # Clean any temporary disk outputs from Billing Portal before dropping results
    for res_item in (st.session_state.get("billing_portal_results") or []):
        for p_k in ("xl_disk_p", "csv_disk_p", "base_disk_p"):
            dp = res_item.get(p_k) if isinstance(res_item, dict) else None
            if dp and os.path.exists(dp):
                try:
                    os.remove(dp)
                except OSError:
                    pass
    for k in list(st.session_state.keys()):
        if any(k == p or str(k).startswith(p) for p in STALE_SESSION_RESULT_KEYS):
            del st.session_state[k]


def global_sync_guard():
    """Runs on every rerun for all users & admins; keeps every session synced to disk/manifest."""
    if hasattr(bm, "reconcile_if_needed"):
        bm.reconcile_if_needed()
    token = bm.global_token() if hasattr(bm, "global_token") else ""
    seen = st.session_state.get("_seen_sheet_token")
    if seen is None:
        st.session_state["_seen_sheet_token"] = token
    elif seen != token:
        clear_all_caches()
        purge_stale_session_results()
        man = bm.read_manifest() if hasattr(bm, "read_manifest") else {}
        st.session_state["_seen_sheet_token"] = token
        st.session_state["_sync_notice"] = (
            f"Updated **{man.get('last_changed_label', 'a master sheet')}** "
            f"(by `{man.get('updated_by', 'admin')}`) is now live across all portals & formats!"
        )
    notice = st.session_state.pop("_sync_notice", None)
    if notice:
        st.info(f"🔄 {notice}")


if hasattr(bm, "file_signature"):
    bootstrap_users_db_from_data_branch()
    bootstrap_email_data_from_branch()


@st.cache_resource
def _start_daily_summary_scheduler_once():
    """
    Sends the daily summary email from inside the app at the saved IST time.
    Runs on the always-on Windows server only (Streamlit Cloud sleeps and would double-send).
    Override with env/secret DAILY_SUMMARY_SCHEDULER = on / off.
    """
    mode = str(_get_secret("DAILY_SUMMARY_SCHEDULER", "") or "").strip().lower()
    enabled = (mode == "on") or (mode != "off" and os.name == "nt")
    if not enabled:
        return False
    return em.start_daily_summary_scheduler(
        on_sent=lambda: _sync_email_files_bg([em.DAILY_LOG_JSON], "Daily summary sent automatically")
    )


try:
    _start_daily_summary_scheduler_once()
except Exception as _sched_ex:
    logging.getLogger("telecom_portal").warning("Daily summary scheduler did not start: %s", _sched_ex)


@st.cache_resource
def _start_sheet_sync_once():
    """
    Keeps the official master sheets identical to GitHub main on every link (every 5 minutes).
    Turn off with env/secret SHEET_SYNC_FROM_GITHUB = off.
    """
    import sheet_sync
    return sheet_sync.start_background_sync(
        has_token=github_configured(),
        mode=_get_secret("SHEET_SYNC_FROM_GITHUB", ""),
    )


try:
    _start_sheet_sync_once()
except Exception as _sync_ex:
    logging.getLogger("telecom_portal").warning("Sheet sync did not start: %s", _sync_ex)

_em_notice = st.session_state.pop("_em_flash_notice", None)
if isinstance(_em_notice, tuple) and len(_em_notice) == 2:
    if _em_notice[0] == "success":
        st.toast(_em_notice[1])
    else:
        st.toast(_em_notice[1])

current_user = refresh_current_user_role() or {}
u_name = (current_user.get("username") or "kaif").strip().lower()
user_role = (current_user.get("role") or "user").strip().lower()

# 3-Role Hierarchy: Super Admin (Kaif), Admin, User
is_super_admin, is_admin = role_flags(current_user)
is_user = True
active_member = current_user.get("name", "Kaif")
global_sync_guard()

# Restore active portal strictly from this tab's validated token in auth_gate._store()
active_tok = st.session_state.get("tp_tok") or st.session_state.get("active_token")
if active_tok and "current_portal_choice" not in st.session_state:
    st.session_state["current_portal_choice"] = _restore_saved_portal_for_token(active_tok)


@st.cache_data(show_spinner=False, max_entries=24)
def _read_template_cached(path, mtime_ns, size, sha):
    if path and os.path.exists(path):
        try:
            with open(path, "rb") as f:
                return f.read()
        except Exception:
            pass
    return b""


def _resolve_template_path(filename_or_key):
    if filename_or_key in bm.SHEET_REGISTRY:
        return bm.path_for(filename_or_key), bm.SHEET_REGISTRY[filename_or_key]["file"]
    return os.path.join(TEMPLATE_DIR, filename_or_key), filename_or_key


def get_signed_template_file(filename_or_key):
    """Returns (bytes, sig_dict, canonical_filename) keyed by live disk sha256."""
    p, canonical_fn = _resolve_template_path(filename_or_key)
    sig = bm.file_signature(p)
    data = _read_template_cached(p, sig["mtime"], sig["size"], sig["sha256"]) if sig["sha256"] else b""
    return data, sig, canonical_fn


def safe_get_master_excel_bytes():
    data, sig, _ = get_signed_template_file("country_billing")
    if data and len(data) > 64:
        return data, sig
    try:
        if hasattr(bm, "get_master_excel_bytes"):
            b = bm.get_master_excel_bytes()
            if b and len(b) > 64:
                return b, {"sha256": bm.hashlib.sha256(b).hexdigest()}
    except Exception:
        pass
    return b"", {"sha256": "missing"}


def safe_get_cc_master_bytes():
    data, sig, fn = get_signed_template_file("cc_rates")
    return (data if data and len(data) > 64 else None), fn, sig


def safe_get_cli_master_bytes():
    data, sig, fn = get_signed_template_file("cli_rates")
    return (data if data and len(data) > 64 else None), fn, sig

# ----------------- SIDEBAR NAVIGATION (MOUNTED FIRST) -----------------
with st.sidebar:
    st.markdown(f"""
    <div style="display: flex; align-items: center; gap: 10px; padding: 2px 2px 12px 2px; border-bottom: 1px solid #E2E8F0; margin-bottom: 10px;">
        <img src="{_BRAND_LOGO_IMG}" alt="TH" style="width: 36px; height: 36px; flex-shrink: 0; border-radius: 9px; box-shadow: 0 2px 8px rgba(14, 116, 144, 0.25); object-fit: cover;" />
        <div style="min-width: 0;">
            <div style="font-size: 0.96rem; font-weight: 800; color: #0F172A; line-height: 1.15; white-space: nowrap;">Telecom Hub</div>
            <div style="font-size: 0.68rem; font-weight: 600; color: #64748B; white-space: nowrap;">Rate &amp; Billing Console</div>
        </div>
    </div>
    <div style="font-size: 0.66rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.08em; color: #94A3B8; margin: 2px 2px 4px 2px;">Portals</div>
    """, unsafe_allow_html=True)

    sidebar_portals = ["Vendor Portal", "Customer Portal", "Billing Portal", "TH Connect"]
    if is_super_admin:
        sidebar_portals.append("Super Admin")

    if "current_portal_choice" not in st.session_state:
        st.session_state["current_portal_choice"] = _restore_saved_portal_for_token(st.session_state.get("active_token"))
    cur_norm = PORTAL_LABELS.get(_portal_slug(st.session_state["current_portal_choice"]), "Vendor Portal")
    if cur_norm not in sidebar_portals:
        cur_norm = "Vendor Portal"
    st.session_state["current_portal_choice"] = cur_norm

    def sync_from_sidebar():
        chosen = st.session_state["app_active_portal_selector"]
        st.session_state["current_portal_choice"] = chosen
        _persist_active_portal(chosen)

    active_portal = st.radio(
        "Select Portal:",
        sidebar_portals,
        index=sidebar_portals.index(cur_norm),
        key="app_active_portal_selector",
        label_visibility="collapsed",
        on_change=sync_from_sidebar,
    )
    st.session_state["current_portal_choice"] = active_portal
    _persist_active_portal(active_portal)

    st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)

    # Single unified Official Templates menu (lazy-loaded toggle so ~6.2 MB files aren't sent on every click!)
    with st.expander("Official Templates", expanded=False):
        if st.checkbox("Show Template Downloads (~6 MB)", value=False, key="sb_show_official_downloads"):
            sample_live, sample_sig, _ = get_signed_template_file("vendor_sample")
            sep_live, sep_sig, _ = get_signed_template_file("separate_codes")
            qc_live, qc_sig, _ = get_signed_template_file("qc_exception")
            cc_b, cc_fn, cc_sig = safe_get_cc_master_bytes()
            cli_b, cli_fn, cli_sig = safe_get_cli_master_bytes()
            cb_live, cb_sig = safe_get_master_excel_bytes()
            _sb_manifest = bm.read_manifest()

            if sample_live:
                st.download_button(
                    label="Vendor Sample (.xlsx)",
                    data=sample_live,
                    file_name=bm.display_filename("vendor_sample", manifest=_sb_manifest),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"sb_dl_vendor_sample_{bm.sig_token(sample_sig)}",
                    use_container_width=True
                )
            if sep_live:
                st.download_button(
                    label="Separate Codes (.xls)",
                    data=sep_live,
                    file_name=bm.display_filename("separate_codes", manifest=_sb_manifest),
                    mime="application/vnd.ms-excel",
                    key=f"sb_dl_sep_codes_{bm.sig_token(sep_sig)}",
                    use_container_width=True
                )
            if qc_live:
                st.download_button(
                    label="QC Exception (.xlsx)",
                    data=qc_live,
                    file_name=bm.display_filename("qc_exception", manifest=_sb_manifest),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"sb_dl_qc_blocked_{bm.sig_token(qc_sig)}",
                    use_container_width=True
                )
            if cc_b:
                st.download_button(
                    label="CC Rates (.xlsx)",
                    data=cc_b,
                    file_name=bm.display_filename("cc_rates", manifest=_sb_manifest),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"sb_dl_cc_master_{bm.sig_token(cc_sig)}",
                    use_container_width=True
                )
            if cli_b:
                st.download_button(
                    label="CLI Rates (.xlsx)",
                    data=cli_b,
                    file_name=bm.display_filename("cli_rates", manifest=_sb_manifest),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"sb_dl_cli_master_{bm.sig_token(cli_sig)}",
                    use_container_width=True
                )
            if cb_live:
                st.download_button(
                    label="Country Billing (.xlsx)",
                    data=cb_live,
                    file_name=bm.display_filename("country_billing", manifest=_sb_manifest),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"sb_dl_country_billing_{bm.sig_token(cb_sig)}",
                    use_container_width=True
                )

    st.toggle("🌙 Dark Mode", key="th_dark_mode")

    # Grounded Sidebar Footer (User Initial + Role + Logout)
    curr_u = (current_user.get("username") or "kaif").strip().lower()
    disp_name = str(active_member or curr_u or "U").strip()
    user_initial = disp_name[0].upper() if disp_name else "U"
    role_badge_txt = "Super Admin" if is_super_admin else ("Admin" if is_admin else "User")
    role_badge_bg = "var(--th-primary-100)" if is_super_admin else ("#EEF2FF" if is_admin else "#F1F5F9")
    role_badge_fg = "#0369A1" if is_super_admin else ("#4338CA" if is_admin else "var(--th-text-muted)")

    st.markdown(f"""
    <div class="sb-profile-footer" style="background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 10px; padding: 10px 12px; margin-bottom: 4px; box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);">
        <div style="display: flex; align-items: center; gap: 10px;">
            <div style="position: relative; width: 36px; height: 36px; flex-shrink: 0; border-radius: 50%; background: linear-gradient(135deg, var(--th-primary), var(--th-primary-light)); color: #FFFFFF; font-weight: 700; font-size: 0.94rem; display: flex; align-items: center; justify-content: center;">
                {_html.escape(user_initial)}
                <span class="sb-online-dot" style="position: absolute; bottom: 2px; right: 2px;"></span>
            </div>
            <div style="overflow: hidden; min-width: 0; flex: 1;">
                <div style="font-weight: 700; font-size: 0.88rem; color: #0F172A; white-space: nowrap; text-overflow: ellipsis; overflow: hidden;">{_html.escape(disp_name)}</div>
                <span style="display: inline-block; margin-top: 2px; font-size: 0.68rem; font-weight: 700; color: {role_badge_fg}; background: {role_badge_bg}; padding: 1px 7px; border-radius: 999px;">{role_badge_txt}</span>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("Logout", key="sb_btn_logout", use_container_width=True, help="Logout from portal"):
        clear_current_session()

    if hasattr(st, "fragment"):
        @st.fragment(run_every="60s")
        def _live_sync_watcher():
            if hasattr(bm, "global_token") and bm.global_token() != st.session_state.get("_seen_sheet_token"):
                st.rerun()

        _live_sync_watcher()

# ----------------- MAIN PORTAL HEADER (Clean, Full-Width, No Badges) -----------------
_cur_slug = _portal_slug(active_portal)
if st.session_state.get("th_dark_mode"):
    st.markdown("""
    <style>
    :root {
        --th-bg: #0F172A !important;
        --th-surface: #1E293B !important;
        --th-primary: #38BDF8 !important;
        --th-primary-dark: #7DD3FC !important;
        --th-primary-light: #0EA5E9 !important;
        --th-primary-50: #0F172A !important;
        --th-primary-100: #1E293B !important;
        --th-primary-200: #334155 !important;
        --th-border: #334155 !important;
        --th-border-strong: #475569 !important;
        --th-text: #F8FAFC !important;
        --th-text-muted: #94A3B8 !important;
        --th-success-bg: #064E3B !important;
        --th-warning-bg: #451A03 !important;
        --th-danger-bg: #450A0A !important;
        --th-info-bg: #0C4A6E !important;
    }
    html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], section.main {
        background-color: #0F172A !important;
        color: #F1F5F9 !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
    }
    section[data-testid="stSidebar"], section[data-testid="stSidebar"] > div {
        background-color: #0B1120 !important;
        border-right: 1px solid #1E293B !important;
        color: #F1F5F9 !important;
    }
    section[data-testid="stSidebar"] [data-testid="stExpander"],
    section[data-testid="stSidebar"] .sb-profile-footer,
    [data-testid="stVerticalBlockBorderWrapper"],
    [data-testid="stLayoutWrapper"] > [data-testid="stVerticalBlock"][style*="border"],
    .deck-result-card {
        background-color: #1E293B !important;
        border-color: #334155 !important;
        color: #F1F5F9 !important;
    }
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] div,
    section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] span,
    section[data-testid="stSidebar"] div[role="radiogroup"] label,
    section[data-testid="stSidebar"] [data-testid="stExpander"] summary,
    .stApp .main-title,
    .stApp [data-testid="stWidgetLabel"] p,
    .stApp [data-testid="stMarkdownContainer"] > p,
    .stApp [data-testid="stMarkdownContainer"] > h1,
    .stApp [data-testid="stMarkdownContainer"] > h2,
    .stApp [data-testid="stMarkdownContainer"] > h3,
    .stApp [data-testid="stMarkdownContainer"] > h4,
    .stApp [data-testid="stMarkdownContainer"] > h5,
    .stApp [data-testid="stMarkdownContainer"] > div:not([style*="background"]) {
        color: #F1F5F9 !important;
    }
    .stApp [data-testid="stCaptionContainer"], .stApp [data-testid="stWidgetLabel"] span {
        color: #94A3B8 !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
        background-color: #1E293B !important;
        color: #38BDF8 !important;
        border-left-color: #38BDF8 !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        background-color: #162032 !important;
    }
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #FFFFFF"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background:#FFFFFF"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #F8FAFC"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background:#F8FAFC"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #F1F5F9"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background:#F1F5F9"],
    .th-kpi-pill {
        background-color: #1E293B !important;
        border-color: #334155 !important;
        color: #F1F5F9 !important;
    }
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #F0FDF4"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #DCFCE7"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #ECFDF5"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #F0FDFA"] {
        background-color: rgba(6, 78, 59, 0.55) !important;
        border-color: rgba(16, 185, 129, 0.45) !important;
        color: #A7F3D0 !important;
    }
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #FFFBEB"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #FFF7ED"] {
        background-color: rgba(120, 53, 15, 0.5) !important;
        border-color: rgba(245, 158, 11, 0.45) !important;
        color: #FDE68A !important;
    }
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #EFF6FF"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="background: #FAF5FF"] {
        background-color: rgba(12, 74, 110, 0.5) !important;
        border-color: rgba(56, 189, 248, 0.4) !important;
        color: #BAE6FD !important;
    }
    .stApp [data-testid="stMarkdownContainer"] div[style*="color: #0F172A"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #0F172A"],
    .stApp [data-testid="stMarkdownContainer"] h5[style*="color: #0F172A"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="color: #0C4A6E"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #0C4A6E"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #166534"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #15803D"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="color: #B45309"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #1E3A8A"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #1D4ED8"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #0369A1"] {
        color: #F1F5F9 !important;
    }
    .stApp [data-testid="stMarkdownContainer"] div[style*="color: #64748B"],
    .stApp [data-testid="stMarkdownContainer"] span[style*="color: #64748B"],
    .stApp [data-testid="stMarkdownContainer"] div[style*="color: #92400E"] {
        color: #CBD5E1 !important;
    }
    .stApp [data-testid="stMarkdownContainer"] code {
        background-color: #0F172A !important;
        color: #38BDF8 !important;
        border: 1px solid #334155 !important;
    }
    .stApp [data-testid="stMarkdownContainer"] hr {
        border-top-color: #334155 !important;
    }
    .stApp [data-testid="stExpander"] {
        background-color: #1E293B !important;
        border-color: #334155 !important;
        color: #F1F5F9 !important;
    }
    .stApp [data-testid="stExpander"] summary,
    .stApp [data-testid="stExpander"] summary span,
    .stApp [data-testid="stCheckbox"] label,
    .stApp [data-testid="stCheckbox"] p {
        color: #F1F5F9 !important;
    }
    .stApp [data-testid="stAlert"] {
        background-color: #1E293B !important;
        border-color: #334155 !important;
        color: #F1F5F9 !important;
    }
    .stApp [data-testid="stAlert"] p {
        color: #F1F5F9 !important;
    }
    .stApp input, .stApp textarea,
    .stApp [data-baseweb="input"], .stApp [data-baseweb="base-input"],
    .stApp [data-baseweb="select"] > div,
    .stApp [data-testid="stFileUploaderDropzone"] {
        background-color: #0F172A !important;
        border-color: #334155 !important;
        color: #F8FAFC !important;
    }
    .stApp [data-testid="stFileUploaderDropzone"] span,
    .stApp [data-testid="stFileUploaderDropzone"] small,
    .stApp [data-testid="stFileUploaderDropzone"] svg {
        color: #CBD5E1 !important;
    }
    .stApp button[kind="secondary"],
    .stApp [data-testid="stBaseButton-secondary"],
    .stApp [data-testid="stDownloadButton"] button[kind="secondary"] {
        background-color: #0F172A !important;
        border-color: #334155 !important;
        color: #E2E8F0 !important;
    }
    .stApp button[kind="secondary"]:hover {
        background-color: #334155 !important;
        border-color: #38BDF8 !important;
        color: #FFFFFF !important;
    }
    [data-testid="stPopoverBody"], [data-baseweb="popover"] > div, ul[role="listbox"] {
        background-color: #1E293B !important;
        border-color: #334155 !important;
        color: #F1F5F9 !important;
    }
    [data-testid="stPopoverBody"] * {
        color: #E2E8F0;
    }
    section[data-testid="stMain"] div[role="radiogroup"] {
        background: #0B1120 !important;
        border-color: #334155 !important;
    }
    section[data-testid="stMain"] div[role="radiogroup"] label {
        color: #94A3B8 !important;
    }
    section[data-testid="stMain"] div[role="radiogroup"] label:has(input:checked) {
        background: #1E293B !important;
        color: #38BDF8 !important;
    }
    button[data-baseweb="tab"] {
        color: #94A3B8 !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        color: #38BDF8 !important;
        border-bottom-color: #38BDF8 !important;
    }
    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        border: 1px solid #334155 !important;
        border-radius: 8px !important;
    }
    .th-kpi-pill.is-ok .th-kpi-pill-val { color: #4ADE80 !important; }
    .th-kpi-pill.is-warn .th-kpi-pill-val { color: #FBBF24 !important; }
    .th-kpi-pill.is-bad .th-kpi-pill-val { color: #F87171 !important; }
    @media (max-width: 768px) {
        header, header[data-testid="stHeader"] {
            background: rgba(15, 23, 42, 0.92) !important;
            border-bottom-color: #1E293B !important;
        }
        header[data-testid="stHeader"]::after {
            color: #F1F5F9 !important;
        }
    }
    </style>
    """, unsafe_allow_html=True)

if _cur_slug == "super_admin":
    st.markdown('<div class="main-title">👑 Super Admin</div>', unsafe_allow_html=True)
elif _cur_slug == "customer":
    st.markdown('<div class="main-title">👥 Customer Rate Standardizer</div>', unsafe_allow_html=True)
elif _cur_slug == "billing":
    st.markdown('<div class="main-title">⏱️ Billing Portal</div>', unsafe_allow_html=True)
elif _cur_slug == "team_chat":
    st.markdown("""
    <style>
    html, body, .stApp,
    [data-testid="stAppViewContainer"],
    section[data-testid="stMain"],
    section.main {
        height: 100dvh !important;
        max-height: 100dvh !important;
        overflow: hidden !important;
    }
    section[data-testid="stMain"] [data-testid="stVerticalBlock"] {
        gap: 0 !important;
        height: 100% !important;
    }
    section[data-testid="stMain"] [data-testid="stElementContainer"]:not([height="760px"]):not(:has(iframe[height="760"])):not(:has(iframe[data-testid="stIFrame"]:not([srcdoc*="d.head"]))) {
        display: none !important;
        height: 0 !important;
        margin: 0 !important;
        padding: 0 !important;
    }
    @media (min-width: 769px) {
        header[data-testid="stHeader"] {
            position: fixed !important;
            top: 0 !important;
            left: 0 !important;
            width: 64px !important;
            height: 0 !important;
            min-height: 0 !important;
            overflow: visible !important;
            padding: 0 !important;
            margin: 0 !important;
            border: none !important;
            background: transparent !important;
        }
        section[data-testid="stMain"],
        section.main {
            padding-top: 0 !important;
            margin-top: 0 !important;
        }
        .block-container,
        div[data-testid="stMainBlockContainer"],
        div.stMainBlockContainer {
            padding: 0 !important;
            margin: 0 !important;
            max-width: 100% !important;
            height: 100dvh !important;
            max-height: 100dvh !important;
            overflow: hidden !important;
        }
        [data-testid="stElementContainer"][height="760px"],
        div.element-container[height="760px"],
        [data-testid="stElementContainer"]:has(iframe[height="760"]) {
            height: 100dvh !important;
            max-height: 100dvh !important;
        }
        iframe[height="760"],
        [data-testid="stElementContainer"][height="760px"] > iframe[data-testid="stIFrame"] {
            height: 100% !important;
            min-height: 0 !important;
            width: 100% !important;
        }
    }
    @media (max-width: 768px) {
        div[data-testid="stMainBlockContainer"],
        div.stMainBlockContainer,
        .block-container {
            padding: 52px 0 0 0 !important;
            margin: 0 !important;
            max-width: 100% !important;
            height: 100dvh !important;
            max-height: 100dvh !important;
            overflow: hidden !important;
        }
        [data-testid="stElementContainer"][height="760px"],
        div.element-container[height="760px"],
        [data-testid="stElementContainer"]:has(iframe[height="760"]) {
            height: calc(100dvh - 52px) !important;
            max-height: calc(100dvh - 52px) !important;
        }
        iframe[height="760"],
        [data-testid="stElementContainer"][height="760px"] > iframe[data-testid="stIFrame"] {
            height: 100% !important;
            min-height: 0 !important;
            width: 100% !important;
        }
    }
    </style>
    """, unsafe_allow_html=True)
else:
    st.markdown('<div class="main-title">⚡ Vendor Rate Standardizer</div>', unsafe_allow_html=True)

def show_persistence_status(gh):
    if not isinstance(gh, dict):
        return
    s = gh.get("status")
    if s == "ok":
        st.success(f"☁️ Saved permanently to GitHub. {gh.get('detail', '')} Streamlit Cloud will stay updated across restarts.")
    elif s == "missing_token":
        st.warning(
            "⚠️ Sheet is LIVE now for all active users on this server, but NOT saved to GitHub: "
            "`GITHUB_TOKEN` is missing in Streamlit Secrets. Add `GITHUB_TOKEN` (repo / Contents read & write) so changes survive app restarts."
        )
    else:
        st.warning(f"⚠️ Sheet is LIVE now on this server, but GitHub push FAILED: {gh.get('detail', '')}")


def replace_official_sheet(key, data: bytes, filename: str, username: str):
    """
    Authorized global replacement: re-checks role live from users_db.json, installs exact bytes,
    rebuilds derived JSONs, invalidates all caches & stale results, and pushes atomic GitHub commit.
    """
    role = get_fresh_role(username)
    if role is None or not can_replace_sheet(role, key):
        return {"ok": False, "error": "You do not have Admin/Super Admin permission to replace this sheet."}
    try:
        res = bm.install_official_sheet(key, data, filename, updated_by=username)
    except Exception as e:
        return {"ok": False, "error": str(e)}

    clear_all_caches()
    purge_stale_session_results()
    if key == "qc_exception":
        core_engine.load_qc_exception_codes()

    label = bm.SHEET_REGISTRY[key]["label"]
    gh = sync_to_github(res["paths"], f"Admin replaced {label} ({filename}) by {username}")
    st.session_state["_seen_sheet_token"] = bm.global_token()
    return {"ok": True, "info": res.get("info") or {}, "github": gh, "label": label}


def render_all_templates_manager(section_key="main", allowed_ids=None, title_text=None, caption_text=None):
    """Clean, minimal Admin Sheet Manager: Download & Live-Replace official system sheets."""
    if title_text:
        st.markdown(f"#### {title_text}")

    if st.session_state.get("sheet_mgr_notice"):
        st.success(st.session_state["sheet_mgr_notice"])
    if st.session_state.get("sheet_mgr_gh_status"):
        show_persistence_status(st.session_state["sheet_mgr_gh_status"])

    bm_data = bm.load_master_billing()
    cb_rows_count = len(bm_data.get("code_rules", {}))
    qc_count = len(core_engine.load_qc_exception_codes())

    sheet_specs = [
        {
            "id": "country_billing",
            "title": "⏱️ Country Billing",
            "filename": "Country Billing.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "meta": f"{cb_rows_count:,} codes",
        },
        {
            "id": "qc_exception",
            "title": "📑 QC Exception",
            "filename": "QC exception Vlookup.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "meta": f"{qc_count:,} blocked",
        },
        {
            "id": "cc_rates",
            "title": "📊 CC Rates",
            "filename": "CC_Rates_Sheet_2026_02_01.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "meta": "Master A-Z CC",
        },
        {
            "id": "cli_rates",
            "title": "📊 CLI Rates",
            "filename": "CLI_Rate_sheet_2026_02_01.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "meta": "Master A-Z CLI",
        },
        {
            "id": "vendor_sample",
            "title": "📄 Vendor Sample",
            "filename": "Vendor Sample sheet.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "meta": "Template",
        },
        {
            "id": "separate_codes",
            "title": "📁 Separate Codes",
            "filename": "Separate_codes_sample_ratesheet.xls",
            "types": ["xls"],
            "mime": "application/vnd.ms-excel",
            "meta": "Template",
        },
    ]

    uploads_allowed = github_configured()
    if not uploads_allowed:
        st.info(UPLOADS_OFF_MESSAGE)
    sheet_manifest = bm.read_manifest()

    if allowed_ids is not None:
        alias_map = {"qc_vlookup": "qc_exception"}
        norm_ids = {alias_map.get(x, x) for x in allowed_ids}
        sheet_specs = [s for s in sheet_specs if s["id"] in norm_ids]

    for row_start in range(0, len(sheet_specs), 2):
        cols_pair = st.columns(2)
        for col_offset in range(2):
            if row_start + col_offset >= len(sheet_specs):
                break
            cfg = sheet_specs[row_start + col_offset]
            sid = cfg["id"]
            if not can_replace_sheet(user_role if not is_super_admin else "super_admin", sid):
                continue
            ver_key = f"ver_{sid}"
            if ver_key not in st.session_state:
                st.session_state[ver_key] = 0

            cur_bytes, cur_sig, _ = get_signed_template_file(sid)
            sig_short = bm.sig_token(cur_sig, 8)
            size_kb = (len(cur_bytes) / 1024) if cur_bytes else 0
            size_txt = f"{size_kb/1024:.1f} MB" if size_kb >= 1024 else f"{size_kb:.0f} KB"

            with cols_pair[col_offset]:
                with st.container(border=True):
                    c_hd, c_dl = st.columns([2.5, 1.3], vertical_alignment="center")
                    with c_hd:
                        shown_name = bm.display_filename(sid, manifest=sheet_manifest)
                        last_upd = bm.last_update_text(sid, manifest=sheet_manifest)
                        last_upd_html = (
                            f"<div style='color: #0F766E; font-size: 0.74rem; margin-top: 2px;'>{_html.escape(last_upd)}</div>"
                            if last_upd else ""
                        )
                        st.markdown(
                            f"<div style='font-weight: 700; color: #0F172A; font-size: 0.94rem;'>{cfg['title']}</div>"
                            f"<div style='color: #64748B; font-size: 0.74rem; margin-top: 2px;'>{_html.escape(shown_name)} · {size_txt} · {cfg['meta']}</div>"
                            f"{last_upd_html}",
                            unsafe_allow_html=True,
                        )
                    with c_dl:
                        if cur_bytes:
                            st.download_button(
                                label="📥 Download",
                                data=cur_bytes,
                                file_name=shown_name,
                                mime=cfg["mime"],
                                key=f"mgr_dl_{section_key}_{sid}_{sig_short}",
                                use_container_width=True,
                            )

                    if not uploads_allowed:
                        continue  # Download only; the message above explains why
                    up_f = st.file_uploader(
                        f"Replace {cfg['title']}",
                        type=cfg["types"],
                        key=f"mgr_up_{section_key}_{sid}_{st.session_state[ver_key]}",
                        label_visibility="collapsed",
                    )
                    if up_f is not None:
                        if st.button(f"⚡ Save & Apply {cfg['title']}", type="primary", key=f"mgr_btn_{section_key}_{sid}_{st.session_state[ver_key]}", use_container_width=True):
                            with st.spinner(f"Publishing {cfg['filename']}..."):
                                res = replace_official_sheet(sid, up_f.getvalue(), up_f.name, u_name)
                            if res["ok"]:
                                st.session_state["sheet_mgr_notice"] = f"✅ **{cfg['title']}** updated (`{up_f.name}`)."
                                st.session_state["sheet_mgr_gh_status"] = res.get("github")
                                st.session_state[ver_key] += 1
                                st.rerun()
                            else:
                                st.error(f"❌ Not replaced: {res.get('error', 'Unknown error')}")

def render_billing_rules_tab():
    render_all_templates_manager(
        section_key="vendor_admin",
        allowed_ids=["country_billing", "qc_exception", "vendor_sample", "separate_codes"],
        title_text="Vendor Admin Controls",
    )

def render_customer_master_az_tab():
    render_all_templates_manager(
        section_key="cust_admin",
        allowed_ids=["cc_rates", "cli_rates"],
        title_text="Customer Master Sheets",
    )

def render_super_admin_accounts_tabs():
    sa_tab_users, sa_tab_sheets, sa_tab_email = st.tabs([
        "👥 All Users (ID & Password)",
        "📁 Replace Master Sheet",
        "📧 Auto-Email",
    ])

    with sa_tab_users:
        if "_sa_gh_status" in st.session_state:
            show_persistence_status(st.session_state.pop("_sa_gh_status", None))
        sa_c1, sa_c2 = st.columns([3.2, 1.3], vertical_alignment="center")
        with sa_c1:
            st.markdown("#### 👥 Users")
        with sa_c2:
            if st.button("🔒 Force Logout All Devices", key="sa_btn_revoke_all_sess", use_container_width=True, help="Immediately invalidate all active sessions across everyone"):
                auth_gate.revoke_all()
                if hasattr(am, "revoke_all_sessions"):
                    am.revoke_all_sessions()
                clear_current_session()
        all_u = am.get_all_users()
        u_data = [
            {
                "Username": uk,
                "Name": uv.get("name"),
                "Password": "🔒 PBKDF2-SHA256",
                "Role": uv.get("role", "user").upper(),
                "2FA": "Authy Master (Secrets)",
                "Created At": uv.get("created_at"),
            }
            for uk, uv in all_u.items()
        ]
        st.dataframe(pd.DataFrame(u_data), use_container_width=True, hide_index=True)

        act_otp = getattr(am, 'get_last_active_otp', lambda: None)()
        if act_otp:
            st.info(f"📧 **Latest Active Email OTP:** Code: `{act_otp['otp']}` for User: `{act_otp['username']}` (Sent to: {act_otp['target_email']})")

        sa_action = st.radio(
            "User Action:",
            ["✏️ Edit Name & Role", "➕ Create New User", "🔑 Reset Password", "🗑️ Delete User"],
            horizontal=True,
            key="sa_users_action_mode",
            label_visibility="collapsed",
        )

        role_labels = {"super_admin": "👑 Super Admin", "admin": "🛡️ Admin", "user": "👤 User"}

        with st.container(border=True):
            if sa_action == "✏️ Edit Name & Role":
                selected_edit_u = st.selectbox("Select User Account:", list(all_u.keys()), key="sa_edit_u_select")
                u_info = all_u[selected_edit_u]
                ed_c1, ed_c2 = st.columns([1.6, 1.2])
                with ed_c1:
                    new_name_val = st.text_input("Full Name / Display Name:", value=u_info.get("name", ""), key=f"sa_input_edit_name_{selected_edit_u}")
                with ed_c2:
                    role_options = ["user", "admin", "super_admin"]
                    current_r = u_info.get("role", "user")
                    r_idx = role_options.index(current_r) if current_r in role_options else 0
                    new_role_val = st.selectbox("Role:", role_options, index=r_idx, format_func=lambda x: role_labels.get(x, x), key=f"sa_sel_edit_role_{selected_edit_u}")

                if st.button("💾 Save User Changes", type="primary", use_container_width=True, key=f"sa_btn_save_name_{selected_edit_u}"):
                    if new_name_val and new_name_val.strip():
                        ok_n, msg_n = am.update_user_name(selected_edit_u, new_name_val.strip())
                        if hasattr(am, "update_user_role"):
                            am.update_user_role(selected_edit_u, new_role_val)
                        auth_gate.update_user_in_store(selected_edit_u, {"name": new_name_val.strip(), "role": new_role_val})
                        if ok_n:
                            cosmetic_path = _write_sanitized_cosmetics_file()
                            sync_to_github([cosmetic_path], f"Sync cosmetic profile '{selected_edit_u}'", branch="data")
                            st.session_state["_sa_gh_status"] = sync_to_github(
                                [am.DB_FILE],
                                f"Update user '{selected_edit_u}' (role={new_role_val}) by {active_member}",
                                branch="main",
                            )
                            if selected_edit_u == current_user.get("username"):
                                current_user["name"] = new_name_val.strip()
                                current_user["role"] = new_role_val
                                if "user" in st.session_state and isinstance(st.session_state.user, dict):
                                    st.session_state.user.update({"name": new_name_val.strip(), "role": new_role_val})
                            st.toast(f"Updated '{selected_edit_u}' ({new_role_val}) successfully!")
                            st.rerun()
                        else:
                            st.error(msg_n)
                    else:
                        st.warning("Name cannot be empty.")

            elif sa_action == "➕ Create New User":
                with st.form("sa_create_user_form", clear_on_submit=False):
                    cu_col1, cu_col2 = st.columns(2)
                    with cu_col1:
                        nu_uname = st.text_input("Username", key="sa_nu_uname", placeholder="e.g. newuser")
                        nu_name = st.text_input("Full Name", key="sa_nu_name", placeholder="e.g. User Name")
                    with cu_col2:
                        nu_pw = st.text_input("Password", key="sa_nu_pw", placeholder="e.g. User@123")
                        nu_role = st.selectbox("Role", ["user", "admin", "super_admin"], format_func=lambda x: role_labels.get(x, x), key="sa_nu_role")
                    nu_email = st.text_input("Email (Optional)", key="sa_nu_email")
                    if st.form_submit_button("🚀 Create User Account", type="primary", use_container_width=True):
                        clean_u = (nu_uname or "").strip().lower()
                        clean_p = (nu_pw or "").strip()
                        clean_n = (nu_name or "").strip()
                        if clean_u and clean_p:
                            ok_cu, msg_cu = am.create_user(clean_u, clean_n, clean_p, nu_role, nu_email.strip())
                            if ok_cu:
                                cosmetic_path = _write_sanitized_cosmetics_file()
                                sync_to_github([cosmetic_path], f"Sync cosmetic profile '{clean_u}'", branch="data")
                                st.session_state["_sa_gh_status"] = sync_to_github([am.DB_FILE], f"Create user '{clean_u}' by {active_member}", branch="main")
                                st.toast(f"✅ User '{clean_u}' created ({nu_role})!")
                                st.rerun()
                            else:
                                st.error(msg_cu)
                        else:
                            st.warning("⚠️ Both Username and Password are required.")

            elif sa_action == "🔑 Reset Password":
                rp_c1, rp_c2 = st.columns([1.2, 1.5])
                with rp_c1:
                    sel_u = st.selectbox("Select User:", list(all_u.keys()), key="sa_sel_reset_u")
                with rp_c2:
                    new_pw_main = st.text_input("New Password:", key=f"sa_new_pw_input_{sel_u}")
                if st.button("💾 Save New Password", type="primary", use_container_width=True, key=f"sa_btn_save_pw_{sel_u}"):
                    if new_pw_main:
                        ok_up, msg_up = am.update_password(sel_u, new_pw_main)
                        if ok_up:
                            st.session_state["_sa_gh_status"] = sync_to_github([am.DB_FILE], f"Reset password for '{sel_u}' by {active_member}", branch="main")
                            st.toast(msg_up)
                            st.rerun()
                        else:
                            st.error(msg_up)
                    else:
                        st.warning("Password cannot be blank.")

            else:
                deletable_users = [u for u in all_u.keys() if u.lower() != "kaif"]
                if not deletable_users:
                    st.info("No other user accounts available to delete ('kaif' is protected).")
                else:
                    del_c1, del_c2 = st.columns([2.2, 1.0], vertical_alignment="bottom")
                    with del_c1:
                        sel_del_u = st.selectbox("Select User to Delete:", deletable_users, key="sa_sel_del_user")
                        t_info = all_u[sel_del_u]
                        st.caption(f"Account: **{sel_del_u}** • Name: `{t_info.get('name')}` • Role: `{t_info.get('role', 'user').upper()}`")
                    with del_c2:
                        if st.button(f"🗑️ Delete '{sel_del_u}'", type="secondary", use_container_width=True, key=f"sa_btn_exec_del_{sel_del_u}"):
                            ok_del, msg_del = am.delete_user(sel_del_u)
                            if ok_del:
                                cosmetic_path = _write_sanitized_cosmetics_file()
                                sync_to_github([cosmetic_path], f"Remove cosmetic profile '{sel_del_u}'", branch="data")
                                st.session_state["_sa_gh_status"] = sync_to_github([am.DB_FILE], f"Delete user '{sel_del_u}' by {active_member}", branch="main")
                                st.toast(msg_del)
                                st.rerun()
                            else:
                                st.error(msg_del)

    with sa_tab_sheets:
        render_all_templates_manager("super_admin")

    with sa_tab_email:
        em_cfg = em.load_email_config()
        has_pw = em.smtp_password_configured()
        em_health = em.get_email_health_summary() if hasattr(em, "get_email_health_summary") else {}
        cur_sum_hhmm = em_cfg.get("daily_summary_time_ist", em.DEFAULT_DAILY_SUMMARY_TIME_IST)
        cur_sum_lbl = em.format_time_12h_ist(cur_sum_hhmm)
        time_slots = [f"{h:02d}:{m:02d}" for h in range(24) for m in (0, 15, 30, 45)]
        if cur_sum_hhmm not in time_slots:
            time_slots = sorted(set(time_slots + [cur_sum_hhmm]))

        _smtp_pill_cls = "is-ok" if has_pw else "is-bad"
        _smtp_pill_val = "SMTP Ready" if has_pw else "Secret Missing"
        _fail_today = int(em_health.get("failed_today", 0) or 0)
        _fail_cls = "is-ok" if _fail_today == 0 else "is-bad"
        _last_sum = em_health.get("last_summary_sent_date") or "Never"
        st.markdown(
            f'<div class="th-kpi-strip">'
            f'<div class="th-kpi-pill {_smtp_pill_cls}"><span class="th-kpi-pill-lbl">SMTP Status</span><span class="th-kpi-pill-val">{_smtp_pill_val}</span></div>'
            f'<div class="th-kpi-pill is-ok"><span class="th-kpi-pill-lbl">Sent Today</span><span class="th-kpi-pill-val">{int(em_health.get("sent_today", 0) or 0)}</span></div>'
            f'<div class="th-kpi-pill {_fail_cls}"><span class="th-kpi-pill-lbl">Failed Today</span><span class="th-kpi-pill-val">{_fail_today}</span></div>'
            f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">8 PM Summary</span><span class="th-kpi-pill-val">{_html.escape(str(_last_sum))}</span></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        _last_att = em_health.get("last_attempt") or {}
        if _last_att.get("status") in ("error", "missing_password"):
            st.error(f"⚠️ Last Auto-Email Error ({_last_att.get('at_ist', '')} — {_last_att.get('deck', '')}): {_last_att.get('detail', '')}")

        with st.container(border=True):
            c_eh1, c_eh2 = st.columns([2.6, 1.4], vertical_alignment="center")
            with c_eh1:
                st.markdown(f"**📧 Auto-Email Settings (Download + Daily {cur_sum_lbl})**")
            with c_eh2:
                st.markdown(
                    "<div style='text-align:right;font-size:0.78rem;font-weight:700;color:#15803D;'>✅ SMTP Secret Ready</div>"
                    if has_pw else
                    "<div style='text-align:right;font-size:0.78rem;font-weight:700;color:#B45309;'>⚠️ Add SMTP_PASSWORD in Secrets</div>",
                    unsafe_allow_html=True,
                )

            em_c1, em_c2 = st.columns(2)
            with em_c1:
                sa_sender_in = st.text_input(
                    "Sender Email Address:",
                    value=em_cfg.get("sender_email", em.DEFAULT_SENDER_EMAIL),
                    key="sa_em_sender_v2",
                )
                sa_cc_in = st.text_input(
                    "CC Email(s) (Optional):",
                    value=", ".join(em_cfg.get("cc") or []),
                    placeholder="Comma separated emails",
                    key="sa_em_cc_v2",
                )
                sa_auto_dl = st.checkbox(
                    "Auto-send email on Download (Vendor / Customer / Billing) with Excel + CSV",
                    value=bool(em_cfg.get("auto_email_on_download", True)),
                    key="sa_em_auto_dl_v2",
                )
            with em_c2:
                sa_recips_in = st.text_input(
                    "Receiver Email(s) (To):",
                    value=", ".join(em_cfg.get("recipients") or em.DEFAULT_RECEIVER_EMAILS),
                    help="Separate multiple receiver emails with commas. Updates live without code changes.",
                    key="sa_em_recipients_v2",
                )
                sa_daily_time_hhmm = st.selectbox(
                    "Daily Summary Time (IST):",
                    options=time_slots,
                    index=time_slots.index(cur_sum_hhmm),
                    format_func=em.format_time_12h_ist,
                    help="Change daily summary time live from portal — no code edit needed.",
                    key="sa_em_daily_time_v2",
                )
                sa_daily_on = st.checkbox(
                    f"Send Daily Total Summary Email at {em.format_time_12h_ist(sa_daily_time_hhmm)} (Same Day)",
                    value=bool(em_cfg.get("daily_summary_enabled", True)),
                    key="sa_em_daily_v2",
                )

            _cur_recips_parsed = em.parse_email_list(sa_recips_in)
            _cur_cc_parsed = em.parse_email_list(sa_cc_in)
            _unsaved_banner = st.empty()
            _has_unsaved_em = (
                sa_sender_in.strip() != em_cfg.get("sender_email", em.DEFAULT_SENDER_EMAIL)
                or _cur_recips_parsed != (em_cfg.get("recipients") or [])
                or _cur_cc_parsed != (em_cfg.get("cc") or [])
                or bool(sa_auto_dl) != bool(em_cfg.get("auto_email_on_download", True))
                or bool(sa_daily_on) != bool(em_cfg.get("daily_summary_enabled", True))
                or sa_daily_time_hhmm != cur_sum_hhmm
            )

            c_eb1, c_eb2, c_eb3 = st.columns(3)
            with c_eb1:
                if st.button("💾 Save Email Settings", type="primary", use_container_width=True, key="sa_btn_save_email_cfg"):
                    try:
                        saved_cfg = em.save_email_config(
                            sa_sender_in,
                            sa_recips_in,
                            sa_cc_in,
                            auto_on_dl=sa_auto_dl,
                            daily_enabled=sa_daily_on,
                            daily_summary_time_ist=sa_daily_time_hhmm,
                            updated_by=active_member,
                        )
                        _has_unsaved_em = False
                        gh_em = sync_to_github([em.EMAIL_CONFIG_JSON], f"Update email config by {active_member}", branch="data")
                        st.success(
                            f"✅ Saved! Receiver(s): `{', '.join(saved_cfg['recipients'])}` | Daily Time: `{em.format_time_12h_ist(saved_cfg['daily_summary_time_ist'])}`"
                            + (" (GitHub synced)" if gh_em.get("status") == "ok" else "")
                        )
                        if gh_em.get("status") != "ok":
                            st.warning(
                                "⚠️ Saved on this server only. GitHub sync did not work, so the other site "
                                "(Streamlit Cloud or the Windows server) will not get this change, and Streamlit Cloud "
                                "may go back to the old receiver after a restart. To fix it, add a GITHUB_TOKEN "
                                f"(Contents: read and write) in the Streamlit Cloud app secrets. Reason: {gh_em.get('detail', 'unknown')}"
                            )
                    except Exception as ex:
                        st.error(str(ex))
            if _has_unsaved_em:
                _unsaved_banner.warning(
                    f"⚠️ Unsaved changes! Click **💾 Save Email Settings** to save — currently saved receiver: `{', '.join(em_cfg.get('recipients') or [])}`."
                )
            with c_eb2:
                if st.button("📧 Send Test Email", use_container_width=True, key="sa_btn_test_email"):
                    live_test_cfg = dict(em_cfg)
                    if "@" in sa_sender_in.strip():
                        live_test_cfg["sender_email"] = sa_sender_in.strip()
                    if _cur_recips_parsed:
                        live_test_cfg["recipients"] = _cur_recips_parsed
                    live_test_cfg["cc"] = _cur_cc_parsed
                    ok_t, msg_t = em.send_html_email(
                        f"Telecom Hub Test Email - {em.ist_now().strftime('%d-%b-%Y %I:%M %p IST')}",
                        "<div style='font-family:Arial,sans-serif;'><p>Hello Team,</p><p>This is a test email from Telecom Hub Auto-Email Portal.</p></div>",
                        cfg=live_test_cfg,
                    )
                    if ok_t:
                        st.success(f"✅ {msg_t}")
                    else:
                        st.error(msg_t)
            with c_eb3:
                if st.button("📊 Send Today's Summary Now", use_container_width=True, key="sa_btn_send_daily_now"):
                    ok_d, msg_d = em.send_daily_summary_email(force=True)
                    if ok_d:
                        _sync_email_files_bg([em.DAILY_LOG_JSON], f"Daily summary sent manually by {u_name}")
                        st.success(f"✅ Summary sent: {msg_d}")
                    else:
                        st.error(msg_d)

        with st.container(border=True):
            c_al1, c_al2, c_al3 = st.columns([2.0, 1.0, 1.0], vertical_alignment="center")
            with c_al1:
                st.markdown("**📋 Deck Activity & Auto-Email Audit Log**")
            with c_al2:
                _al_portal = st.selectbox("Portal Filter:", ["All", "Vendor", "Customer", "Billing"], key="sa_audit_portal_flt", label_visibility="collapsed")
            with c_al3:
                _al_status = st.selectbox("Status Filter:", ["All", "Sent", "Failed", "Skipped"], key="sa_audit_status_flt", label_visibility="collapsed")

            _audit_rows = em.get_recent_audit_events(limit=1000, days=7) if hasattr(em, "get_recent_audit_events") else []
            if _al_portal != "All":
                _audit_rows = [r for r in _audit_rows if r.get("Portal") == _al_portal]
            if _al_status == "Sent":
                _audit_rows = [r for r in _audit_rows if r.get("Email Status") == "Sent"]
            elif _al_status == "Failed":
                _audit_rows = [r for r in _audit_rows if "Failed" in str(r.get("Email Status", "")) or r.get("Email Status") == "Not Sent"]
            elif _al_status == "Skipped":
                _audit_rows = [r for r in _audit_rows if "Skipped" in str(r.get("Email Status", ""))]
            if _audit_rows:
                _disp_cols = [
                    {k: r[k] for k in ("Date", "Time (IST)", "User", "Portal", "Deck File", "Email Status", "Recipients", "Note / Error")}
                    for r in _audit_rows
                ]
                st.dataframe(pd.DataFrame(_disp_cols), use_container_width=True, hide_index=True, height=280)
            else:
                st.info("No matching deck activity recorded yet.")


PIPELINE_STEPS = [
    ("Reading & Indexing", "📖"),
    ("Matching & Rate Rules", "⚙️"),
    ("Country Billing & Audit", "🏷️"),
    ("Generating Excel & CSV", "📦"),
]


def _render_pipeline_progress(placeholder, active_step, elapsed=None):
    """Renders animated 4-step pipeline progress stepper with shimmer track."""
    step_blocks = []
    for i, (label, icon) in enumerate(PIPELINE_STEPS):
        step_num = i + 1
        if step_num < active_step:
            state = "completed"
        elif step_num == active_step:
            state = "active"
        else:
            state = "pending"

        c_bg = (
            "background: var(--th-primary); color: #fff; box-shadow: 0 0 0 3px var(--th-primary-100);"
            if state == "active" else
            "background: var(--th-success); color: #fff;"
            if state == "completed" else
            "background: var(--th-border); color: var(--th-text-muted);"
        )
        l_col = (
            "var(--th-primary-dark)" if state == "active"
            else "var(--th-success)" if state == "completed"
            else "var(--th-text-muted)"
        )
        c_inner = f'<span style="animation: thPulse 1s ease-in-out infinite;">{icon}</span>' if state == "active" else ("✓" if state == "completed" else str(step_num))
        step_blocks.append(
            f'<div style="display:flex;flex-direction:column;align-items:center;flex:1;">'
            f'<div style="width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:0.9rem;font-weight:700;margin-bottom:6px;{c_bg}">{c_inner}</div>'
            f'<div style="font-size:0.72rem;font-weight:600;color:{l_col};text-align:center;white-space:nowrap;">{label}</div>'
            f'</div>'
        )
        if i < len(PIPELINE_STEPS) - 1:
            line_bg = (
                "linear-gradient(90deg, var(--th-success) 0%, var(--th-primary) 100%)"
                if state == "completed" else
                "linear-gradient(90deg, var(--th-primary) 0%, #38BDF8 50%, var(--th-border) 100%); background-size: 200% 100%; animation: thGlassSweep 1.2s linear infinite"
                if state == "active" else
                "var(--th-border)"
            )
            step_blocks.append(f'<div style="flex:1;height:3px;border-radius:2px;margin-top:-18px;background:{line_bg};"></div>')

    elapsed_html = f'<div style="margin-left:auto;color:var(--th-text-muted);font-size:0.78rem;font-weight:600;">⏱️ {elapsed:.1f}s</div>' if elapsed is not None else ""
    html = (
        '<div style="background:#FFFFFF;border:1px solid var(--th-border);border-radius:10px;padding:12px 16px;margin:10px 0;">'
        '<div style="display:flex;align-items:center;gap:8px;margin-bottom:10px;">'
        '<div style="font-weight:700;color:var(--th-primary-dark);font-size:0.86rem;">⚡ Processing Pipeline</div>'
        f'{elapsed_html}'
        '</div>'
        f'<div style="display:flex;align-items:center;">{"".join(step_blocks)}</div>'
        '</div>'
    )
    placeholder.markdown(html, unsafe_allow_html=True)


# ==============================================================================
# 👥 CUSTOMER RATE DECK STANDARDIZER ENGINE
# ==============================================================================

MASTER_TRUNK_ENTITIES = [
    {"code": "MCM", "name": "🏛️ My Country Mobile (MCM)"},
    {"code": "ACEPEAK", "name": "🏛️ Ace Peak Investment (ACEPEAK)"},
    {"code": "TECHOPEN", "name": "🏛️ Techknowledge Open Systems (TECHOPEN)"},
    {"code": "TWICHING", "name": "🏛️ Twiching General Trading (TWICHING)"},
    {"code": "SOFTTOP", "name": "🏛️ Softtop Limited (SOFTTOP)"},
    {"code": "LETSDIAL", "name": "🏛️ Lets Dial SG (LETSDIAL)"},
    {"code": "AJOXI", "name": "🏛️ Ajoxi Limited (AJOXI)"},
    {"code": "MERATALK", "name": "🏛️ MeraTalk LLC (MERATALK)"},
    {"code": "TELOZ", "name": "🏛️ Teloz Limited (TELOZ)"},
    {"code": "ROZPER", "name": "🏛️ Rozper Limited (ROZPER)"},
    {"code": "VELVOZ", "name": "🏛️ Velvoz (VELVOZ)"},
]

_TRUNK_COLUMN_ALIASES = {
    "MCM": ("MCM",),
    "ACEPEAK": ("ACEPEAK", "ACE"),
    "ACE": ("ACEPEAK", "ACE"),
    "TECHOPEN": ("TECHOPEN", "TECH"),
    "TECH": ("TECHOPEN", "TECH"),
    "TWICHING": ("TWICHING", "TWICH"),
    "TWICH": ("TWICHING", "TWICH"),
    "SOFTTOP": ("SOFTTOP", "SOFT"),
    "SOFT": ("SOFTTOP", "SOFT"),
    "LETSDIAL": ("LETSDIAL", "LETS"),
    "LETS": ("LETSDIAL", "LETS"),
    "AJOXI": ("AJOXI", "AJX"),
    "AJX": ("AJOXI", "AJX"),
    "MERATALK": ("MERATALK", "MERA"),
    "MERA": ("MERATALK", "MERA"),
    "TELOZ": ("TELOZ", "TEL"),
    "TEL": ("TELOZ", "TEL"),
    "ROZPER": ("ROZPER", "ROZ"),
    "ROZ": ("ROZPER", "ROZ"),
    "VELVOZ": ("VELVOZ",),
}

_MASTER_NON_ENTITY_COLS = {
    "dial code", "dialcode", "summary", "rate summary", "eff. date",
    "effective date", "eff date", "minimum", "increment", "billing",
}


def _resolve_master_trunk_column(columns, trunk_code):
    """Matches a trunk code against cleaned Master CC/CLI sheet headers (with short-code aliases)."""
    col_map = {str(c).strip().upper(): c for c in columns if str(c).strip()}
    key = str(trunk_code or "").strip().upper()
    if key in col_map:
        return col_map[key]
    for alias in _TRUNK_COLUMN_ALIASES.get(key, ()):
        if alias in col_map:
            return col_map[alias]
    return None


def _get_master_trunk_entities(df_ref=None):
    """Returns configured trunk profiles plus any extra entity columns found in the active Master sheet."""
    entities = list(MASTER_TRUNK_ENTITIES)
    known_upper = {e["code"].upper() for e in entities}
    if df_ref is not None and not df_ref.empty:
        for col in df_ref.columns:
            col_clean = str(col).strip()
            col_u = col_clean.upper()
            if not col_clean or col_clean.lower() in _MASTER_NON_ENTITY_COLS or col_u in known_upper:
                continue
            entities.append({"code": col_clean, "name": f"🏛️ {col_clean.title()} ({col_u})"})
            known_upper.add(col_u)
    return entities

def format_telecom_rate(val):
    """
    Rounds telecom rates to at most 6 decimal places.
    Leaves rates with fewer decimals (e.g. 0.0054, 0.01) intact without unwanted padding,
    and strips IEEE floating point artifacts (e.g. 0.14650000000000002 -> 0.1465).
    """
    try:
        import pandas as pd
        if pd.isna(val) or str(val).strip() in ['', 'nan', 'none', 'null']:
            return ''
        v_clean = str(val).replace('$', '').replace(',', '.').strip()
        f_val = float(v_clean)
        if f_val == -1:
            return '-1'
        r = round(f_val, 6)
        s = f'{r:.6f}'.rstrip('0').rstrip('.')
        if s == '':
            return '0'
        return s
    except Exception:
        return str(val).strip()


def _read_excel_fast(src, dtype=str, sheet_name=0):
    """Uses Rust-based calamine engine (5x-15x faster) with automatic openpyxl/xlrd fallback."""
    for eng in ("calamine", "openpyxl", "xlrd", None):
        try:
            if hasattr(src, "seek"):
                src.seek(0)
            kw = {"dtype": dtype, "sheet_name": sheet_name}
            if eng is not None:
                kw["engine"] = eng
            return pd.read_excel(src, **kw)
        except Exception:
            continue
    if hasattr(src, "seek"):
        src.seek(0)
    return pd.read_excel(src, dtype=dtype, sheet_name=sheet_name)


_MASTER_SHEETS_CACHE = {}
_BREAKOUT_MEM_CACHE = {}
_DF_INDEX_CACHE = {}
_PULSE_MEM_CACHE = {}
_SPELL_MEM_CACHE = {}


def _get_df_lookup_index(df):
    """Builds and caches lowered string columns once per uploaded sheet for ~1ms destination filtering.
    Optimized for 60k+ rows: pre-computes everything, uses faster regex, caches by dataframe identity."""
    cols = list(df.columns)
    sum_col = 'Summary' if 'Summary' in cols else next((c for c in cols if str(c).strip().lower() in ['summary', 'rate summary', 'ratesummary', 'rate sumr', 'destination', 'country', 'description']), None)
    if not sum_col:
        sum_col = next((c for c in cols if any(k in str(c).lower() for k in ['summary', 'dest', 'country', 'desc', 'rate sum'])), cols[0])
    code_col = 'Dial Code' if 'Dial Code' in cols else next((c for c in cols if str(c).strip().lower() in ['dial code', 'dialcode', 'rate key', 'ratekey', 'code', 'prefix']), None)
    if not code_col:
        code_col = next((c for c in cols if any(k in str(c).lower() for k in ['dial', 'code', 'prefix', 'key'])), cols[0])

    cache_dict = globals().get("_DF_INDEX_CACHE")
    ck = (id(df), len(df), sum_col, code_col)
    if isinstance(cache_dict, dict) and ck in cache_dict:
        return cache_dict[ck]

    # Vectorized operations - avoid .apply() and lambda for speed
    sum_series = df[sum_col].fillna("").astype(str)
    code_series = df[code_col].fillna("").astype(str).str.strip()

    # Pre-compute lowercase once
    sum_lower = sum_series.str.lower()

    # Pre-compiled mobile regex for speed
    _MOBILE_RE = re.compile(r'\b(?:mobile|cell|mob|cellular|wireless)\b')
    is_mob_mask = sum_lower.str.contains(_MOBILE_RE, regex=True, na=False)

    idx_obj = {
        "sum_col": sum_col,
        "code_col": code_col,
        "sum_str": sum_series,
        "sum_lower": sum_lower,
        "code_str": code_series,
        "is_mob_mask": is_mob_mask,
    }
    if isinstance(cache_dict, dict):
        if len(cache_dict) > 8:
            cache_dict.clear()
        cache_dict[ck] = idx_obj
    return idx_obj


_KNOWN_DEST_CACHE = {}


def _dest_word_pattern(query, anchored):
    """Regex for query as whole word(s): anchored = at the start of the Summary, else anywhere."""
    esc = re.escape(str(query or "").strip().lower())
    esc = re.sub(r"(?:\\\s)+", r"\\s+", esc)
    lead = r"^\s*" if anchored else r"(?<![a-z0-9])"
    return lead + esc + r"(?![a-z0-9])"


def _is_known_destination_name(query):
    """True when query is itself the start of a real master destination (e.g. 'Oman', 'Niger', 'Mali')."""
    q = str(query or "").strip().lower()
    if not q:
        return False
    try:
        dests = get_master_destinations_data().get("destinations", []) or []
    except Exception:
        dests = []
    sig = (len(dests), dests[0] if dests else "", dests[-1] if dests else "")
    cache = globals().get("_KNOWN_DEST_CACHE")
    if not isinstance(cache, dict):
        cache = {}
    if cache.get("_sig") != sig:
        cache.clear()
        cache["_sig"] = sig
    if q in cache:
        return cache[q]
    pat = re.compile(_dest_word_pattern(q, True))
    res = any(pat.search(str(d).lower()) for d in dests)
    if len(cache) > 1024:
        cache.clear()
        cache["_sig"] = sig
    cache[q] = res
    return res


# Pre-compiled regex cache for tiered_destination_mask and _word_prefix_mask
_TIERED_REGEX_CACHE = {}
_WORD_PREFIX_CACHE = {}

def tiered_destination_mask(sum_lower, query):
    """
    Destination match on a lower-cased Summary series:
    Tier 1a: whole word(s) at the start ('oman' -> 'oman mobile', never 'romania').
    Tier 1b: whole word(s) anywhere.
    Tier 2 (only when Tier 1 finds nothing and the query is not itself a real destination name):
    word-prefix then plain substring, so shorthand like 'kazak' still finds Kazakhstan.
    Optimized for 60k+ rows: uses cached compiled regex patterns.
    """
    q = str(query or "").strip().lower()
    if not q:
        return pd.Series(False, index=sum_lower.index)

    # Check cache for compiled patterns
    cache_key = (q, True)  # anchored=True
    if cache_key not in _TIERED_REGEX_CACHE:
        esc = re.escape(q)
        esc = re.sub(r"(?:\\\s)+", r"\\s+", esc)
        _TIERED_REGEX_CACHE[(q, True)] = re.compile(r"^\s*" + esc + r"(?![a-z0-9])")
        _TIERED_REGEX_CACHE[(q, False)] = re.compile(r"(?<![a-z0-9])" + esc + r"(?![a-z0-9])")
        _TIERED_REGEX_CACHE[(q, 'prefix')] = re.compile(r"(?<![a-z0-9])" + esc)

    m = sum_lower.str.contains(_TIERED_REGEX_CACHE[(q, True)], regex=True, na=False)
    if m.any():
        return m
    m = sum_lower.str.contains(_TIERED_REGEX_CACHE[(q, False)], regex=True, na=False)
    if m.any() or _is_known_destination_name(q):
        return m
    m = sum_lower.str.contains(_TIERED_REGEX_CACHE[(q, 'prefix')], regex=True, na=False)
    if m.any():
        return m
    return sum_lower.str.contains(q, regex=False, na=False)


def _word_prefix_mask(sum_lower, word):
    """True where any word in Summary starts with word ('kazak' -> 'kazakhstan', never 'oman' -> 'romania').
    Optimized with compiled regex cache for 60k+ rows."""
    w = str(word or "").strip().lower()
    if not w:
        return pd.Series(False, index=sum_lower.index)
    if w not in _WORD_PREFIX_CACHE:
        _WORD_PREFIX_CACHE[w] = re.compile(r"(?<![a-z0-9])" + re.escape(w))
    return sum_lower.str.contains(_WORD_PREFIX_CACHE[w], regex=True, na=False)


_BINARY_SHEET_CACHE_DIR = os.path.join(tempfile.gettempdir(), "th_sheet_cache_v1")


def _load_master_excel_with_binary_cache(src_key: str, path: str, sig_sha: str):
    """Loads Master Excel using a sha256-keyed pickle binary cache (~30x faster cold loads)."""
    import pickle as _pkl
    if sig_sha:
        try:
            cache_p = os.path.join(_BINARY_SHEET_CACHE_DIR, f"{src_key}_{sig_sha[:16]}.pkl")
            if os.path.exists(cache_p):
                with open(cache_p, "rb") as _fp:
                    df_c = _pkl.load(_fp)
                if isinstance(df_c, pd.DataFrame) and len(df_c) > 0:
                    return df_c
        except Exception:
            pass
    df = _read_excel_fast(path, dtype=str)
    if sig_sha and isinstance(df, pd.DataFrame) and len(df) > 0:
        try:
            os.makedirs(_BINARY_SHEET_CACHE_DIR, exist_ok=True)
            cache_p = os.path.join(_BINARY_SHEET_CACHE_DIR, f"{src_key}_{sig_sha[:16]}.pkl")
            for old_f in os.listdir(_BINARY_SHEET_CACHE_DIR):
                if old_f.startswith(f"{src_key}_") and old_f.endswith(".pkl") and not old_f.endswith(f"_{sig_sha[:16]}.pkl"):
                    try:
                        os.remove(os.path.join(_BINARY_SHEET_CACHE_DIR, old_f))
                    except OSError:
                        pass
            tmp_p = cache_p + ".tmp"
            with open(tmp_p, "wb") as _fp:
                _pkl.dump(df, _fp, protocol=_pkl.HIGHEST_PROTOCOL)
            os.replace(tmp_p, cache_p)
        except Exception:
            pass
    return df


def get_master_reference_df(source="CC"):
    """Loads CC or CLI master Excel keyed by live disk sha256 so replacements apply instantly."""
    global _MASTER_SHEETS_CACHE
    src_key = str(source).upper().strip()
    key_id = "cc_rates" if src_key == "CC" else "cli_rates"
    p = bm.path_for(key_id)
    if not os.path.exists(p):
        p = r"C:/Vendor Rates/" + os.path.basename(p)

    sig = bm.file_signature(p)["sha256"] if os.path.exists(p) else ""
    cached = _MASTER_SHEETS_CACHE.get(src_key)
    if isinstance(cached, tuple) and len(cached) == 2 and cached[0] == sig:
        return cached[1]

    if os.path.exists(p):
        try:
            _cache_loader = globals().get("_load_master_excel_with_binary_cache")
            df = _cache_loader(src_key, p, sig) if callable(_cache_loader) else _read_excel_fast(p, dtype=str)
            _MASTER_SHEETS_CACHE[src_key] = (sig, df)
            return df
        except Exception:
            pass
    return pd.DataFrame()


_master_dest_cache = None


def get_master_destinations_data():
    """Loads master_destinations.json using core_engine's sha256-aware cache."""
    if hasattr(core_engine, "load_master_destinations"):
        data = core_engine.load_master_destinations()
        if isinstance(data, dict) and "destinations" in data:
            return data
    return {"destinations": [], "details": {}}

def smart_spell_check_destination(query, top_n=3):
    import difflib
    q = str(query or "").strip().lower()
    if not q or len(q) < 2:
        return []
    # Do not show "Did you mean" popup when the user types an intentional country shortcut
    _shortcut_keys = {
        "aus", "bd", "kazak", "kyrg", "kyrgistan", "luxe", "luxemurge",
        "hk", "nz", "philip", "philiphines", "sk", "swiss", "uae", "uk",
        "macao", "macau",
    }
    q_base = re.sub(r'\b(?:fix|fixed|landline|proper|mob|mobile|cellular|cell)\b', '', q, flags=re.I).strip()
    if q in _shortcut_keys or q_base in _shortcut_keys:
        return []
    sc = globals().get("_SPELL_MEM_CACHE")
    if isinstance(sc, dict) and (q, top_n) in sc:
        return sc[(q, top_n)]

    data = get_master_destinations_data()
    all_dests = data.get("destinations", [])
    if not all_dests:
        return []

    words = [w for w in re.split(r'[\s\-_]+', q) if len(w) > 1]
    if not words:
        return []

    # Fast exact substring/token short-circuit without full list scan where possible
    for d in all_dests:
        dl = d.lower()
        if all(w in dl for w in words):
            if isinstance(sc, dict):
                if len(sc) > 512:
                    sc.clear()
                sc[(q, top_n)] = []
            return []

    # Genuine typo detection: Use close matches on destination bases
    close = difflib.get_close_matches(q, [d.lower() for d in all_dests], n=top_n * 2, cutoff=0.7)
    clean_suggs = []
    for c in close:
        orig = next((d for d in all_dests if d.lower() == c), c)
        clean = re.sub(r'\s*\b(?:FIXED|MOBILE|MOB|FIX)\b.*$', '', orig, flags=re.I).strip()
        if clean and clean not in clean_suggs and clean.lower() != q:
            clean_suggs.append(clean)
    res = clean_suggs[:top_n]
    if isinstance(sc, dict):
        if len(sc) > 512:
            sc.clear()
        sc[(q, top_n)] = res
    return res

def _strip_customer_noise_text(text):
    """Strips currency signs/codes and VoIP tier/promo words (All, CC, CLI, ANI, NCLI, Direct, etc.) without touching country names like New Zealand or Thailand VOIP."""
    s = str(text or "").strip()
    if not s:
        return ""
    s = re.sub(r"[\$€£¥₹]", " ", s)
    s = re.sub(r"\b(?:USD|EUR|GBP|INR|AED)\b", " ", s, flags=re.I)
    s = re.sub(r"\b(?:new\s+(?:rate|rates|offer|offers|price|prices|route|routes)|a\s+to\s+z|a\s*-\s*z|non[\s-]*cli)\b", " ", s, flags=re.I)
    s = re.sub(r"\b(?:all|cc|cli|ani|ncli|tdm|sip|direct|retail|wholesale|route|routes|az|offer|offers|rate|rates|live|pure|clean|fas|white|grey|gray)\b", " ", s, flags=re.I)
    s = re.sub(r"\(\s*\)|\[\s*\]", " ", s)
    s = re.sub(r"^[\s\-:=|/]+|[\s\-:=|/]+$", "", s)
    return re.sub(r"\s+", " ", s).strip()


def _parse_clean_rate_float(val):
    """Parses rate string ignoring currency symbols/codes like '$0.045', 'USD 0.045', '€0,045'."""
    s = str(val or "").strip()
    s = re.sub(r"[\$€£¥₹]", "", s)
    s = re.sub(r"\b(?:USD|EUR|GBP|INR|AED)\b", "", s, flags=re.I)
    s = s.replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        raise ValueError(f"Invalid rate: {val!r}")
    return float(m.group(0))


def resolve_destination_and_scope(dest_str, explicit_scope="All"):
    """
    Extracts base destination query and effective scope:
    - Automatically ignores currency symbols/codes & noise words (All, CC, CLI, ANI, NCLI, Direct, etc.).
    - If dest_str contains 'fix', 'fixed', 'landline', 'proper':
      strips keyword and sets scope = 'Fixed' (unless explicit_scope was already Mobile)
    - If dest_str contains 'mob', 'mobile', 'cell', 'cellular':
      strips keyword and sets scope = 'Mobile' (unless explicit_scope was already Fixed)
    - Expands Telecom Hub shorthand aliases (aus, bd, kazak, kyrg, luxe, hk, nz, philip, sk, swiss, uae, uk).
    - Otherwise uses explicit_scope.
    """
    import re
    raw_q = str(dest_str or "").strip()
    _noise_fn = globals().get("_strip_customer_noise_text")
    if callable(_noise_fn):
        q = _noise_fn(raw_q) or raw_q
    else:
        _nq = re.sub(r"[\$€£¥₹]", " ", raw_q)
        _nq = re.sub(r"\b(?:USD|EUR|GBP|INR|AED)\b", " ", _nq, flags=re.I)
        _nq = re.sub(r"\b(?:new\s+(?:rate|rates|offer|offers|price|prices|route|routes)|a\s+to\s+z|a\s*-\s*z|non[\s-]*cli)\b", " ", _nq, flags=re.I)
        _nq = re.sub(r"\b(?:all|cc|cli|ani|ncli|tdm|sip|direct|retail|wholesale|route|routes|az|offer|offers|rate|rates|live|pure|clean|fas|white|grey|gray)\b", " ", _nq, flags=re.I)
        _nq = re.sub(r"\(\s*\)|\[\s*\]", " ", _nq)
        _nq = re.sub(r"\s+", " ", re.sub(r"^[\s\-:=|/]+|[\s\-:=|/]+$", "", _nq)).strip()
        q = _nq or raw_q
    fixed_kw = re.search(r'\b(?:fix|fixed|landline|proper)\b', q, re.I)
    mob_kw = re.search(r'\b(?:mob|mobile|cellular|cell)\b', q, re.I)

    eff_scope = explicit_scope
    clean_q = q
    if fixed_kw:
        eff_scope = "Fixed"
        clean_q = re.sub(r'\b(?:fix|fixed|landline|proper)\b', '', clean_q, flags=re.I).strip()
    elif mob_kw:
        eff_scope = "Mobile"
        clean_q = re.sub(r'\b(?:mob|mobile|cellular|cell)\b', '', clean_q, flags=re.I).strip()
    elif "fixed" in str(explicit_scope).lower():
        eff_scope = "Fixed"
    elif "mob" in str(explicit_scope).lower():
        eff_scope = "Mobile"
    else:
        eff_scope = "All"

    clean_q = re.sub(r'\s+', ' ', clean_q).strip(' -:=|/')
    if not clean_q:
        clean_q = q

    _alias_map = {
        "aus": "Australia",
        "bd": "Bangladesh",
        "kazak": "Kazakhstan",
        "kyrg": "Kyrgyzstan",
        "kyrgistan": "Kyrgyzstan",
        "luxe": "Luxembourg",
        "luxemurge": "Luxembourg",
        "hk": "Hong Kong",
        "nz": "New Zealand",
        "philip": "Philippines",
        "philiphines": "Philippines",
        "sk": "South Korea",
        "swiss": "Switzerland",
        "uae": "United Arab Emirates",
        "united arab emirit": "United Arab Emirates",
        "united arab emirits": "United Arab Emirates",
        "uk": "United Kingdom",
    }
    clean_q = _alias_map.get(clean_q.lower(), clean_q)
    return clean_q, eff_scope

def parse_billing_pulse(pulse_str):
    """
    Parses explicit manual billing pulse overrides (e.g. '⚡ 1/1 (Per Sec)', '60/60').
    Returns (None, None) whenever 'Keep Sheet (...)', 'Keep Standard', or 'Default' is chosen
    so Country Billing.xlsx always applies cleanly.
    """
    import re
    s_low = str(pulse_str or "").lower()
    if not s_low.strip() or "default" in s_low or "standard" in s_low or "keep" in s_low:
        return None, None
    m = re.search(r'(\d+)\s*/\s*(\d+)', str(pulse_str))
    if m:
        return int(m.group(1)), int(m.group(2))
    return None, None

# Pre-compiled mobile regex for match_destination_rows
_MOBILE_RE = re.compile(r'\b(?:mobile|cell|mob|cellular|wireless)\b')

def match_destination_rows(df, target_dest, scope="All"):
    """
    Returns (boolean Series mask, clean_destination_name, effective_scope).
    Intelligently matches:
    1. Embedded 'fix' / 'mob' in target_dest (e.g. 'kazak fix' or 'kazak mob')
    2. City & breakout names (e.g. 'Kazakhstan Almaty')
    3. Multi-word search
    4. Dial Code prefix
    5. Smart spell-checking fallback
    6. Telecom Fixed definition (~is_mobile) vs Mobile definition (is_mobile)
    Optimized for 60k+ rows: uses cached index and pre-compiled regex.
    """
    clean_dest, eff_scope = resolve_destination_and_scope(target_dest, scope)
    idx_fn = globals().get("_get_df_lookup_index")
    if callable(idx_fn):
        idx_obj = idx_fn(df)
        sum_lower = idx_obj["sum_lower"]
        code_str = idx_obj["code_str"]
        is_mob_mask = idx_obj["is_mob_mask"]
    else:
        sum_col = 'Summary' if 'Summary' in df.columns else next((c for c in df.columns if any(k in str(c).lower() for k in ['summary', 'dest', 'country', 'desc'])), df.columns[0])
        code_col = 'Dial Code' if 'Dial Code' in df.columns else next((c for c in df.columns if any(k in str(c).lower() for k in ['dial', 'code', 'prefix', 'key'])), df.columns[0])
        sum_lower = df[sum_col].fillna("").astype(str).str.lower()
        code_str = df[code_col].fillna("").astype(str).str.strip()
        is_mob_mask = sum_lower.str.contains(_MOBILE_RE, regex=True, na=False)

    # 1. Tiered whole-word match ('Oman' never hits 'Romania'; 'kazak' still finds Kazakhstan)
    clean_low = clean_dest.lower()
    match_mask = tiered_destination_mask(sum_lower, clean_low)
    matched_count = int(match_mask.sum())

    # Alternate spelling fallbacks (Luxembourg <-> Luxemburg, Kyrgyzstan <-> Kyrgistan, Macao <-> Macau)
    _ALT_SPELLINGS = {
        "luxembourg": "luxemburg",
        "luxemburg": "luxembourg",
        "kyrgyzstan": "kyrgistan",
        "kyrgistan": "kyrgyzstan",
        "philippines": "philipines",
        "macao": "macau",
        "macau": "macao",
    }
    if matched_count == 0 and clean_low in _ALT_SPELLINGS:
        alt_q = _ALT_SPELLINGS[clean_low]
        alt_mask = tiered_destination_mask(sum_lower, alt_q)
        if int(alt_mask.sum()) > 0:
            match_mask = alt_mask
            matched_count = int(alt_mask.sum())

    # 2. Vectorized multi-word token match on word starts (e.g. 'ghana mtn' -> 'Ghana Mobile MTN')
    if matched_count == 0:
        words = [w.lower() for w in re.split(r'[\s\-_]+', clean_dest) if len(w) > 1]
        if words and not (len(words) == 1 and _is_known_destination_name(words[0])):
            # Use cached prefix mask for speed
            w_mask = _word_prefix_mask(sum_lower, words[0])
            for w in words[1:]:
                w_mask = w_mask & _word_prefix_mask(sum_lower, w)
            match_mask = w_mask
            matched_count = int(match_mask.sum())

    # 3. Dial Code prefix match
    if matched_count == 0:
        clean_code = re.sub(r'[^\d]', '', clean_dest)
        if clean_code:
            match_mask = code_str.str.startswith(clean_code, na=False)
            matched_count = int(match_mask.sum())

    # 4. Smart Spell Check Fallback
    if matched_count == 0:
        spell_cands = smart_spell_check_destination(clean_dest, top_n=2)
        for cand in spell_cands:
            cand_clean, _ = resolve_destination_and_scope(cand, "All")
            c_words = [w.lower() for w in re.split(r'[\s\-_]+', cand_clean) if len(w) > 1]
            if c_words:
                c_mask = _word_prefix_mask(sum_lower, c_words[0])
                for w in c_words[1:]:
                    c_mask = c_mask & _word_prefix_mask(sum_lower, w)
                if int(c_mask.sum()) > 0:
                    match_mask = c_mask
                    matched_count = int(c_mask.sum())
                    clean_dest = cand_clean
                    break

    # 5. Apply Scope Filter
    if matched_count > 0:
        if eff_scope == "Fixed":
            match_mask = match_mask & ~is_mob_mask
        elif eff_scope == "Mobile":
            match_mask = match_mask & is_mob_mask

    return match_mask, clean_dest, eff_scope

def _extract_parent_country_name(target_dest, matched_summaries=None):
    """
    Extracts the parent country/destination root (e.g. 'Ghana' from 'Ghana Mobile MTN'
    or 'Ghana MTN', preserving multi-word countries like 'United Kingdom' or 'South Africa').
    """
    breakout_kw_re = re.compile(
        r'\s+\b(?:fixed|fix|mobile|mob|cellular|cell|landline|proper|local|national|special|roaming|other|others|services?|access)\b.*$',
        re.I
    )
    if matched_summaries:
        roots = []
        for s in matched_summaries[:15]:
            s_str = str(s or "").strip()
            if s_str:
                r = breakout_kw_re.sub('', s_str).strip(" -_,/")
                if r:
                    roots.append(r)
        if roots:
            # Prefer shortest clean country root shared across matched rows
            return min(roots, key=len)
    clean_q, _ = resolve_destination_and_scope(target_dest, "All")
    r_q = breakout_kw_re.sub('', clean_q).strip(" -_,/")
    return r_q or clean_q


def match_parent_destination_mask(df, target_dest, matched_mask=None):
    """
    Returns boolean mask covering the ENTIRE parent destination (e.g. all Ghana Fixed +
    Ghana Mobile + all Ghana breakouts) so Effective Date updates across the whole destination
    even when rate/pulse is changed for a single breakout like Ghana MTN.
    """
    matched_summaries = []
    if matched_mask is not None and int(matched_mask.sum()) > 0:
        matched_summaries = df.loc[matched_mask, 'Summary'].dropna().astype(str).tolist()
    parent_root = _extract_parent_country_name(target_dest, matched_summaries=matched_summaries)
    pat = rf'^{re.escape(parent_root)}(?:\s|$|[-_,/(])'
    parent_mask = df['Summary'].astype(str).str.strip().str.contains(pat, case=False, na=False, regex=True)
    if int(parent_mask.sum()) == 0:
        parent_mask, _, _ = match_destination_rows(df, parent_root, "All")
    if matched_mask is not None:
        parent_mask = parent_mask | matched_mask
    return parent_mask


def _audit_mismatches_filtered(df, manual_override_codes=None):
    """
    Audits any rate dataframe strictly against templates/Country Billing.xlsx
    (protected countries auto-skipped inside bm.audit_dataframe_billing),
    excluding only rows explicitly given a custom pulse override by the user.
    """
    if df is None or len(df) == 0 or not hasattr(bm, "audit_dataframe_billing"):
        return []
    try:
        audit_res = bm.audit_dataframe_billing(df)
        mm_list = audit_res[1] if (isinstance(audit_res, tuple) and len(audit_res) >= 2) else (audit_res if isinstance(audit_res, list) else [])
    except Exception:
        mm_list = []
    if manual_override_codes and mm_list:
        ov_set = {str(c).strip() for c in manual_override_codes}
        mm_list = [m for m in mm_list if str(m.get("dial_code", "")).strip() not in ov_set]
    return mm_list


def _group_mismatches_by_country(mm_list):
    """
    Groups mismatch rows cleanly by country (using shortest dial-code root in Country Billing
    with _extract_parent_country_name fallback) so all Belgium/Ghana/UK breakouts appear
    together as 1 clean country option (e.g. 'Belgium (1/1->60/60 • 2 codes)').
    """
    try:
        code_rules = bm.load_master_billing().get("code_rules", {}) if hasattr(bm, "load_master_billing") else {}
    except Exception:
        code_rules = {}

    groups = {}
    for mm in (mm_list or []):
        if not isinstance(mm, dict):
            continue
        c_digits = bm.clean_dial_code_str(mm.get("dial_code")) if hasattr(bm, "clean_dial_code_str") else ""
        root_name = None
        if c_digits and code_rules:
            min_l = 4 if c_digits.startswith("1") else 1
            max_l = 4 if c_digits.startswith("1") else 3
            for l in range(min_l, min(len(c_digits), max_l) + 1):
                if c_digits[:l] in code_rules and code_rules[c_digits[:l]][2]:
                    root_name = code_rules[c_digits[:l]][2]
                    break
        raw_d = root_name or str(mm.get("canonical_destination") or mm.get("destination") or "").strip()
        country = _extract_parent_country_name(raw_d) or raw_d or "Other"
        c_key = country.title() if country.islower() or country.isupper() else country
        groups.setdefault(c_key, []).append(mm)

    ordered_labels = []
    label_map = {}
    for c_name in sorted(groups.keys()):
        items = groups[c_name]
        transitions = []
        for it in items:
            t = f"{it.get('vendor_pulse', '?')}→{it.get('standard_pulse', '?')}"
            if t not in transitions:
                transitions.append(t)
        trans_txt = ", ".join(transitions[:2]) + ("..." if len(transitions) > 2 else "")
        lbl = f"{c_name} ({trans_txt} • {len(items):,} code{'s' if len(items) != 1 else ''})"
        ordered_labels.append(lbl)
        label_map[lbl] = items
    return ordered_labels, label_map


def _apply_selective_mismatches(df_curr, selected_mm, all_mm, new_eff_date=None, is_customer=False, manual_override_codes=None):
    """
    Applies Country Billing ONLY for selected_mm rows, recomputes remaining mismatches,
    and returns (df_fixed, remaining_mm, xl_bytes, csv_bytes).
    """
    df_fixed = (
        bm.apply_standard_billing_to_dataframe(df_curr, selected_mm, new_effective_date=new_eff_date)
        if (selected_mm and hasattr(bm, "apply_standard_billing_to_dataframe"))
        else df_curr.copy()
    )
    selected_codes = {str(m.get("dial_code", "")).strip() for m in (selected_mm or [])}
    selected_rows = {m.get("row_idx") for m in (selected_mm or []) if m.get("row_idx") is not None}
    remaining = [
        m for m in (all_mm or [])
        if (m.get("row_idx") not in selected_rows) and (str(m.get("dial_code", "")).strip() not in selected_codes)
    ]
    if is_customer:
        xl_bytes = generate_customer_excel_bytes(df_fixed, sheet_name="Rate_Amendment")
    else:
        xl_bytes = core_engine.generate_target_excel_bytes(df_fixed)
    csv_bytes = core_engine.generate_target_csv_bytes(df_fixed)
    return df_fixed, remaining, xl_bytes, csv_bytes


def import_destination_from_master(target_dest, scope="All", new_rate_str="0.0", source="CC", eff_date_str="2026-02-01", existing_dial_codes=None, pulse_min=None, pulse_inc=None):
    import re
    import pandas as pd

    df_m = get_master_reference_df(source)
    if df_m.empty:
        return pd.DataFrame(), 0

    mask, clean_dest, eff_scope = match_destination_rows(df_m, target_dest, scope)
    if mask.sum() == 0:
        return pd.DataFrame(), 0

    df_sub = df_m[mask].copy()

    nanp_pattern = r'\b(?:USA|UNITED STATES|CANADA|PUERTO RICO)\b'
    df_sub = df_sub[~df_sub['Summary'].astype(str).str.contains(nanp_pattern, case=False, na=False)]

    if df_sub.empty:
        return pd.DataFrame(), 0

    res_df = pd.DataFrame()
    res_df['Dial Code'] = df_sub['Dial Code'].astype(str).str.strip()
    res_df['Summary'] = df_sub['Summary'].astype(str).str.strip()
    res_df['New Rate'] = format_telecom_rate(new_rate_str)
    if pulse_min is not None and pulse_inc is not None:
        res_df['Minimum'] = str(pulse_min)
        res_df['Increment'] = str(pulse_inc)
    else:
        res_df['Minimum'] = df_sub['Minimum'].astype(str).str.strip() if 'Minimum' in df_sub.columns else '1'
        res_df['Increment'] = df_sub['Increment'].astype(str).str.strip() if 'Increment' in df_sub.columns else '1'
    res_df['Effective Date'] = str(eff_date_str)

    # STRICT DEDUPLICATION: Exclude any dial code already present in customer sheet!
    if existing_dial_codes:
        existing_set = set(str(c).strip() for c in existing_dial_codes)
        res_df = res_df[~res_df['Dial Code'].isin(existing_set)]

    # Deduplicate newly added rows themselves
    res_df = res_df.drop_duplicates(subset=['Dial Code'], keep='first').reset_index(drop=True)
    return res_df, len(res_df)

_master_code_map_cache = None
_master_code_map_sig = None
def get_master_code_map():
    global _master_code_map_cache, _master_code_map_sig
    import json
    json_path = os.path.join(os.path.dirname(__file__), "templates", "master_code_map.json")
    cur_sig = ""
    try:
        import billing_manager as bm
        cur_sig = bm.file_signature(json_path).get("sha256", "")
    except Exception:
        cur_sig = str(os.path.getmtime(json_path)) if os.path.exists(json_path) else ""
    if _master_code_map_cache is not None and _master_code_map_sig == cur_sig:
        return _master_code_map_cache
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                _master_code_map_cache = json.load(f)
                _master_code_map_sig = cur_sig
                return _master_code_map_cache
        except Exception:
            pass
    _master_code_map_cache = {}
    _master_code_map_sig = cur_sig
    return _master_code_map_cache

def get_country_breakouts_from_df(df, query):
    """
    Extracts all Fixed and Mobile breakouts and their exact dial codes from df for query.
    Enriches generic descriptions (like 'GHANA MOBILE') with Master operator names (e.g. MTN, Vodafone, Airtel Tigo).
    Returns:
    {
        'fixed': [('⭐ All Fixed', [all_fixed_codes], total_rows), ('Ghana Accra', ['23321'], 1), ...],
        'mobile': [('⭐ All Mobile', [all_mob_codes], total_rows), ('Ghana mobile MTN', ['23324', ...], 15), ...]
    }
    """
    import re
    if df is None or not isinstance(df, pd.DataFrame) or df.empty or not query:
        return {'fixed': [], 'mobile': []}
    
    # Auto-resolve Destination/Summary column
    sum_col = next((c for c in df.columns if str(c).strip().lower() in ['summary', 'rate summary', 'ratesummary', 'rate sumr', 'destination', 'country', 'description']), None)
    if not sum_col:
        sum_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['summary', 'destination', 'rate sum'])), None)
    # Auto-resolve Dial Code column
    code_col = next((c for c in df.columns if str(c).strip().lower() in ['dial code', 'dialcode', 'rate key', 'ratekey', 'code', 'prefix']), None)
    if not code_col:
        code_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['dial', 'code', 'prefix', 'key'])), None)

    if not sum_col or not code_col:
        return {'fixed': [], 'mobile': []}

    q = str(query or '').strip().lower()
    clean_q, _ = resolve_destination_and_scope(q, "All")
    clean_q = clean_q.lower()
    if not clean_q or len(clean_q) < 2:
        clean_q = q
    if len(clean_q) < 2:
        return {'fixed': [], 'mobile': []}

    c_key = (id(df), len(df), clean_q)
    b_cache = globals().get("_BREAKOUT_MEM_CACHE")
    if isinstance(b_cache, dict) and c_key in b_cache:
        return b_cache[c_key]

    idx_fn = globals().get("_get_df_lookup_index")
    if callable(idx_fn):
        idx_obj = idx_fn(df)
        sum_lower = idx_obj["sum_lower"]
        is_mob_all = idx_obj["is_mob_mask"]
    else:
        sum_lower = df[sum_col].fillna("").astype(str).str.lower()
        is_mob_all = sum_lower.str.contains(r'\b(?:mobile|cell|mob|cellular|wireless)\b', regex=True, na=False)

    c_mask = tiered_destination_mask(sum_lower, clean_q)
    if int(c_mask.sum()) == 0:
        _alt_bo = {
            "luxembourg": "luxemburg",
            "luxemburg": "luxembourg",
            "kyrgyzstan": "kyrgistan",
            "kyrgistan": "kyrgyzstan",
            "philippines": "philipines",
            "macao": "macau",
            "macau": "macao",
        }
        if clean_q in _alt_bo:
            c_mask = tiered_destination_mask(sum_lower, _alt_bo[clean_q])
    if int(c_mask.sum()) == 0:
        words = [w for w in re.split(r'[\s\-_]+', clean_q) if len(w) > 1]
        if words and not (len(words) == 1 and _is_known_destination_name(words[0])):
            w_mask = _word_prefix_mask(sum_lower, words[0])
            for w in words[1:]:
                w_mask = w_mask & _word_prefix_mask(sum_lower, w)
            c_mask = w_mask
    if int(c_mask.sum()) == 0:
        res_empty = {'fixed': [], 'mobile': []}
        if isinstance(b_cache, dict):
            b_cache[c_key] = res_empty
        return res_empty

    sub = df[c_mask]
    is_mob = is_mob_all[c_mask]

    df_fix = sub[~is_mob]
    df_mob = sub[is_mob]

    code_map = get_master_code_map()

    def _build_group(df_grp, all_lbl):
        out_res = []
        if len(df_grp) == 0:
            return out_res
        codes_arr = [str(x).strip() for x in df_grp[code_col].tolist()]
        sums_arr = [str(x).strip() for x in df_grp[sum_col].tolist()]
        out_res.append((all_lbl, list(dict.fromkeys(codes_arr)), len(df_grp)))
        resolved = {}
        for c_val, s_sheet in zip(codes_arr, sums_arr):
            dest_label = code_map.get(c_val) or s_sheet
            resolved.setdefault(dest_label, []).append(c_val)
        for s_lbl, codes in resolved.items():
            u_codes = list(dict.fromkeys(codes))
            out_res.append((s_lbl, u_codes, len(u_codes)))
        return out_res

    fixed_res = _build_group(df_fix, '⭐ All Fixed')
    mobile_res = _build_group(df_mob, '⭐ All Mobile')
    out_full = {'fixed': fixed_res, 'mobile': mobile_res}
    if isinstance(b_cache, dict):
        if len(b_cache) > 256:
            b_cache.clear()
        b_cache[c_key] = out_full
    return out_full

def lookup_destination_current_pulse(df, target_dest, scope="All", dial_codes=None):
    """
    Looks up current (Minimum, Increment) pulse from dataframe for target_dest or explicit dial_codes.
    Memoized per dataframe & query so repeat clicks never re-scan 200k-row sheets.
    """
    import re
    if df is None or not isinstance(df, pd.DataFrame) or df.empty or (not target_dest and not dial_codes):
        return None, 0
    p_cache = globals().get("_PULSE_MEM_CACHE")
    pk = (id(df), len(df), str(target_dest or "").strip().lower(), str(scope), tuple(dial_codes) if dial_codes else None)
    if isinstance(p_cache, dict) and pk in p_cache:
        return p_cache[pk]
    try:
        idx_fn = globals().get("_get_df_lookup_index")
        if callable(idx_fn):
            idx_obj = idx_fn(df)
            code_str = idx_obj["code_str"]
        else:
            code_col = next((c for c in df.columns if str(c).strip().lower() in ['dial code', 'dialcode', 'rate key', 'ratekey', 'code', 'prefix']), None)
            if not code_col:
                code_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['dial', 'code', 'prefix', 'key'])), None)
            if not code_col:
                code_col = 'Dial Code' if 'Dial Code' in df.columns else df.columns[0]
            code_str = df[code_col].fillna("").astype(str).str.strip()

        if dial_codes:
            clean_codes = set(str(c).strip() for c in dial_codes)
            mask = code_str.isin(clean_codes)
        else:
            mask, _, _ = match_destination_rows(df, target_dest, scope)
        count = int(mask.sum())
        res = (None, count)
        if count > 0:
            sub_df = df[mask]
            min_col = next((c for c in sub_df.columns if str(c).strip().lower() in ['minimum', 'min', 'dur min', 'initial_increment']), None)
            inc_col = next((c for c in sub_df.columns if str(c).strip().lower() in ['increment', 'inc', 'dur inc', 'subsequent_increment']), None)
            dur_col = next((c for c in sub_df.columns if 'min/inc' in str(c).strip().lower() or 'dur' in str(c).strip().lower()), None)
            if dur_col and (not min_col or not inc_col):
                dur_val = str(sub_df[dur_col].dropna().iloc[0]).strip()
                m = re.search(r'(\d+)\s*/\s*(\d+)', dur_val)
                if m:
                    res = (f"{m.group(1)}/{m.group(2)}", count)
            elif min_col and inc_col:
                m_val = str(sub_df[min_col].dropna().iloc[0]).split('.')[0].strip()
                i_val = str(sub_df[inc_col].dropna().iloc[0]).split('.')[0].strip()
                if m_val and i_val:
                    res = (f"{m_val}/{i_val}", count)
        if isinstance(p_cache, dict):
            if len(p_cache) > 256:
                p_cache.clear()
            p_cache[pk] = res
        return res
    except Exception:
        pass
    return None, 0

def generate_customer_excel_bytes(df_clean, sheet_name="Rate_Amendment"):
    """
    Ultra-fast OOXML Excel generator matching 'Vendor Sample sheet.xlsx' (<0.7s for 65,000 rows):
    - Sheet Name: 'Rate_Amendment'
    - Headers: ['Dial Code', 'Summary', 'New Rate', 'Eff. Date', 'Minimum', 'Increment']
    - AutoFilter, Column widths, and Silver Header styling.
    - Eff. Date: Native datetime.date with number_format = 'mm-dd-yy'
    - New Rate: Numeric float matching standard template
    """
    import datetime
    import pandas as pd

    codes = df_clean['Dial Code'].astype(str).str.split('.').str[0].str.strip().tolist() if 'Dial Code' in df_clean.columns else [''] * len(df_clean)
    sums = df_clean['Summary'].astype(str).str.strip().tolist() if 'Summary' in df_clean.columns else [''] * len(df_clean)
    if 'New Rate' in df_clean.columns:
        safe_fn = core_engine.safe_rate_float
        rates = [safe_fn(v) for v in df_clean['New Rate'].tolist()]
    else:
        rates = [None] * len(df_clean)

    ist_today = core_engine.get_ist_today() if hasattr(core_engine, "get_ist_today") else (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
    date_col = 'Eff. Date' if 'Eff. Date' in df_clean.columns else ('Effective Date' if 'Effective Date' in df_clean.columns else None)
    if '_dt_obj' in df_clean.columns:
        parsed_objs = [d if isinstance(d, datetime.date) and not isinstance(d, datetime.datetime) else (d.date() if hasattr(d, 'date') else None) for d in df_clean['_dt_obj'].tolist()]
        if date_col and any(x is None for x in parsed_objs):
            fb_objs, _ = core_engine.parse_date_series_smart(df_clean[date_col])
            parsed_objs = [o if o is not None else fb for o, fb in zip(parsed_objs, fb_objs)]
        eff_dates = [o if o is not None else ist_today for o in parsed_objs]
    elif date_col:
        parsed_objs, _ = core_engine.parse_date_series_smart(df_clean[date_col])
        eff_dates = [o if o is not None else ist_today for o in parsed_objs]
    else:
        eff_dates = [ist_today] * len(df_clean)

    if 'Minimum' in df_clean.columns:
        mins = pd.to_numeric(df_clean['Minimum'], errors='coerce').fillna(1).astype(int).tolist()
    else:
        mins = [1] * len(df_clean)
    if 'Increment' in df_clean.columns:
        incs = pd.to_numeric(df_clean['Increment'], errors='coerce').fillna(1).astype(int).tolist()
    else:
        incs = [1] * len(df_clean)

    if hasattr(core_engine, "write_fast_xlsx_bytes"):
        return core_engine.write_fast_xlsx_bytes(
            sheet_name,
            ['Dial Code', 'Summary', 'New Rate', 'Eff. Date', 'Minimum', 'Increment'],
            [codes, sums, rates, eff_dates, mins, incs],
            widths=[11.0, 44.0, 14.5, 13.0, 10.0, 10.5],
            date_col_idx=3,
        )

    import io, gc
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    out_df = pd.DataFrame({
        'Dial Code': codes, 'Summary': sums, 'New Rate': rates,
        'Eff. Date': eff_dates, 'Minimum': mins, 'Increment': incs,
    })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        out_df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]
        ws.auto_filter.ref = ws.dimensions
        fill_22 = PatternFill(fill_type='solid', start_color='D9D9D9', end_color='D9D9D9')
        font_hdr = Font(name='Calibri', size=11, bold=True, color='000000')
        align_hdr = Alignment(horizontal='center', vertical='center')
        thin_border = Border(
            left=Side(style='thin', color='BFBFBF'), right=Side(style='thin', color='BFBFBF'),
            top=Side(style='thin', color='BFBFBF'), bottom=Side(style='thin', color='BFBFBF'),
        )
        for col_idx in range(1, 7):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill, cell.font, cell.alignment, cell.border = fill_22, font_hdr, align_hdr, thin_border
        for cell in ws['D'][1:]:
            cell.number_format = 'mm-dd-yy'
        ws.column_dimensions['A'].width = 11.0
        ws.column_dimensions['B'].width = 44.0
        ws.column_dimensions['C'].width = 14.5
        ws.column_dimensions['D'].width = 13.0
        ws.column_dimensions['E'].width = 10.0
        ws.column_dimensions['F'].width = 10.5
    output.seek(0)
    data = output.getvalue()
    gc.collect()
    return data


def process_customer_rate_deck(file_bytes, original_filename, dest_updates, effective_date_val, current_username="kaif", custom_deck_name=None, cached_df=None):
    import io, re, datetime, time
    import pandas as pd
    import billing_manager as bm
    import core_engine

    t0 = time.time()
    try:
        if cached_df is not None and isinstance(cached_df, pd.DataFrame) and len(cached_df) > 0:
            df = cached_df.copy()
        elif str(original_filename).lower().endswith(".csv"):
            df = load_csv_safely(io.BytesIO(file_bytes))
        else:
            df = _read_excel_fast(io.BytesIO(file_bytes), dtype=str)
    except Exception as e:
        return False, f"Could not parse sheet: {e}", None

    # Promote header row if loaded without header (e.g. from load_csv_safely or Excel with title banner)
    needs_header_scan = (
        all(isinstance(c, int) for c in df.columns) or 
        any(str(c).isdigit() for c in df.columns) or
        any(str(c).startswith('Unnamed') for c in df.columns) or
        not any(any(k in str(c).lower() for k in ['dial', 'code', 'prefix', 'key']) for c in df.columns)
    )
    if needs_header_scan:
        # 1. Try core_engine.detect_header_row_and_columns first!
        try:
            h_row, h_map = core_engine.detect_header_row_and_columns(df)
            if h_row is not None and h_row >= 0 and ('dial_code' in h_map or 'destination' in h_map or 'rate' in h_map):
                df.columns = [str(c).strip() for c in df.iloc[h_row].values]
                df = df.iloc[h_row + 1:].copy().reset_index(drop=True)
        except Exception:
            pass
        # 2. Fallback scan if still unnamed or numeric columns
        if any(str(c).startswith('Unnamed') for c in df.columns) or all(isinstance(c, int) for c in df.columns):
            for r_idx in range(min(40, len(df))):
                row_vals = [str(v).strip().lower() for v in df.iloc[r_idx].values]
                has_code = any(any(k in v for k in ['dial code', 'dialing code', 'dialcode', 'code', 'prefix', 'key']) for v in row_vals)
                has_dest = any(any(k in v for k in ['summary', 'dest', 'destination', 'country', 'description']) for v in row_vals)
                has_rate = any(any(k in v for k in ['rate', 'price', 'tariff', 'cost']) for v in row_vals)
                if (has_code and has_dest) or (has_code and has_rate) or (has_dest and has_rate):
                    df.columns = [str(c).strip() for c in df.iloc[r_idx].values]
                    df = df.iloc[r_idx + 1:].copy().reset_index(drop=True)
                    break

    initial_rows = len(df)
    
    # 1. Flexible column normalization with RouteTrust Switch Export Priority
    col_map = {}
    
    # Priority Pass: Exact RouteTrust signatures
    for c in df.columns:
        cl = str(c).strip().lower()
        if any(x == cl for x in ['new dialing code', 'new dial code', 'dialing code', 'dialing_code', 'dialling code', 'dialling_code', 'rate key', 'ratekey', 'rate_key', 'dial code', 'dialcode', 'dial_code', 'dialed digit', 'dialed digits']) and 'Dial Code' not in col_map.values():
            col_map[c] = 'Dial Code'
        elif any(x == cl for x in ['rate summary', 'rate sumr', 'ratesummary', 'ratesumr', 'rate_summary', 'rate_sumr', 'rate sum', 'rates sum', 'destination', 'summary']) and 'Summary' not in col_map.values():
            col_map[c] = 'Summary'
        elif any(x in cl for x in ['inter. rate', 'inter rate', 'inter_rate', 'international rate', 'international_rate', 'inter.rate', 'interrate']) and 'New Rate' not in col_map.values():
            col_map[c] = 'New Rate'
        elif any(x in cl for x in ['dur min', 'dur_min', 'durmin', 'dur_min.', 'dur min.', 'duration min', 'dur. min']) and 'Minimum' not in col_map.values():
            col_map[c] = 'Minimum'
        elif any(x in cl for x in ['dur inc', 'dur_inc', 'durinc', 'dur_inc.', 'dur inc.', 'duration inc', 'dur. inc']) and 'Increment' not in col_map.values():
            col_map[c] = 'Increment'
        elif any(x in cl for x in ['bill unit', 'billing unit', 'pulse', 'billing pulse', 'billing incr', 'bill incr', 'billing step', 'min/inc']) and 'Pulse' not in col_map.values():
            col_map[c] = 'Pulse'
        elif any(x in cl for x in ['start date', 'start_date', 'startdate', 'start_date.', 'start date.', 'effective start date (rate)', 'effective start date']) and 'dialing' not in cl and 'Effective Date' not in col_map.values():
            col_map[c] = 'Effective Date'

    # Second Pass: Standard telecom keyword matching for remaining columns
    for c in df.columns:
        if c in col_map:
            continue
        cl = str(c).strip().lower()
        # Dial Code
        if (any(x in cl for x in ['dial code', 'dialing code', 'dialcode', 'prefix', 'code', 'dst code', 'dest code', 'rate key', 'dst_code']) or cl in ['code', 'dialing', 'dialling']) and 'name' not in cl and 'Dial Code' not in col_map.values():
            col_map[c] = 'Dial Code'
        # Summary / Destination
        elif (any(x in cl for x in ['summary', 'destination', 'country', 'description', 'dest', 'dst', 'area', 'zone']) or cl == 'dest') and 'center' not in cl and 'id' not in cl and 'code' not in cl and 'Summary' not in col_map.values():
            col_map[c] = 'Summary'
        # Rate
        elif (any(x in cl for x in ['new rate', 'current rate', 'tariff', 'price', 'rates', 'rate', 'cost', 'sell rate', 'selling rate', 'cust rate', 'rate/min', 'rate (', 'rate_', 'rate-', 'rate:']) or cl.startswith('rate') or cl == 'rate') and 'intra' not in cl and 'indet' not in cl and not re.search(r'\b(?:eff|date|dated|wef)\b', cl) and 'New Rate' not in col_map.values():
            col_map[c] = 'New Rate'
        # Minimum
        elif any(x in cl for x in ['minimum', 'pulse1', 'min', 'dur min', 'initial']) and 'Minimum' not in col_map.values():
            col_map[c] = 'Minimum'
        # Increment
        elif any(x in cl for x in ['increment', 'interval', 'pulse2', 'inc', 'dur inc', 'subsequent']) and 'Increment' not in col_map.values():
            col_map[c] = 'Increment'
        # Pulse
        elif any(x in cl for x in ['bill unit', 'billing unit', 'pulse', 'billing pulse', 'billing incr', 'bill incr', 'billing step', 'min/inc']) and 'Pulse' not in col_map.values():
            col_map[c] = 'Pulse'
        # Effective Date
        elif any(x in cl for x in ['effective date', 'effective start date', 'effective', 'date', 'start date']) and 'end date' not in cl and 'expiry' not in cl and 'dialing' not in cl and 'Effective Date' not in col_map.values():
            col_map[c] = 'Effective Date'
        # Comments
        elif any(x in cl for x in ['comment', 'remark', 'note', 'status', 'action']) and 'Comments' not in col_map.values():
            col_map[c] = 'Comments'

    # Content fallback: when a header name was not recognised (or points at the wrong data),
    # let the cell values decide. Columns already matched by name are kept as they are.
    try:
        _cols = list(df.columns)
        _probe = pd.DataFrame([_cols] + df.head(600).values.tolist())
        _h_row, _h_map = core_engine.detect_header_row_and_columns(_probe)
        if _h_row == 0 and not _h_map.get('dial_code_split'):
            _field_names = {
                'dial_code': 'Dial Code', 'destination': 'Summary', 'rate': 'New Rate',
                'min': 'Minimum', 'inc': 'Increment', 'pulse': 'Pulse', 'effective_date': 'Effective Date',
            }
            # A name-matched column that holds the wrong kind of data gives way to the content match
            # (all wrong ones are dropped first, so swapped columns are fixed too)
            _drop = []
            for _k, _f, _ratio in (('dial_code', 'Dial Code', core_engine._code_like_ratio),
                                   ('destination', 'Summary', core_engine._text_like_ratio),
                                   ('rate', 'New Rate', core_engine._rate_like_ratio)):
                _src = next((c for c, f in col_map.items() if f == _f), None)
                _i = _h_map.get(_k)
                if _src is None or _i is None or _i >= len(_cols) or _cols[_i] == _src:
                    continue
                _s = df[_src]
                if isinstance(_s, pd.DataFrame):
                    _s = _s.iloc[:, 0]
                if _ratio(_s.head(50).tolist()) < 0.5:
                    _drop.append(_src)
            for _src in _drop:
                col_map.pop(_src, None)
            for _k, _f in _field_names.items():
                _i = _h_map.get(_k)
                if _i is None or _i >= len(_cols) or _f in col_map.values() or _cols[_i] in col_map:
                    continue
                if _k == 'pulse' and ('Minimum' in col_map.values() or 'Increment' in col_map.values()):
                    continue
                if _k in ('min', 'inc') and 'Pulse' in col_map.values():
                    continue
                col_map[_cols[_i]] = _f
    except Exception as _e:
        logging.getLogger("telecom_portal").warning("Customer deck content fallback failed: %s", _e)

    df = df.rename(columns=col_map)
    # Deduplicate columns if multiple columns ended up with the same name
    if any(df.columns.duplicated()):
        df = df.loc[:, ~df.columns.duplicated(keep='first')].copy()

    # Safety Fallback: If any required column still missing, use core_engine column index detector
    if 'Dial Code' not in df.columns or 'Summary' not in df.columns or 'New Rate' not in df.columns:
        try:
            h_row, h_map = core_engine.detect_header_row_and_columns(df)
            if 'dial_code' in h_map and 'Dial Code' not in df.columns:
                df['Dial Code'] = df.iloc[:, h_map['dial_code']]
            if 'destination' in h_map and 'Summary' not in df.columns:
                df['Summary'] = df.iloc[:, h_map['destination']]
            if 'rate' in h_map and 'New Rate' not in df.columns:
                df['New Rate'] = df.iloc[:, h_map['rate']]
            if 'min' in h_map and 'Minimum' not in df.columns:
                df['Minimum'] = df.iloc[:, h_map['min']]
            if 'inc' in h_map and 'Increment' not in df.columns:
                df['Increment'] = df.iloc[:, h_map['inc']]
        except Exception:
            pass

    # Ensure required columns exist
    if 'Dial Code' not in df.columns or 'Summary' not in df.columns or 'New Rate' not in df.columns:
        return False, "Uploaded file must contain Dial Code, Destination/Summary, and Rate columns.", None

    # A lone Minimum or Increment column that actually holds combined values like '60/1' is a Pulse column
    if 'Pulse' not in df.columns and (('Minimum' in df.columns) != ('Increment' in df.columns)):
        _lone = 'Minimum' if 'Minimum' in df.columns else 'Increment'
        _lv = df[_lone]
        if isinstance(_lv, pd.DataFrame):
            _lv = _lv.iloc[:, 0]
        _lv = _lv.dropna().astype(str).str.strip().head(200)
        _lv = _lv[_lv != '']
        if len(_lv) and _lv.str.fullmatch(r'\d{1,3}\s*[/+]\s*\d{1,3}(?:\s*[/+]\s*\d{1,3})?').mean() >= 0.6:
            df = df.rename(columns={_lone: 'Pulse'})

    # Handle combined pulse column (e.g. Bill Unit '60+1', '1+1')
    if 'Pulse' in df.columns and ('Minimum' not in df.columns or 'Increment' not in df.columns):
        def _parse_pulse_val(v):
            nums = [int(x) for x in re.findall(r'\d+', str(v))]
            if len(nums) >= 3:
                nz = [x for x in nums if x > 0]
                if len(nz) >= 2:
                    return str(max(nz[0], nz[1])), str(min(nz[0], nz[1]))
                elif len(nz) == 1:
                    return str(nz[0]), str(nz[0])
                return str(nums[0]), str(nums[1])
            elif len(nums) == 2:
                return str(max(nums[0], nums[1])), str(min(nums[0], nums[1]))
            elif len(nums) == 1:
                return str(nums[0]), str(nums[0])
            return '1', '1'
        parsed_pulses = df['Pulse'].apply(_parse_pulse_val)
        df['Minimum'] = [p[0] for p in parsed_pulses]
        df['Increment'] = [p[1] for p in parsed_pulses]

    if 'Minimum' not in df.columns:
        df['Minimum'] = '1'
    if 'Increment' not in df.columns:
        df['Increment'] = '1'
    if 'Effective Date' not in df.columns:
        df['Effective Date'] = str(effective_date_val)

    # Explode comma-separated dial codes if present (e.g. '9376, 9377')
    if 'Dial Code' in df.columns and df['Dial Code'].astype(str).str.contains(r'[,;]').any():
        df['Dial Code'] = df['Dial Code'].astype(str).str.split(r'[,;]+')
        df = df.explode('Dial Code').reset_index(drop=True)
        df['Dial Code'] = df['Dial Code'].astype(str).str.strip()

    # Filter out footer notes / non-numeric dial codes
    valid_dc_mask = df['Dial Code'].astype(str).str.replace(r'[^\d]', '', regex=True).str.len() > 0
    df = df[valid_dc_mask].reset_index(drop=True)

    # Clean strings
    for col in ['Dial Code', 'Summary', 'New Rate', 'Minimum', 'Increment', 'Effective Date']:
        if col in df.columns:
            s_c = df[col]
            if isinstance(s_c, pd.DataFrame):
                s_c = s_c.iloc[:, 0]
            df[col] = s_c.astype(str).str.strip()
    if 'Effective Date' in df.columns:
        s_d = df['Effective Date']
        if isinstance(s_d, pd.DataFrame):
            s_d = s_d.iloc[:, 0]
        df['Effective Date'] = s_d.astype(str).str.replace(r'\s+\d{2}:\d{2}:\d{2}.*$', '', regex=True)

    # 2. Filter rows where comment contains 'delete'
    deleted_comments_count = 0
    if 'Comments' in df.columns:
        mask_del = df['Comments'].astype(str).str.contains(r'delete', case=False, na=False)
        deleted_comments_count = int(mask_del.sum())
        df = df[~mask_del]

    # 3. Filter specifically USA, Canada, Puerto Rico
    nanp_specific_pattern = r'\b(?:USA|UNITED STATES|CANADA|PUERTO RICO)\b'
    mask_nanp = df['Summary'].astype(str).str.contains(nanp_specific_pattern, case=False, na=False)
    nanp_excluded_count = int(mask_nanp.sum())
    df = df[~mask_nanp]

    # Format all rates to max 6 decimal places (fast list pass)
    df['New Rate'] = [format_telecom_rate(v) for v in df['New Rate'].tolist()]

    # 4. Extract only standard 6 columns in exact order
    target_cols = ['Dial Code', 'Summary', 'New Rate', 'Minimum', 'Increment', 'Effective Date']
    df = df[target_cols].copy()

    # 5. Apply destination rate updates & track inc/dec
    change_summary = []
    dest_labels_for_name = []
    total_rows_updated = 0
    total_new_rows_added = 0
    missing_destinations = []
    added_from_master_summary = []
    eff_date_str = str(effective_date_val)

    touched_dial_codes = set()
    manual_override_codes = set()
    if dest_updates:
        for item in dest_updates:
            target_dest = str(item.get("destination", "")).strip()
            new_rate_raw = item.get("rate")
            scope = str(item.get("scope", "All")).strip()
            pulse_raw = item.get("pulse", "⚙️ Keep Standard")
            explicit_codes = item.get("dial_codes")
            fallback_source = item.get("source")  # "CC", "CLI", or None

            if not target_dest or new_rate_raw is None:
                continue
            try:
                _rate_fn = globals().get("_parse_clean_rate_float")
                if callable(_rate_fn):
                    new_rate_float = _rate_fn(new_rate_raw)
                else:
                    _rs = re.sub(r"\b(?:USD|EUR|GBP|INR|AED)\b", "", re.sub(r"[\$€£¥₹]", "", str(new_rate_raw)), flags=re.I).replace(",", ".").strip()
                    new_rate_float = float(re.search(r"-?\d+(?:\.\d+)?", _rs).group(0))
            except Exception:
                continue

            formatted_new_rate = format_telecom_rate(new_rate_float)
            min_val, inc_val = parse_billing_pulse(pulse_raw)

            breakout_label = item.get("breakout_name")
            if explicit_codes:
                clean_codes_set = set(str(c).strip() for c in explicit_codes)
                match_mask = df['Dial Code'].astype(str).str.strip().isin(clean_codes_set)
                if breakout_label and not str(breakout_label).startswith("⭐"):
                    clean_dest = breakout_label
                elif "fixed" in scope.lower() or "fix" in target_dest.lower():
                    clean_dest = f"{target_dest} fix" if "fix" not in target_dest.lower() else target_dest
                elif "mob" in scope.lower() or "mob" in target_dest.lower():
                    clean_dest = f"{target_dest} mob" if "mob" not in target_dest.lower() else target_dest
                else:
                    clean_dest = target_dest
                eff_scope = scope
                matched_count = int(match_mask.sum())
            else:
                match_mask, clean_dest, eff_scope = match_destination_rows(df, target_dest, scope)
                matched_count = int(match_mask.sum())

            if matched_count > 0:
                for c_code in df.loc[match_mask, 'Dial Code'].dropna():
                    c_str = str(c_code).strip()
                    touched_dial_codes.add(c_str)
                    if min_val is not None and inc_val is not None:
                        manual_override_codes.add(c_str)

                existing_rates_series = pd.to_numeric(df.loc[match_mask, 'New Rate'], errors='coerce')
                existing_rates_pos = existing_rates_series[existing_rates_series > 0].dropna()
                old_avg_rate = existing_rates_pos.mean() if len(existing_rates_pos) > 0 else 0.0
                if pd.isna(old_avg_rate) or old_avg_rate == 0:
                    old_avg_rate = 0.0

                trend = "inc" if new_rate_float >= old_avg_rate else "dec"
                rate_diff = new_rate_float - old_avg_rate

                # Update Rate ONLY on selected breakout/scope, but update Effective Date on ENTIRE parent destination!
                df.loc[match_mask, 'New Rate'] = formatted_new_rate
                date_mask = match_parent_destination_mask(df, target_dest, matched_mask=match_mask)
                df.loc[date_mask, 'Effective Date'] = eff_date_str

                # Apply manual billing pulse override only when explicitly requested
                if min_val is not None and inc_val is not None:
                    df.loc[match_mask, 'Minimum'] = str(min_val)
                    df.loc[match_mask, 'Increment'] = str(inc_val)

                total_rows_updated += matched_count
                dest_labels_for_name.append(f"{clean_dest} {trend}")
                if min_val is not None and inc_val is not None:
                    pulse_disp = f"{min_val}/{inc_val}"
                else:
                    _p_pairs = []
                    for _mv, _iv in zip(df.loc[match_mask, 'Minimum'].tolist(), df.loc[match_mask, 'Increment'].tolist()):
                        _ps = f"{str(_mv).strip()}/{str(_iv).strip()}"
                        if _ps not in _p_pairs and re.match(r'^\d+/\d+$', _ps):
                            _p_pairs.append(_ps)
                    pulse_disp = ", ".join(_p_pairs[:3]) if _p_pairs else "Standard"
                change_summary.append({
                    "destination": clean_dest,
                    "scope": eff_scope,
                    "old_rate": f"{old_avg_rate:.4f}",
                    "new_rate": formatted_new_rate,
                    "pulse": pulse_disp,
                    "_codes": [str(c).strip() for c in df.loc[match_mask, 'Dial Code'].dropna().tolist()],
                    "trend": trend.upper(),
                    "diff": rate_diff,
                    "rows_updated": matched_count,
                    "date_rows_updated": int(date_mask.sum()),
                    "status": "Updated Existing"
                })
            else:
                # Destination missing in customer deck!
                if fallback_source in ["CC", "CLI"]:
                    existing_codes = df['Dial Code'].tolist()
                    df_new_rows, count_added = import_destination_from_master(
                        target_dest,
                        scope=scope,
                        new_rate_str=formatted_new_rate,
                        source=fallback_source,
                        eff_date_str=eff_date_str,
                        existing_dial_codes=existing_codes,
                        pulse_min=min_val,
                        pulse_inc=inc_val
                    )
                    if count_added > 0:
                        df = pd.concat([df, df_new_rows], ignore_index=True)
                        # Propagate Effective Date across any existing parent destination rows too
                        new_codes_set = set(df_new_rows['Dial Code'].dropna().astype(str).str.strip())
                        added_mask = df['Dial Code'].astype(str).str.strip().isin(new_codes_set)
                        date_mask = match_parent_destination_mask(df, target_dest, matched_mask=added_mask)
                        df.loc[date_mask, 'Effective Date'] = eff_date_str
                        total_new_rows_added += count_added
                        dest_labels_for_name.append(f"{clean_dest} new")
                        for c_code in new_codes_set:
                            touched_dial_codes.add(c_code)
                            if min_val is not None and inc_val is not None:
                                manual_override_codes.add(c_code)
                        if min_val is not None and inc_val is not None:
                            pulse_disp = f"{min_val}/{inc_val}"
                        else:
                            _imp_pairs = []
                            for _mv, _iv in zip(df_new_rows['Minimum'].tolist(), df_new_rows['Increment'].tolist()):
                                _ps = f"{str(_mv).strip()}/{str(_iv).strip()}"
                                if _ps not in _imp_pairs and re.match(r'^\d+/\d+$', _ps):
                                    _imp_pairs.append(_ps)
                            pulse_disp = ", ".join(_imp_pairs[:3]) if _imp_pairs else "Standard"
                        added_from_master_summary.append({
                            "destination": clean_dest,
                            "scope": eff_scope,
                            "source": f"Master {fallback_source}",
                            "rows_added": count_added,
                            "new_rate": formatted_new_rate,
                            "pulse": pulse_disp
                        })
                    else:
                        missing_destinations.append({
                            "destination": clean_dest,
                            "scope": eff_scope,
                            "rate": formatted_new_rate,
                            "reason": f"Not found in Customer sheet or Master {fallback_source}"
                        })
                else:
                    missing_destinations.append({
                        "destination": clean_dest,
                        "scope": eff_scope,
                        "rate": formatted_new_rate,
                        "reason": "Not found in Customer deck"
                    })

    # Enforce unified Customer/Billing rate policy (blank -> -1; non-China >= $1.00 removed; China >= $1.00 kept)
    df, rate_policy_stats = core_engine.apply_customer_billing_rate_policy(df, format_fn=format_telecom_rate)

    # FINAL STRICT DEDUPLICATION: Guarantees 0 duplicate dial codes in entire deck!
    df = df.drop_duplicates(subset=['Dial Code'], keep='last').reset_index(drop=True)

    # 6. Audit entire deck against Country Billing.xlsx for interactive review + Fix All / Fix Selected
    mismatches = _audit_mismatches_filtered(df, manual_override_codes=manual_override_codes)

    # 7. Build filename respecting exact user-entered deck name (no forced "Name - " prefix)
    if custom_deck_name and str(custom_deck_name).strip():
        base_clean = str(custom_deck_name).strip()
    else:
        base_clean = original_filename.rsplit(".", 1)[0].strip()
    
    u_tag = str(current_username or "kaif").strip().lower()
    if len(dest_labels_for_name) == 1:
        suffix = f"{dest_labels_for_name[0]} {u_tag}"
    elif len(dest_labels_for_name) == 2:
        suffix = f"{dest_labels_for_name[0]} {dest_labels_for_name[1]} {u_tag}"
    elif len(dest_labels_for_name) > 2:
        trends = [c["trend"].lower() for c in change_summary]
        if all(t == "inc" for t in trends):
            suffix = f"Various inc {u_tag}"
        elif all(t == "dec" for t in trends):
            suffix = f"Various dec {u_tag}"
        else:
            suffix = f"Various inc dec {u_tag}"
    else:
        suffix = f"Standardized {u_tag}"

    suggested_full_name = f"{base_clean} {suffix}"
    suggested_full_name = re.sub(r'[/\\:*?\"<>|]', '_', suggested_full_name).strip()
    final_xl_filename = f"{suggested_full_name}.xlsx"
    # Switch CSV filename uses clean base deck name (no A to Z / Updated / inc / dec / user suffix)
    final_csv_filename = core_engine.build_csv_output_filename(base_clean)

    # 8. Generate Styled Excel (Vendor Sample formatting with AutoFilter) and CSV bytes
    xl_bytes = generate_customer_excel_bytes(df, sheet_name="Rate_Amendment")
    csv_bytes = core_engine.generate_target_csv_bytes(df)
    blank_rate_rows = int(df['New Rate'].map(core_engine.safe_rate_float).isna().sum()) if 'New Rate' in df.columns else 0

    elapsed_time = time.time() - t0

    stats = {
        "blank_rate_rows": blank_rate_rows,
        "blank_to_minus1_count": rate_policy_stats.get("blank_to_minus1", 0),
        "high_rate_removed_count": rate_policy_stats.get("high_rate_removed", 0),
        "initial_rows": initial_rows,
        "clean_rows": len(df),
        "deleted_comments_count": deleted_comments_count,
        "nanp_excluded_count": nanp_excluded_count,
        "total_rows_updated": total_rows_updated,
        "total_new_rows_added": total_new_rows_added,
        "destinations_count": len(dest_updates) if dest_updates else 0,
        "duplicate_free": True
    }

    result = {
        "df_clean": df,
        "xl_bytes": xl_bytes,
        "csv_bytes": csv_bytes,
        "filename": final_xl_filename,
        "csv_filename": final_csv_filename,
        "base_clean": base_clean,
        "user_tag": u_tag,
        "dest_labels_for_name": list(dest_labels_for_name),
        "suffix": suffix,
        "mismatches": mismatches,
        "has_mismatch": len(mismatches) > 0,
        "stats": stats,
        "change_summary": change_summary,
        "missing_destinations": missing_destinations,
        "added_from_master_summary": added_from_master_summary,
        "effective_date": eff_date_str,
        "elapsed_time": elapsed_time
    }
    return True, "Success", result

def generate_new_customer_deck_from_master(service_type, trunk_code, customer_name, dest_updates, effective_date_val, current_username="kaif"):
    import io, re, datetime, time, os
    import pandas as pd
    import billing_manager as bm
    import core_engine

    t0 = time.time()
    
    if service_type == "CC":
        p_master = os.path.join(os.path.dirname(__file__), "templates", "CC_Rates_Sheet_2026_02_01.xlsx")
        if not os.path.exists(p_master):
            p_master = r"C:/Vendor Rates\CC_Rates_Sheet_2026_02_01.xlsx"
    else:
        p_master = os.path.join(os.path.dirname(__file__), "templates", "CLI_Rate_sheet_2026_02_01.xlsx")
        if not os.path.exists(p_master):
            p_master = r"C:/Vendor Rates\CLI_Rate_sheet_2026_02_01.xlsx"

    if not os.path.exists(p_master):
        return False, f"Master {service_type} rate sheet not found on server ({p_master}).", None

    try:
        df_master = get_master_reference_df(service_type)
        if df_master is None or len(df_master) == 0:
            df_master = _read_excel_fast(p_master, dtype=str)
        else:
            df_master = df_master.copy()
        df_master.columns = [str(c).strip() for c in df_master.columns]
    except Exception as e:
        return False, f"Could not load Master {service_type} sheet: {e}", None

    resolved_trunk_col = _resolve_master_trunk_column(df_master.columns, trunk_code)
    if not resolved_trunk_col:
        return False, f"Trunk column '{trunk_code}' not found in Master {service_type} sheet.", None

    initial_rows = len(df_master)
    eff_date_str = str(effective_date_val)

    # Build 6-column base dataframe
    df = pd.DataFrame()
    df['Dial Code'] = df_master['Dial Code'].astype(str).str.strip()
    df['Summary'] = df_master['Summary'].astype(str).str.strip()
    df['New Rate'] = df_master[resolved_trunk_col].apply(format_telecom_rate)
    df['Minimum'] = df_master['Minimum'].astype(str).str.strip() if 'Minimum' in df_master.columns else '1'
    df['Increment'] = df_master['Increment'].astype(str).str.strip() if 'Increment' in df_master.columns else '1'
    df['Effective Date'] = eff_date_str

    # Filter specifically USA, Canada, Puerto Rico
    nanp_specific_pattern = r'\b(?:USA|UNITED STATES|CANADA|PUERTO RICO)\b'
    mask_nanp = df['Summary'].astype(str).str.contains(nanp_specific_pattern, case=False, na=False)
    nanp_excluded_count = int(mask_nanp.sum())
    df = df[~mask_nanp].copy().reset_index(drop=True)

    # Destination overrides
    change_summary = []
    dest_labels_for_name = []
    total_rows_updated = 0
    manual_override_codes_new = set()

    if dest_updates:
        for item in dest_updates:
            target_dest = str(item.get("destination", "")).strip()
            new_rate_raw = item.get("rate")
            scope = str(item.get("scope", "All")).strip()
            pulse_raw = item.get("pulse", "⚙️ Keep Standard")
            if not target_dest or new_rate_raw is None:
                continue
            try:
                _rate_fn = globals().get("_parse_clean_rate_float")
                if callable(_rate_fn):
                    new_rate_float = _rate_fn(new_rate_raw)
                else:
                    _rs = re.sub(r"\b(?:USD|EUR|GBP|INR|AED)\b", "", re.sub(r"[\$€£¥₹]", "", str(new_rate_raw)), flags=re.I).replace(",", ".").strip()
                    new_rate_float = float(re.search(r"-?\d+(?:\.\d+)?", _rs).group(0))
            except Exception:
                continue

            formatted_new_rate = format_telecom_rate(new_rate_float)
            min_val, inc_val = parse_billing_pulse(pulse_raw)
            explicit_codes = item.get("dial_codes")

            breakout_label = item.get("breakout_name")
            if explicit_codes:
                clean_codes_set = set(str(c).strip() for c in explicit_codes)
                match_mask = df['Dial Code'].astype(str).str.strip().isin(clean_codes_set)
                if breakout_label and not str(breakout_label).startswith("⭐"):
                    clean_dest = breakout_label
                elif "fixed" in scope.lower() or "fix" in target_dest.lower():
                    clean_dest = f"{target_dest} fix" if "fix" not in target_dest.lower() else target_dest
                elif "mob" in scope.lower() or "mob" in target_dest.lower():
                    clean_dest = f"{target_dest} mob" if "mob" not in target_dest.lower() else target_dest
                else:
                    clean_dest = target_dest
                eff_scope = scope
                matched_count = int(match_mask.sum())
            else:
                match_mask, clean_dest, eff_scope = match_destination_rows(df, target_dest, scope)
                matched_count = int(match_mask.sum())

            if matched_count > 0:
                if min_val is not None and inc_val is not None:
                    for c_code in df.loc[match_mask, 'Dial Code'].dropna():
                        manual_override_codes_new.add(str(c_code).strip())

                existing_rates_series = pd.to_numeric(df.loc[match_mask, 'New Rate'], errors='coerce')
                existing_rates_pos = existing_rates_series[existing_rates_series > 0].dropna()
                old_avg_rate = existing_rates_pos.mean() if len(existing_rates_pos) > 0 else 0.0
                if pd.isna(old_avg_rate) or old_avg_rate == 0:
                    old_avg_rate = 0.0

                trend = "inc" if new_rate_float >= old_avg_rate else "dec"
                rate_diff = new_rate_float - old_avg_rate

                # Update Rate ONLY on selected breakout/scope, but update Effective Date on ENTIRE parent destination!
                df.loc[match_mask, 'New Rate'] = formatted_new_rate
                date_mask = match_parent_destination_mask(df, target_dest, matched_mask=match_mask)
                df.loc[date_mask, 'Effective Date'] = eff_date_str

                if min_val is not None and inc_val is not None:
                    df.loc[match_mask, 'Minimum'] = str(min_val)
                    df.loc[match_mask, 'Increment'] = str(inc_val)

                total_rows_updated += matched_count
                dest_labels_for_name.append(f"{clean_dest} {trend}")
                pulse_disp = f"{min_val}/{inc_val}" if (min_val is not None and inc_val is not None) else "Standard"
                change_summary.append({
                    "destination": clean_dest,
                    "scope": eff_scope,
                    "new_rate": formatted_new_rate,
                    "pulse": pulse_disp,
                    "_codes": [str(c).strip() for c in df.loc[match_mask, 'Dial Code'].dropna().tolist()],
                    "rows_updated": matched_count,
                    "date_rows_updated": int(date_mask.sum()),
                    "is_new_deck": True
                })

    # Enforce unified Customer/Billing rate policy (blank -> -1; non-China >= $1.00 removed; China >= $1.00 kept)
    df, rate_policy_stats_new = core_engine.apply_customer_billing_rate_policy(df, format_fn=format_telecom_rate)

    # FINAL STRICT DEDUPLICATION: Guarantees 0 duplicate dial codes in entire deck!
    df = df.drop_duplicates(subset=['Dial Code'], keep='last').reset_index(drop=True)

    # Auto-apply Country Billing.xlsx standard billing to un-overridden rows so new decks are 100% standardized
    pre_mm = _audit_mismatches_filtered(df, manual_override_codes=manual_override_codes_new)
    if pre_mm:
        df = bm.apply_standard_billing_to_dataframe(df, pre_mm)

    # Refresh Billing Pulse column in summary table with actual applied Min/Inc (e.g. 60/60, 1/1)
    if change_summary:
        _dc_pulse_map = {
            str(_c).strip(): f"{str(_m).strip()}/{str(_i).strip()}"
            for _c, _m, _i in zip(df['Dial Code'].tolist(), df['Minimum'].tolist(), df['Increment'].tolist())
        }
        for _cs in change_summary:
            _codes_cs = _cs.pop("_codes", None) or []
            if _cs.get("pulse") == "Standard" and _codes_cs:
                _seen_p = []
                for _c in _codes_cs:
                    _pv = _dc_pulse_map.get(_c)
                    if _pv and _pv not in _seen_p:
                        _seen_p.append(_pv)
                if _seen_p:
                    _cs["pulse"] = ", ".join(_seen_p[:3])

    # Audit entire generated deck against Country Billing.xlsx (should be 0 mismatches unless explicitly overridden)
    mismatches = _audit_mismatches_filtered(df, manual_override_codes=manual_override_codes_new)

    # Build clean filename following Kaif's exact formula:
    # 1 dest: {Customer} {Dest1} new with A-Z {username}
    # 2 dest: {Customer} {Dest1} {Dest2} new with A-Z {username}
    # >2 or 0 dest: {Customer} A to Z new {username}
    c_clean = re.sub(r'[^a-zA-Z0-9_\-\s]+', '', str(customer_name).strip())
    if not c_clean:
        c_clean = "New Customer"

    u_tag = str(current_username or "kaif").strip().lower()

    clean_dest_list = []
    if dest_updates:
        for it in dest_updates:
            d_str = str(it.get("destination", "")).strip()
            if d_str and d_str not in clean_dest_list:
                clean_dest_list.append(d_str)

    if len(clean_dest_list) == 1:
        suffix = f"{clean_dest_list[0]} new with A-Z {u_tag}"
    elif len(clean_dest_list) == 2:
        suffix = f"{clean_dest_list[0]} {clean_dest_list[1]} new with A-Z {u_tag}"
    else:
        suffix = f"A to Z new {u_tag}"

    suggested_full_name = f"{c_clean} {suffix}"
    suggested_full_name = re.sub(r'[/\\:*?\"<>|]', '_', suggested_full_name).strip()
    final_xl_filename = f"{suggested_full_name}.xlsx"
    # Switch CSV filename uses clean customer deck name (no new with A-Z / user suffix)
    final_csv_filename = core_engine.build_csv_output_filename(c_clean)

    # Generate Styled Excel matching Vendor Sample sheet exactly
    xl_bytes = generate_customer_excel_bytes(df, sheet_name="Rate_Amendment")
    csv_bytes = core_engine.generate_target_csv_bytes(df)
    blank_rate_rows = int(df['New Rate'].map(core_engine.safe_rate_float).isna().sum()) if 'New Rate' in df.columns else 0

    elapsed_time = time.time() - t0

    stats = {
        "blank_rate_rows": blank_rate_rows,
        "blank_to_minus1_count": rate_policy_stats_new.get("blank_to_minus1", 0),
        "high_rate_removed_count": rate_policy_stats_new.get("high_rate_removed", 0),
        "initial_rows": initial_rows,
        "clean_rows": len(df),
        "deleted_comments_count": 0,
        "nanp_excluded_count": nanp_excluded_count,
        "total_rows_updated": total_rows_updated,
        "destinations_count": len(dest_updates) if dest_updates else 0
    }

    result = {
        "df_clean": df,
        "xl_bytes": xl_bytes,
        "csv_bytes": csv_bytes,
        "filename": final_xl_filename,
        "csv_filename": final_csv_filename,
        "base_clean": f"{c_clean} ({trunk_code} {service_type})",
        "suffix": suffix,
        "mismatches": mismatches,
        "has_mismatch": len(mismatches) > 0,
        "stats": stats,
        "change_summary": change_summary,
        "effective_date": eff_date_str,
        "elapsed_time": elapsed_time
    }
    return True, "Success", result

def parse_bulk_rate_text(raw_text, items_key="cust_dest_items"):
    """
    Parses bulk pasted rate text from Email/WhatsApp/Excel into destination items.
    Handles multi-line entries, '/' or Fix/Mob pairs, inline billing pulses (1/1, 60/1, 60/60, 30/6),
    tab/pipe/dash/colon/@ separators, dial codes (+93 - 0.055), and auto-ignores currency symbols
    ($, €, £, ¥, ₹, USD/EUR/GBP/INR/AED) and noise words (All, CC, CLI, ANI, NCLI, Direct, A-Z, Pure, etc.)
    while preserving country names cleanly (e.g. United Arab Emirates, New Zealand, Thailand VOIP).
    Returns list of dicts with dest, scope, breakout_label, rate, and pulse.
    """
    if not raw_text or not str(raw_text).strip():
        return []

    _SCOPE_FIX = "☎️ Fixed Only"
    _SCOPE_MOB = "📱 Mobile Only"
    _SCOPE_ALL = "🌐 All"

    _PULSE_OPT_MAP = {
        "1/1": "⚡ 1/1 (Per Sec)",
        "60/1": "⚡ 60/1 (1m/1s)",
        "60/60": "⚡ 60/60 (Per Min)",
        "30/6": "⚡ 30/6 (30s/6s)",
    }

    _NOISE_LINE_RE = re.compile(
        r"^(?:"
        r"(?:rate|price|tariff|offer)\s*(?:list|sheet|deck|update|table)?|"
        r"(?:please\s+find|pfa|kindly|below\s+are|updated\s+rates).*|"
        r"(?:hi|hello|dear|hey)(?:[\s,!].*)?|"
        r"(?:thanks|thank\s+you|regards|best(?:\s+regards)?|warm\s+regards|cheers)(?:[\s,&!].*)?|"
        r"(?:sent\s+from|sent\s+via)\b.*|"
        r"destination\s+rate.*|country\s+rate.*"
        r"):?$",
        re.IGNORECASE,
    )
    _NOISE_NAME_WORDS = {"hi", "hello", "dear", "hey", "thanks", "thank you", "regards", "best", "cheers", "rate", "rates", "list", "price", "effective", "date"}

    def _scope_from_token(tok):
        t = str(tok or "").strip().lower()
        if any(k in t for k in ("fix", "proper", "landline")):
            return _SCOPE_FIX
        if any(k in t for k in ("mob", "cell", "wireless")):
            return _SCOPE_MOB
        return _SCOPE_ALL

    def _strip_noise_inline(s):
        out = re.sub(r"[\$€£¥₹]", " ", str(s or ""))
        out = re.sub(r"\b(?:USD|EUR|GBP|INR|AED)\b", " ", out, flags=re.IGNORECASE)
        out = re.sub(r"\b(?:new\s+(?:rate|rates|offer|offers|price|prices|route|routes)|a\s+to\s+z|a\s*-\s*z|non[\s-]*cli)\b", " ", out, flags=re.IGNORECASE)
        out = re.sub(r"\b(?:all|cc|cli|ani|ncli|tdm|sip|direct|retail|wholesale|route|routes|az|offer|offers|rate|rates|live|pure|clean|fas|white|grey|gray)\b", " ", out, flags=re.IGNORECASE)
        out = re.sub(r"\(\s*\)|\[\s*\]", " ", out)
        return re.sub(r"\s+", " ", out).strip()

    def _clean_dest_name(name):
        s = _strip_noise_inline(name)
        s = re.sub(r"^[\-\:\=\|\•\*\d\.\)\(\s]+(?=[A-Za-z])", "", s)
        s = re.sub(r"^\+(?=\d)", "", s)
        s = re.sub(r"[\s\-:=|@]+$", "", s)
        return re.sub(r"\s+", " ", s).strip()

    parsed_items = []
    block_country = ""

    for raw_line in re.split(r"[\n\r]+", str(raw_text).strip()):
        line = raw_line.strip()
        if not line:
            block_country = ""
            continue
        if _NOISE_LINE_RE.match(line):
            continue

        # Preserve inline billing pulses (1/1, 60/1, 60/60, 30/6) before '/' Fix/Mob splitting
        clean_line = re.sub(r"\b(1/1|60/1|60/60|30/6)\b", lambda m: f" __PULSE_{m.group(1).replace('/', '_')}__ ", line)
        clean_line = _strip_noise_inline(clean_line.replace("\t", " ").replace("|", " "))
        # Strip leading list bullets like "• " or "1) " or "1. " when text follows
        clean_line = re.sub(r"^(?:[\•\*]+|\d+\s*[\.\)])\s*(?=[A-Za-z\+])", "", clean_line)
        clean_line = re.sub(r"\s+", " ", clean_line).strip()
        if not clean_line or _NOISE_LINE_RE.match(clean_line):
            continue

        # Check standalone country heading line followed by Fix/Mobile lines below it
        line_wo_pulse = re.sub(r"__PULSE_\d+_\d+__", "", clean_line).strip()
        if not re.search(r"\d", line_wo_pulse) and "/" not in clean_line and len(line_wo_pulse) >= 2:
            cand_hdr = _clean_dest_name(line_wo_pulse)
            if cand_hdr and cand_hdr.lower() not in _NOISE_NAME_WORDS:
                block_country = cand_hdr
            continue

        # Split '/' segments, and also split comma/semicolon ONLY when trailing segment has Fix/Mobile breakout + number
        slash_parts = [p.strip() for p in clean_line.split("/") if p.strip()]
        parts = []
        for sp in slash_parts:
            sub_segs = re.split(
                r"\s*[,;]\s+(?=(?:fix(?:ed)?|proper|landline|mob(?:ile)?|cell(?:ular)?|wireless)\b.*?\d)",
                sp,
                flags=re.IGNORECASE,
            )
            parts.extend([seg.strip() for seg in sub_segs if seg.strip()])

        line_country = ""

        for part in parts:
            dest = ""
            scope = _SCOPE_ALL
            rate = ""
            pulse_opt = "⚙️ Keep Standard"

            pm = re.findall(r"__PULSE_(\d+)_(\d+)__", part)
            if pm:
                p_tok = f"{pm[-1][0]}/{pm[-1][1]}"
                pulse_opt = _PULSE_OPT_MAP.get(p_tok, "⚙️ Keep Standard")
            work_part = re.sub(r"\s*__PULSE_\d+_\d+__\s*", " ", part).strip()
            work_part = re.sub(r"\(\s*\)|\[\s*\]", " ", work_part).strip()
            work_part = re.sub(r"\s+", " ", work_part)
            if not work_part:
                continue

            # 1) Continuation without country: "Fix - 0.014" or "Mobile @ 0.021" (after / or header line)
            m_cont = re.match(
                r"^(Fix(?:ed)?|Proper|Landline|Mobile|Mob|Cell(?:ular)?|Wireless)\s*[-:=@]?\s*(\d+(?:\.\d+)?)\s*$",
                work_part,
                re.IGNORECASE,
            )
            if m_cont:
                ctx_country = line_country or block_country
                if not ctx_country:
                    continue
                dest = ctx_country
                scope = _scope_from_token(m_cont.group(1))
                rate = m_cont.group(2).strip()
            else:
                # 2) Country + Fix/Mobile breakout + rate:
                #    "Japan - Fix - 0.014", "United Kingdom - Fix 0.068", "Japan Fix: 0.014", "UK Mob @ 0.016"
                m_bo = re.match(
                    r"^(.+?)(?:\s*[-:=@]\s*|\s+)(Fix(?:ed)?|Proper|Landline|Mobile|Mob|Cell(?:ular)?|Wireless)\s*[-:=@]?\s*(\d+(?:\.\d+)?)\s*$",
                    work_part,
                    re.IGNORECASE,
                )
                if m_bo:
                    dest = _clean_dest_name(m_bo.group(1))
                    scope = _scope_from_token(m_bo.group(2))
                    rate = m_bo.group(3).strip()
                else:
                    # 3) Explicit dial code + separator + rate: "93 - 0.055", "+93 0.055", "93: 0.055"
                    m_dc = re.match(
                        r"^(?:(\+\d{1,6})\s*[-:=@\s]\s*|(\d{1,6})\s*[-:=@]\s*)(\d+(?:\.\d+)?)\s*$",
                        work_part,
                    )
                    if m_dc:
                        raw_dc = (m_dc.group(1) or m_dc.group(2) or "").lstrip("+").strip()
                        dest = raw_dc
                        scope = _SCOPE_ALL
                        rate = m_dc.group(3).strip()
                    else:
                        # 4) Country + separator (or space) + rate:
                        #    "Chile - 0.004", "Canada 0.012", "Guinea-Bissau - 0.12", "India @ 0.015"
                        m_std = re.match(
                            r"^(.+?)\s*(?:[-:=@]\s*|\s+)(\d+(?:\.\d+)?)\s*$",
                            work_part,
                            re.IGNORECASE,
                        )
                        if m_std:
                            cand_d = _clean_dest_name(m_std.group(1))
                            if re.search(r"[A-Za-z]", cand_d):
                                dest = cand_d
                                scope = _SCOPE_ALL
                                rate = m_std.group(2).strip()

            if not dest or not rate or dest.lower() in _NOISE_NAME_WORDS:
                continue
            try:
                float(rate)
            except ValueError:
                continue

            line_country = dest
            block_country = dest
            parsed_items.append({
                "dest": dest,
                "scope": scope,
                "breakout_label": scope,
                "rate": rate,
                "pulse": pulse_opt,
            })

    return parsed_items


def _detect_sheet_future_dates(df, ref_date):
    """Scans parsed DataFrame's Effective Date column and returns future-date metadata (> ref_date)."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty or ref_date is None:
        return {"count": 0, "max_date": "", "min_date": ""}
    date_col = None
    for c in df.columns:
        cl = str(c).strip().lower()
        if cl in ("effective date", "eff. date", "eff date", "effective_date", "valid from", "date"):
            date_col = c
            break
    if date_col is None:
        for c in df.columns:
            if "eff" in str(c).lower() and "date" in str(c).lower():
                date_col = c
                break
    if date_col is None:
        return {"count": 0, "max_date": "", "min_date": ""}
    s = df[date_col]
    if isinstance(s, pd.DataFrame):
        s = s.iloc[:, 0]
    parsed_dt = pd.to_datetime(s.astype(str).str.strip(), errors="coerce")
    valid = parsed_dt.dropna()
    if valid.empty:
        return {"count": 0, "max_date": "", "min_date": ""}
    future = valid[valid.dt.date > ref_date]
    if future.empty:
        return {"count": 0, "max_date": "", "min_date": ""}
    return {
        "count": int(len(future)),
        "min_date": future.min().date().strftime("%Y-%m-%d"),
        "max_date": future.max().date().strftime("%Y-%m-%d"),
    }


def _merge_pasted_into_customer_items(items_key, prefix, paste_key, clear_widget=False):
    """Parses Quick Paste text into items_key safely (never mutates widget state after instantiation)."""
    raw_txt = str(st.session_state.get(paste_key, "") or "").strip()
    if not raw_txt:
        return 0
    parsed = parse_bulk_rate_text(raw_txt, items_key)
    if not parsed:
        return 0
    cur_items = st.session_state.get(items_key) or []
    existing = [it for it in cur_items if str(it.get("dest", "")).strip() or str(it.get("rate", "")).strip()]
    new_items = existing + parsed
    st.session_state[items_key] = new_items
    for idx, it in enumerate(new_items):
        rk = _dest_row_key(it, idx)
        st.session_state[f"{prefix}_dest_in_{rk}"] = it.get("dest", "")
        st.session_state[f"{prefix}_rate_in_{rk}"] = it.get("rate", "")
        if it.get("breakout_label"):
            st.session_state[f"{prefix}_breakout_sel_{rk}"] = it["breakout_label"]
        if it.get("pulse"):
            st.session_state[f"{prefix}_pulse_in_{rk}"] = it["pulse"]
    if clear_widget:
        st.session_state[f"_clear_{paste_key}"] = True
    return len(parsed)


def _clear_paste_box_cb(items_key, paste_key):
    """on_click callback so clearing Quick Paste happens safely before widget instantiation."""
    st.session_state[items_key] = []
    if paste_key in st.session_state:
        st.session_state[paste_key] = ""


def _split_paste_to_rows_cb(items_key, prefix, paste_key):
    """on_click callback so splitting pasted lines into editable Breakout/Billing rows runs pre-render."""
    added = _merge_pasted_into_customer_items(items_key, prefix, paste_key, clear_widget=False)
    if added > 0 and paste_key in st.session_state:
        st.session_state[paste_key] = ""


def _render_bulk_rate_paste_box(items_key, prefix, key_suffix, heading_title="🎯 Destinations & Rates (Optional)"):
    """Always-open, clutter-free Quick Paste panel (live auto-parsed on submit, zero Preview button)."""
    paste_key = f"{prefix}_bulk_paste_main_{key_suffix}"
    if st.session_state.pop(f"_clear_{paste_key}", False):
        st.session_state[paste_key] = ""

    st.markdown(f"<h5 style='margin: 4px 0 6px 0; padding: 0; color: #0F172A; font-weight: 700;'>{heading_title}</h5>", unsafe_allow_html=True)
    bulk_text = st.text_area(
        "Quick Paste Destinations & Rates",
        height=92,
        key=paste_key,
        placeholder="Paste destinations & rates (e.g. India - 0.012)",
        label_visibility="collapsed",
    )
    raw_txt = str(bulk_text or "").strip()
    live_parsed = parse_bulk_rate_text(raw_txt, items_key) if raw_txt else []
    cur_items = [it for it in (st.session_state.get(items_key) or []) if str(it.get("dest", "")).strip()]

    if live_parsed:
        summary_chips = " &nbsp;•&nbsp; ".join(
            f"<b>{_html.escape(it['dest'])}</b>"
            f"{' (' + _html.escape(it['scope'].split(' ', 1)[-1]) + ')' if it.get('scope') and 'All' not in it['scope'] else ''}"
            f": <code>{_html.escape(it['rate'])}</code>"
            for it in live_parsed[:8]
        )
        more_txt = f" <i>+{len(live_parsed) - 8} more</i>" if len(live_parsed) > 8 else ""
        st.markdown(
            f"<div style='font-size:0.79rem;color:#0F766E;background:#F0FDFA;border:1px solid #CCFBF1;border-radius:7px;padding:5px 10px;margin-top:2px;margin-bottom:6px;'>"
            f"✓ Ready ({len(live_parsed)}): {summary_chips}{more_txt}"
            f"</div>",
            unsafe_allow_html=True,
        )

    if live_parsed or cur_items:
        c_s1, c_s2, _ = st.columns([1.4, 0.9, 1.7], vertical_alignment="center")
        with c_s1:
            if live_parsed:
                st.button(
                    "✏️ Edit Breakout / Billing",
                    key=f"{prefix}_btn_parse_bulk_{key_suffix}",
                    type="secondary",
                    use_container_width=True,
                    on_click=_split_paste_to_rows_cb,
                    args=(items_key, prefix, paste_key),
                )
        with c_s2:
            st.button(
                "🗑️ Clear",
                key=f"{prefix}_btn_clear_bulk_{key_suffix}",
                type="secondary",
                use_container_width=True,
                on_click=_clear_paste_box_cb,
                args=(items_key, paste_key),
            )
    return paste_key


def _dest_row_key(item, idx):
    """Stable id of a destination row: widget keys follow the row, not its position,
    so removing a row never shows the deleted row's values in the next one."""
    if isinstance(item, dict):
        rid = item.get("_rid")
        if not rid:
            import uuid as _uuid
            rid = _uuid.uuid4().hex[:10]
            item["_rid"] = rid
        return rid
    return str(idx)


def on_apply_destination_suggestion(idx, sugg_val, is_new=False, row_key=None):
    prefix = "cust_new_dest_in" if is_new else "cust_dest_in"
    items_key = "cust_new_dest_items" if is_new else "cust_dest_items"
    items = st.session_state.get(items_key) or []
    if idx < len(items):
        items[idx]["dest"] = sugg_val
        row_key = row_key or _dest_row_key(items[idx], idx)
    st.session_state[f"{prefix}_{row_key if row_key is not None else idx}"] = sugg_val

def _commit_portal_billing_fix(item, df_curr, chosen_mm, all_mm, is_customer=False):
    if is_customer:
        ist_fallback = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date().strftime("%Y-%m-%d")
        eff_d = item.get("effective_date") or ist_fallback
    else:
        # Vendor sheets keep the vendor's own Eff. Date on fixed rows (never stamp today's date)
        eff_d = item.get("effective_date") or None
    df_fixed, remaining, new_xl_bytes, new_csv_bytes = _apply_selective_mismatches(
        df_curr, chosen_mm, all_mm, new_eff_date=eff_d, is_customer=is_customer
    )
    if is_customer:
        item["xl_bytes"] = new_xl_bytes
        item["csv_bytes"] = new_csv_bytes
        if item.get("change_summary") and df_fixed is not None:
            _dc_pmap = {
                str(_c).strip(): f"{str(_m).strip()}/{str(_i).strip()}"
                for _c, _m, _i in zip(df_fixed['Dial Code'].tolist(), df_fixed['Minimum'].tolist(), df_fixed['Increment'].tolist())
            }
            for _cs in item["change_summary"]:
                _codes_cs = _cs.get("_codes") or []
                if _codes_cs:
                    _sp = []
                    for _c in _codes_cs:
                        _pv = _dc_pmap.get(_c)
                        if _pv and _pv not in _sp:
                            _sp.append(_pv)
                    if _sp:
                        _cs["pulse"] = ", ".join(_sp[:3])
    else:
        cp = item.get("cached_path")
        if cp:
            with open(cp, "wb") as f_x:
                f_x.write(new_xl_bytes)
        cp_csv = item.get("cached_csv_path")
        if cp_csv:
            with open(cp_csv, "wb") as f_c:
                f_c.write(new_csv_bytes)
    item["df_clean"] = df_fixed
    item["mismatches"] = remaining
    item["has_mismatch"] = len(remaining) > 0


def _render_mismatch_popover_and_fix_all(item, mismatches, c_mm, c_fix, key_prefix, is_customer=False, pop_key=None, fix_key=None):
    """Shared Mismatch Review & Selective/Bulk Fix control for Customer & Vendor portals."""
    df_curr = item.get("df_clean")
    pop_k = pop_key or f"{key_prefix}_popover_mm"
    fix_k = fix_key or f"{key_prefix}_btn_fix_std"
    with c_mm:
        with st.popover(f"⚠️ {len(mismatches)} Mismatch ▾", use_container_width=True, key=pop_k):
            st.markdown(f"**⚠️ {len(mismatches):,} Billing Mismatches Found:**")
            st.caption("Sheet pulse differs from Country Billing.xlsx (Dial Code LPM)")
            lbls, lbl_map = _group_mismatches_by_country(mismatches)
            if lbls:
                picked = st.multiselect(
                    "🎯 Fix Specific Country / Destination(s) Only:",
                    options=lbls,
                    key=f"{key_prefix}_sel_mm_{len(mismatches)}",
                    placeholder="Choose 1 or more countries to fix selectively..."
                )
                if st.button(
                    f"⚡ Fix Selected ({len(picked)})" if picked else "⚡ Fix Selected Only",
                    key=f"{key_prefix}_btn_fix_sel_{len(mismatches)}",
                    type="primary",
                    disabled=(not picked or df_curr is None),
                    use_container_width=True
                ):
                    chosen_mm = [m for l in picked for m in lbl_map.get(l, [])]
                    _commit_portal_billing_fix(item, df_curr, chosen_mm, mismatches, is_customer=is_customer)
                    st.toast(f"✅ Applied Country Billing to {len(picked)} selected destination(s)!")
                    st.rerun()
            mm_table = []
            for mm in mismatches[:100]:
                if isinstance(mm, dict):
                    raw_dest = str(mm.get("destination", "")).strip()
                    canon_dest = str(mm.get("canonical_destination", "")).strip()
                    display_dest = f"{raw_dest} ({canon_dest})" if (canon_dest and raw_dest.lower() != canon_dest.lower()) else raw_dest
                    mm_table.append({
                        "Destination": display_dest,
                        "Dial Code": mm.get("dial_code", ""),
                        "Sheet Pulse": mm.get("vendor_pulse", ""),
                        "Standard Master": mm.get("standard_pulse", "")
                    })
            st.dataframe(pd.DataFrame(mm_table), use_container_width=True, hide_index=True)
    with c_fix:
        if st.button("⚡ Fix All Standard", key=fix_k, type="primary", use_container_width=True):
            if df_curr is not None:
                _commit_portal_billing_fix(item, df_curr, mismatches, mismatches, is_customer=is_customer)
                st.toast("✅ All billing mismatches fixed from Country Billing!")
                st.rerun()


def _reset_customer_dest_state(prefix="cust", clear_result=True):
    """Clears progressive destination widget keys + loaded sheet state so next sheet starts fresh."""
    if prefix == "cust":
        st.session_state.pop("cust_dest_items", None)
        st.session_state.pop("cust_raw_df", None)
        st.session_state.pop("cust_full_parsed_df", None)
        st.session_state.pop("cust_raw_file_name", None)
        st.session_state.pop("cust_raw_file_sig", None)
        st.session_state.pop("cust_deck_name_in", None)
        st.session_state.pop("cust_sheet_future_info", None)
    else:
        st.session_state.pop("cust_new_dest_items", None)
        st.session_state.new_cust_name_in = ""
    if clear_result:
        st.session_state.cust_processed_result = None
    w_prefixes = (
        f"{prefix}_dest_in_",
        f"{prefix}_rate_in_",
        f"{prefix}_scope_",
        f"{prefix}_pulse_",
        f"{prefix}_op_",
        f"{prefix}_edit_rate_",
        f"{prefix}_del_dest_",
        f"{prefix}_lock_rate_",
        f"{prefix}_breakout_sel_",
        f"{prefix}_btn_sugg_",
        f"{prefix}_deck_name_in",
        f"{prefix}_bulk_paste_",
    )
    for k in list(st.session_state.keys()):
        if any(str(k).startswith(wp) for wp in w_prefixes):
            del st.session_state[k]


def get_filtered_base_rate_rows_for_dests(dest_items, session_prefix=None, session_state=None):
    """Returns ONLY custom Base Rate rows matching active entered destination(s), scope, or live Quick Paste text."""
    raw_entries = []
    seen_pairs = set()
    items = dest_items or []
    for idx, it in enumerate(items):
        d = str(it.get("dest", "")).strip()
        if not d and session_prefix and session_state is not None:
            d = str(session_state.get(f"{session_prefix}_dest_in_{it.get('_rid') or idx}", "") or "").strip()
        sc = str(it.get("scope", "All") or "All").strip()
        if d:
            pk = (d.lower(), sc.lower())
            if pk not in seen_pairs:
                seen_pairs.add(pk)
                raw_entries.append((d, sc))
    if session_prefix and session_state is not None:
        p_pref = f"{session_prefix}_bulk_paste_main_"
        for k, v in list(session_state.items()):
            if str(k).startswith(p_pref) and str(v or "").strip():
                for pi in parse_bulk_rate_text(str(v), f"{session_prefix}_dest_items"):
                    pd_d = str(pi.get("dest", "")).strip()
                    pd_sc = str(pi.get("scope", "All") or "All").strip()
                    if pd_d:
                        pk = (pd_d.lower(), pd_sc.lower())
                        if pk not in seen_pairs:
                            seen_pairs.add(pk)
                            raw_entries.append((pd_d, pd_sc))
    active_dests = list(dict.fromkeys(d for d, _ in raw_entries))
    if not active_dests:
        return [], [], []
    disp_rows = []
    seen_countries = set()
    missing_dests = []
    for ad, sc in raw_entries:
        hits = brm.lookup_base_rate(ad, scope=sc, top_n=10, include_fallback=False)
        if hits:
            for h in hits:
                c_name = str(h.get("destination", "")).strip()
                if c_name and c_name.lower() not in seen_countries:
                    seen_countries.add(c_name.lower())
                    disp_rows.append({"Country": c_name, "Base Rate": h.get("rate", "")})
        else:
            if ad not in missing_dests:
                missing_dests.append(ad)
    return disp_rows, active_dests, missing_dests


def _any_customer_dest_missing(df_raw, items_list):
    """True ONLY when at least one entered destination has 0 matching rows in the uploaded sheet."""
    if df_raw is None or not isinstance(df_raw, pd.DataFrame) or df_raw.empty:
        return False
    for it in (items_list or []):
        d_val = str(it.get("dest", "")).strip()
        if not d_val:
            continue
        _, match_cnt = lookup_destination_current_pulse(
            df_raw,
            d_val,
            it.get("scope", "🌐 All"),
            dial_codes=it.get("target_dial_codes"),
        )
        if match_cnt == 0:
            return True
    return False


def _rebuild_customer_deck_filenames_after_import(item, new_dest_label):
    """Updates deck filename cleanly after importing missing destination (e.g. Standardized -> brazil new)."""
    import re, core_engine
    clean_dest = re.sub(r'\s+', ' ', str(new_dest_label or "").strip())
    labels = list(item.get("dest_labels_for_name") or [])
    if clean_dest:
        tag_new = f"{clean_dest} new"
        if tag_new.lower() not in [str(x).lower() for x in labels]:
            labels.append(tag_new)
    item["dest_labels_for_name"] = labels

    base_clean = str(item.get("base_clean") or "").strip()
    u_tag = str(item.get("user_tag") or "kaif").strip().lower()
    if not base_clean:
        cur_f = re.sub(r'\.xlsx$', '', str(item.get("filename") or ""), flags=re.I).strip()
        m_u = re.search(r'\s+([a-z0-9_.-]+)$', cur_f, flags=re.I)
        if m_u and not item.get("user_tag"):
            u_tag = m_u.group(1).lower()
            cur_f = cur_f[:m_u.start()].strip()
        cur_f = re.sub(r'\s+Standardized$', '', cur_f, flags=re.I).strip()
        base_clean = cur_f or "Customer_Deck"
        item["base_clean"] = base_clean

    if len(labels) == 1:
        suffix = f"{labels[0]} {u_tag}"
    elif len(labels) == 2:
        suffix = f"{labels[0]} {labels[1]} {u_tag}"
    elif len(labels) > 2:
        trends = [str(c.get("trend", "")).lower() for c in (item.get("change_summary") or []) if c.get("trend")]
        if trends and all(t == "inc" for t in trends):
            suffix = f"Various inc {u_tag}"
        elif trends and all(t == "dec" for t in trends):
            suffix = f"Various dec {u_tag}"
        elif trends:
            suffix = f"Various inc dec {u_tag}"
        else:
            suffix = f"Various new {u_tag}"
    else:
        suffix = f"Standardized {u_tag}"

    suggested = re.sub(r'[/\\:*?\"<>|]', '_', f"{base_clean} {suffix}").strip()
    new_xl_fname = f"{suggested}.xlsx"
    item["suffix"] = suffix
    item["filename"] = new_xl_fname
    if not item.get("csv_filename"):
        item["csv_filename"] = core_engine.build_csv_output_filename(base_clean)
    return new_xl_fname


def _handle_add_missing_from_master(item, m_idx, m_item, source):
    """Imports a missing destination from Master CC/CLI, refreshes Excel/CSV/mismatches, and updates filename."""
    df_curr = item.get("df_clean")
    eff_d = item.get("effective_date", str(core_engine.get_ist_today()))
    existing_codes = df_curr["Dial Code"].tolist() if df_curr is not None else None
    df_new_rows, count_added = import_destination_from_master(
        m_item["destination"],
        scope=m_item.get("scope", "All"),
        new_rate_str=m_item["rate"],
        source=source,
        eff_date_str=eff_d,
        existing_dial_codes=existing_codes,
    )
    if count_added > 0 and df_curr is not None:
        df_merged = pd.concat([df_curr, df_new_rows], ignore_index=True)
        df_merged = df_merged.drop_duplicates(subset=["Dial Code"], keep="last").reset_index(drop=True)
        item["xl_bytes"] = generate_customer_excel_bytes(df_merged, sheet_name="Rate_Amendment")
        item["df_clean"] = df_merged
        item["csv_bytes"] = core_engine.generate_target_csv_bytes(df_merged)
        new_mm = _audit_mismatches_filtered(df_merged)
        item["mismatches"] = new_mm
        item["has_mismatch"] = len(new_mm) > 0
        item["missing_destinations"].pop(m_idx)
        item.setdefault("added_from_master_summary", []).append({
            "destination": m_item["destination"],
            "scope": m_item.get("scope", "All"),
            "source": f"Master {source}",
            "rows_added": count_added,
            "new_rate": m_item["rate"],
        })
        item["stats"]["clean_rows"] = len(df_merged)
        item["stats"]["total_new_rows_added"] = item["stats"].get("total_new_rows_added", 0) + count_added
        updated_fname = _rebuild_customer_deck_filenames_after_import(item, m_item["destination"])
        st.session_state["cust_fname_edit_input"] = updated_fname.replace(".xlsx", "")
        return count_added, updated_fname
    return 0, None


def _detect_customer_conflicts_and_diff(items_list, paste_key="", prefix="cust", lookup_df=None, full_df=None):
    """Detects duplicate destination/dial-code rate conflicts and computes pre-apply Old -> New (% diff) preview."""
    combined = [dict(it) for it in (items_list or []) if isinstance(it, dict) and str(it.get("dest", "")).strip()]
    raw_txt = str(st.session_state.get(paste_key, "") or "").strip() if paste_key else ""
    if raw_txt:
        combined.extend(parse_bulk_rate_text(raw_txt, f"{prefix}_dest_items") or [])

    conflicts = []
    seen_dest_scope = {}
    code_owners = {}
    diff_rows = []
    src_df = full_df if (isinstance(full_df, pd.DataFrame) and len(full_df) > 0) else lookup_df
    rate_col = None
    if isinstance(src_df, pd.DataFrame) and len(src_df) > 0:
        for cand in ("New Rate", "Inter. Rate", "Rate", "Inter Rate", "Price"):
            if cand in src_df.columns:
                rate_col = cand
                break
        if rate_col is None:
            for c in src_df.columns:
                if "rate" in str(c).lower() and "summary" not in str(c).lower():
                    rate_col = c
                    break

    for it in combined:
        d_s = str(it.get("dest") or "").strip()
        r_s = str(it.get("rate") or "").strip()
        sc_s = str(it.get("scope") or "All").strip()
        sc_norm = "fixed" if "fix" in sc_s.lower() else ("mobile" if "mob" in sc_s.lower() else "all")
        if not d_s or not r_s:
            continue
        k_ds = (d_s.lower(), sc_norm)
        prev_r = seen_dest_scope.get(k_ds)
        if prev_r is not None and prev_r != r_s:
            conflicts.append(f"Duplicate entry for **{d_s}** ({sc_s}): `{prev_r}` vs `{r_s}`")
        else:
            seen_dest_scope[k_ds] = r_s

        if isinstance(src_df, pd.DataFrame) and len(src_df) > 0 and "Summary" in src_df.columns:
            try:
                m_mask, _, _ = match_destination_rows(src_df, d_s, sc_s)
                if int(m_mask.sum()) > 0:
                    if "Dial Code" in src_df.columns:
                        for dc in src_df.loc[m_mask, "Dial Code"].dropna().astype(str).head(250):
                            dc_c = dc.strip()
                            if not dc_c:
                                continue
                            prev_owner = code_owners.get(dc_c)
                            if prev_owner and prev_owner[0].lower() != d_s.lower() and prev_owner[1] != r_s:
                                msg_c = f"Dial code `{dc_c}` matched by both **{prev_owner[0]}** (`{prev_owner[1]}`) and **{d_s}** (`{r_s}`)"
                                if msg_c not in conflicts:
                                    conflicts.append(msg_c)
                            else:
                                code_owners[dc_c] = (d_s, r_s)

                    if rate_col:
                        old_nums = pd.to_numeric(src_df.loc[m_mask, rate_col], errors="coerce")
                        old_nums = old_nums[old_nums > 0].dropna()
                        new_f = float(re.search(r"-?\d+(?:\.\d+)?", r_s.replace(",", ".")).group(0))
                        old_avg = float(old_nums.mean()) if len(old_nums) > 0 else 0.0
                        pct_txt = f"{((new_f - old_avg) / old_avg * 100.0):+.1f}%" if old_avg > 0 else "New"
                        diff_rows.append({
                            "Destination": d_s,
                            "Scope": sc_s.split(" ", 1)[-1] if " " in sc_s else sc_s,
                            "Old Rate": format_telecom_rate(old_avg) if old_avg > 0 else "-",
                            "New Rate": format_telecom_rate(new_f),
                            "Diff %": pct_txt,
                            "Codes": int(m_mask.sum()),
                        })
            except Exception:
                pass
    return conflicts[:8], diff_rows


def _save_cust_undo_snapshot():
    """Saves a lightweight restore point before mutating the active Customer Portal result."""
    cur = st.session_state.get("cust_processed_result")
    if not isinstance(cur, dict):
        return
    snap = {}
    for k, v in cur.items():
        if isinstance(v, pd.DataFrame):
            snap[k] = v.copy()
        elif isinstance(v, list):
            snap[k] = [dict(x) if isinstance(x, dict) else x for x in v]
        elif isinstance(v, dict):
            snap[k] = dict(v)
        else:
            snap[k] = v
    st.session_state["cust_prev_result"] = snap


def _render_progressive_dest_rows(items_list, lookup_df, is_new=False):
    """
    Clean single-line progressive Destination builder:
    1) Initially shows ONLY Destination input (all other cells hidden).
    2) After Destination is entered: reveals New Rate + unified compact Breakout dropdown aligned on one baseline.
    3) After Rate is entered: locks Rate (with aligned Edit button), reveals clean Billing dropdown, and unlocks Add Next.
    Returns True if every row with a destination has a rate.
    """
    prefix = "cust_new" if is_new else "cust"
    rate_placeholder = "e.g. 0.015" if is_new else "e.g. 0.045"
    dest_placeholder = "e.g. Ghana or 233 (press Enter)" if not is_new else "e.g. France or 33 (press Enter)"

    def _finish_dest_edit(item_ref, w_key):
        item_ref["dest"] = str(st.session_state.get(w_key, "") or "").strip()

    def _finish_rate_edit(item_ref, w_key):
        val = str(st.session_state.get(w_key, "") or "").strip()
        item_ref["rate"] = val
        if val:
            item_ref["rate_editing"] = False

    for idx, d_item in enumerate(items_list):
        rk = _dest_row_key(d_item, idx)
        # Sync live widget session_state FIRST so pressing Enter/blur immediately reveals next cell
        w_dest_key = f"{prefix}_dest_in_{rk}"
        if w_dest_key in st.session_state:
            d_item["dest"] = str(st.session_state[w_dest_key] or "")
        w_rate_key_pre = f"{prefix}_rate_in_{rk}"
        if w_rate_key_pre in st.session_state and d_item.get("dest", "").strip():
            d_item["rate"] = str(st.session_state[w_rate_key_pre] or "")

        dest_val = d_item.get("dest", "").strip()
        rate_val = d_item.get("rate", "").strip()

        if not dest_val:
            c_d, c_del = st.columns([11, 0.8], vertical_alignment="bottom")
            with c_d:
                d_item["dest"] = st.text_input(
                    f"Destination #{idx+1}:",
                    value=d_item.get("dest", ""),
                    placeholder=dest_placeholder,
                    key=w_dest_key,
                    on_change=_finish_dest_edit,
                    args=(d_item, w_dest_key),
                    autocomplete="off",
                )
            with c_del:
                if st.button("✖", key=f"{prefix}_del_dest_{rk}", help="Remove row", use_container_width=True):
                    items_list.pop(idx)
                    st.rerun()
            d_item["target_dial_codes"] = None
            d_item["breakout_name"] = None
            continue

        has_rate = bool(rate_val)
        if has_rate:
            c_d1, c_d2, c_d3, c_d4, c_d5 = st.columns([1.45, 1.25, 1.2, 1.3, 0.35], vertical_alignment="bottom")
        else:
            c_d1, c_d2, c_d3, c_d5 = st.columns([1.9, 1.3, 1.25, 0.35], vertical_alignment="bottom")
            c_d4 = None

        with c_d1:
            d_item["dest"] = st.text_input(
                f"Destination #{idx+1}:",
                value=d_item.get("dest", ""),
                placeholder=dest_placeholder,
                key=w_dest_key,
                on_change=_finish_dest_edit,
                args=(d_item, w_dest_key),
                autocomplete="off",
            )
            dest_val = d_item.get("dest", "").strip()
            if dest_val and len(dest_val) >= 2:
                suggs = smart_spell_check_destination(dest_val, top_n=2)
                if suggs and dest_val.lower() != suggs[0].lower():
                    c_sg1, c_sg2 = st.columns([2.8, 1.2], vertical_alignment="center")
                    with c_sg1:
                        st.markdown(f"<span style='font-size: 0.74rem; color: var(--th-primary); font-weight: 600;'>💡 Did you mean: <b>{suggs[0]}</b>?</span>", unsafe_allow_html=True)
                    with c_sg2:
                        st.button(
                            "Apply",
                            key=f"{prefix}_btn_sugg_{rk}",
                            type="secondary",
                            use_container_width=True,
                            on_click=on_apply_destination_suggestion,
                            args=(idx, suggs[0], is_new, rk),
                        )

        with c_d2:
            if dest_val and not has_rate:
                st.markdown(f"""
                <style>
                div.st-key-{prefix}_rate_in_{rk} input {{
                    border: 2px solid #F59E0B !important;
                    background-color: #FFFBEB !important;
                }}
                </style>
                """, unsafe_allow_html=True)
            rate_lbl = f"👉 New Rate #{idx+1}:" if not has_rate else f"✅ Rate #{idx+1}:"
            w_rate_key = f"{prefix}_rate_in_{rk}"
            new_r = st.text_input(
                rate_lbl,
                value=d_item.get("rate", ""),
                placeholder=rate_placeholder,
                key=w_rate_key,
                on_change=_finish_rate_edit,
                args=(d_item, w_rate_key),
                autocomplete="off",
            )
            d_item["rate"] = str(new_r or "").strip()
            d_item["rate_editing"] = False

        rate_val = d_item.get("rate", "").strip()
        has_rate = bool(rate_val)

        with c_d3:
            bo_entries = [
                ("🌐 All", "🌐 All", None, None),
                ("☎️ Fixed Only", "☎️ Fixed Only", None, None),
                ("📱 Mobile Only", "📱 Mobile Only", None, None),
            ]
            if not is_new and dest_val:
                breakouts = get_country_breakouts_from_df(lookup_df, dest_val)
                for b in breakouts.get("fixed", []):
                    if not str(b[0]).startswith("⭐"):
                        bo_entries.append((f"☎️ {b[0]} ({b[2]}r)", "☎️ Fixed Only", b[1], b[0]))
                for b in breakouts.get("mobile", []):
                    if not str(b[0]).startswith("⭐"):
                        bo_entries.append((f"📱 {b[0]} ({b[2]}r)", "📱 Mobile Only", b[1], b[0]))

            bo_labels = [e[0] for e in bo_entries]
            saved_bl = d_item.get("breakout_label")
            if saved_bl in bo_labels:
                def_bo_idx = bo_labels.index(saved_bl)
            elif "fix" in dest_val.lower():
                def_bo_idx = 1
            elif "mob" in dest_val.lower() or "cell" in dest_val.lower():
                def_bo_idx = 2
            else:
                def_bo_idx = 0

            chosen_bo = st.selectbox(
                f"Breakout #{idx+1}:",
                bo_labels,
                index=def_bo_idx,
                key=f"{prefix}_breakout_sel_{rk}",
            )
            sel_entry = bo_entries[bo_labels.index(chosen_bo)]
            d_item["breakout_label"] = sel_entry[0]
            d_item["scope"] = sel_entry[1]
            d_item["target_dial_codes"] = sel_entry[2]
            d_item["breakout_name"] = sel_entry[3]

        if c_d4 is not None and has_rate:
            with c_d4:
                cur_pulse, p_rows = lookup_destination_current_pulse(
                    lookup_df,
                    dest_val,
                    d_item.get("scope", "🌐 All"),
                    dial_codes=d_item.get("target_dial_codes"),
                )
                if cur_pulse:
                    p_keep_lbl = f"⚙️ Keep Master ({cur_pulse})" if is_new else f"⚙️ Keep Sheet ({cur_pulse})"
                    bp_lbl = f"Billing #{idx+1} ({cur_pulse}):"
                else:
                    p_keep_lbl = "⚙️ Keep Standard"
                    bp_lbl = f"Billing #{idx+1}:"

                p_opts = [p_keep_lbl, "⚡ 1/1 (Per Sec)", "⚡ 60/1 (1m/1s)", "⚡ 60/60 (Per Min)", "⚡ 30/6 (30s/6s)"]
                curr_p = d_item.get("pulse", p_keep_lbl)
                p_idx = p_opts.index(curr_p) if curr_p in p_opts else 0
                d_item["pulse"] = st.selectbox(bp_lbl, p_opts, index=p_idx, key=f"{prefix}_pulse_in_{rk}")

        with c_d5:
            if st.button("✖", key=f"{prefix}_del_dest_{rk}", help="Remove row", use_container_width=True):
                items_list.pop(idx)
                st.rerun()

    all_complete = all(bool(it.get("dest", "").strip() and it.get("rate", "").strip()) for it in items_list)
    return all_complete


def render_customer_standardizer_view():
    import datetime, time, io, base64
    import pandas as pd
    import billing_manager as bm
    import core_engine
    import streamlit.components.v1 as components

    curr_u = current_user.get("username", "kaif") if isinstance(current_user, dict) else "kaif"

    # Auto-trigger instant browser download via JS when processed!
    if st.session_state.get("cust_just_processed") and st.session_state.get("cust_processed_result"):
        st.session_state.pop("cust_just_processed", None)
        item_dl = st.session_state.cust_processed_result
        f_b = item_dl.get("xl_bytes")
        if f_b:
            try:
                b64_str = base64.b64encode(f_b).decode('utf-8')
                fname_dl = item_dl["filename"]
                fname_js = json.dumps(str(fname_dl)).replace("</", "<\\/")  # safe JS string literal
                components.html(f"""
                <script>
                    try {{
                        var a = document.createElement('a');
                        a.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64_str}';
                        a.download = {fname_js};
                        document.body.appendChild(a);
                        a.click();
                        setTimeout(function() {{ document.body.removeChild(a); }}, 1000);
                    }} catch(e) {{}}
                </script>
                """, height=0, width=0)
            except Exception:
                pass

    # 1. DISPLAY PERSISTENT RESULTS AT TOP (Identical to Vendor Portal!)
    if st.session_state.get("cust_processed_result"):
        item = st.session_state.cust_processed_result
        elapsed_sec = item.get("elapsed_time", 0.0)
        stats = item.get("stats", {})
        change_summary = item.get("change_summary", [])
        mismatches = item.get("mismatches", [])
        has_mm = len(mismatches) > 0
        
        if has_mm:
            st.markdown("""
            <style>
            div.st-key-cust_popover_mm button {
                background-color: #FFFBEB !important;
                border: 1.5px solid #FCD34D !important;
                color: #B45309 !important;
                font-weight: 700 !important;
                font-size: 0.78rem !important;
            }
            div.st-key-cust_popover_mm button:hover {
                background-color: var(--th-warning-bg) !important;
                border-color: #F59E0B !important;
                color: #78350F !important;
            }
            </style>
            """, unsafe_allow_html=True)

        # Compact 4-Pill KPI Strip
        _k_total = int(stats.get("clean_rows", 0) or 0)
        _k_upd = int(stats.get("total_rows_updated", 0) or 0) + int(stats.get("total_new_rows_added", 0) or 0)
        _k_same = max(0, _k_total - _k_upd)
        _k_mm = len(mismatches)
        st.markdown(
            f'<div class="th-kpi-strip">'
            f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">Total Clean</span><span class="th-kpi-pill-val">{_k_total:,}</span></div>'
            f'<div class="th-kpi-pill is-ok"><span class="th-kpi-pill-lbl">Updated / New</span><span class="th-kpi-pill-val">{_k_upd:,}</span></div>'
            f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">Unchanged</span><span class="th-kpi-pill-val">{_k_same:,}</span></div>'
            f'<div class="th-kpi-pill {"is-warn" if _k_mm > 0 else "is-ok"}"><span class="th-kpi-pill-lbl">Billing Mismatch</span><span class="th-kpi-pill-val">{_k_mm:,}</span></div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        # Top Action Row: Banner + 1-Click Undo + Clear / Reset
        _has_undo = isinstance(st.session_state.get("cust_prev_result"), dict)
        if _has_undo:
            col_hdr, col_undo, col_clr = st.columns([3.0, 1.0, 1.0])
        else:
            col_hdr, col_clr = st.columns([3.8, 1.2])
            col_undo = None
        with col_hdr:
            elapsed_badge = f'<span style="background: #DCFCE7; color: #166534; font-weight: 700; font-size: 0.78rem; padding: 2px 10px; border-radius: 12px; border: 1px solid #86EFAC;">⏱️ {elapsed_sec:.2f}s</span>' if elapsed_sec is not None else ""
            st.markdown(
                f'<div class="th-banner-shimmer" style="display: inline-flex; align-items: center; gap: 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 20px; padding: 4px 14px; margin: 2px 0;">'
                f'<span style="font-weight: 700; color: #166534; font-size: 0.88rem;">🎉 Customer Rate Sheet Standardized Successfully</span>'
                f'{elapsed_badge}'
                f'</div>',
                unsafe_allow_html=True
            )
        if col_undo is not None:
            with col_undo:
                if st.button("↩️ Undo Last Change", type="secondary", use_container_width=True, key="cust_undo_last_btn"):
                    prev_res = st.session_state.pop("cust_prev_result", None)
                    if isinstance(prev_res, dict):
                        st.session_state.cust_processed_result = prev_res
                        st.toast("↩️ Reverted to previous rate deck state.")
                        st.rerun()
        with col_clr:
            if st.button("🗑️ Clear / Reset", type="secondary", use_container_width=True, key="cust_clear_results_btn"):
                st.session_state.cust_uploader_key = st.session_state.get("cust_uploader_key", 0) + 1
                st.session_state.pop("cust_prev_result", None)
                _reset_customer_dest_state("cust", clear_result=True)
                _reset_customer_dest_state("cust_new", clear_result=True)
                st.rerun()

        _blank_rates = int(stats.get("blank_rate_rows", 0) or 0)
        if _blank_rates:
            st.warning(f"⚠️ {_blank_rates:,} rows had no rate (blank or not a number). They are left blank in the Excel and CSV files; please check them before sending.")

        # Executive Card Container (fragment-isolated for zero full-page flicker on Fix/Rename/Download)
        _st_card_frag = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None) or (lambda fn: fn)

        @_st_card_frag
        def _render_customer_card_body(item):
            with st.container(border=True):
                mismatches_cur = item.get("mismatches", [])
                has_mm_cur = len(mismatches_cur) > 0
                if has_mm_cur:
                    c_name, c_mm, c_fix, c_stats, c_date = st.columns([2.3, 1.2, 1.2, 0.8, 1.1])
                    with c_name:
                        st.markdown(
                            f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                            f'📁 {_html.escape(str(item["filename"]))}'
                            f'</div>',
                            unsafe_allow_html=True
                        )
                    _render_mismatch_popover_and_fix_all(
                        item,
                        mismatches_cur,
                        c_mm,
                        c_fix,
                        key_prefix="cust",
                        is_customer=True,
                        pop_key="cust_popover_mm",
                        fix_key="cust_btn_fix_std"
                    )
                    with c_stats:
                        with st.popover("📊 Stats ▾", use_container_width=True, key="cust_popover_stats"):
                            st.markdown(
                                f'<div style="min-width: 250px; font-family: -apple-system, BlinkMacSystemFont, sans-serif;">'
                                f'<div style="font-weight: 700; color: #0C4A6E; font-size: 0.88rem; margin-bottom: 8px; border-bottom: 1.5px solid #E2E8F0; padding-bottom: 6px;">'
                                f'📊 Row Breakdown & Stats'
                                f'</div>'
                                f'<div style="display: flex; flex-direction: column; gap: 6px; font-size: 0.82rem;">'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: var(--th-bg); border: 1px solid var(--th-border); border-radius: 6px;">'
                                f'<span style="color: #0369A1; font-weight: 700;">📥 INPUT ROWS</span>'
                                f'<span style="color: #0C4A6E; font-weight: 800; font-size: 0.95rem;">{stats.get("initial_rows", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px;">'
                                f'<span style="color: #15803D; font-weight: 700;">✅ CLEAN OUTPUT</span>'
                                f'<span style="color: #166534; font-weight: 800; font-size: 0.95rem;">{stats.get("clean_rows", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #FFFBEB; border: 1px solid #FDE68A; border-radius: 6px;">'
                                f'<span style="color: #92400E; font-weight: 700;">🚫 DELETED COMMENTS</span>'
                                f'<span style="color: #B45309; font-weight: 800; font-size: 0.95rem;">{stats.get("deleted_comments_count", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px;">'
                                f'<span style="color: var(--th-text-muted); font-weight: 700;">🚫 USA/CANADA/PR</span>'
                                f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{stats.get("nanp_excluded_count", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px;">'
                                f'<span style="color: #15803D; font-weight: 700;">⚡ ROWS UPDATED</span>'
                                f'<span style="color: #166534; font-weight: 800; font-size: 0.95rem;">{stats.get("total_rows_updated", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #FAF5FF; border: 1px solid #E9D5FF; border-radius: 6px;">'
                                f'<span style="color: #7E22CE; font-weight: 700;">➕ NEW FROM MASTER</span>'
                                f'<span style="color: #6B21A8; font-weight: 800; font-size: 0.95rem;">{stats.get("total_new_rows_added", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px;">'
                                f'<span style="color: #15803D; font-weight: 700;">🛡️ ZERO DUPLICATES</span>'
                                f'<span style="color: #166534; font-weight: 800; font-size: 0.95rem;">100% Unique</span>'
                                f'</div>'
                                f'</div>'
                                f'</div>',
                                unsafe_allow_html=True
                            )
                    with c_date:
                        _eff_str = str(item.get("effective_date") or "").strip()
                        _ist_now_d = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
                        _is_fut_eff = False
                        try:
                            if _eff_str and datetime.date.fromisoformat(_eff_str[:10]) > _ist_now_d:
                                _is_fut_eff = True
                        except Exception:
                            pass
                        _pill_bg = "#FFFBEB" if _is_fut_eff else "#F0FDF4"
                        _pill_fg = "#B45309" if _is_fut_eff else "#16A34A"
                        _pill_bd = "#F59E0B" if _is_fut_eff else "#4ADE80"
                        _pill_ico = "🗓️ Future:" if _is_fut_eff else "🟢"
                        st.markdown(
                            f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                            f'<span style="background: {_pill_bg}; color: {_pill_fg}; border: 1.5px solid {_pill_bd}; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap;">{_pill_ico} {_eff_str}</span>'
                            f'</div>',
                            unsafe_allow_html=True
                        )
                else:
                    c_name, c_stats, c_date = st.columns([3.5, 0.9, 1.2])
                    with c_name:
                        st.markdown(
                            f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                            f'📁 {_html.escape(str(item["filename"]))}'
                            f'</div>',
                            unsafe_allow_html=True
                        )
                    with c_stats:
                        with st.popover("📊 Stats ▾", use_container_width=True, key="cust_popover_stats_clean"):
                            st.markdown(
                                f'<div style="min-width: 250px; font-family: -apple-system, BlinkMacSystemFont, sans-serif;">'
                                f'<div style="font-weight: 700; color: #0C4A6E; font-size: 0.88rem; margin-bottom: 8px; border-bottom: 1.5px solid #E2E8F0; padding-bottom: 6px;">'
                                f'📊 Row Breakdown & Stats'
                                f'</div>'
                                f'<div style="display: flex; flex-direction: column; gap: 6px; font-size: 0.82rem;">'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px;">'
                                f'<span style="color: #15803D; font-weight: 700;">✅ CLEAN OUTPUT</span>'
                                f'<span style="color: #166534; font-weight: 800; font-size: 0.95rem;">{stats.get("clean_rows", 0):,}</span>'
                                f'</div>'
                                f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px;">'
                                f'<span style="color: #15803D; font-weight: 700;">⚡ ROWS UPDATED</span>'
                                f'<span style="color: #166534; font-weight: 800; font-size: 0.95rem;">{stats.get("total_rows_updated", 0):,}</span>'
                                f'</div>'
                                f'</div>'
                                f'</div>',
                                unsafe_allow_html=True
                            )
                    with c_date:
                        _eff_str2 = str(item.get("effective_date") or "").strip()
                        _ist_now_d2 = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
                        _is_fut_eff2 = False
                        try:
                            if _eff_str2 and datetime.date.fromisoformat(_eff_str2[:10]) > _ist_now_d2:
                                _is_fut_eff2 = True
                        except Exception:
                            pass
                        _pill_bg2 = "#FFFBEB" if _is_fut_eff2 else "#F0FDF4"
                        _pill_fg2 = "#B45309" if _is_fut_eff2 else "#16A34A"
                        _pill_bd2 = "#F59E0B" if _is_fut_eff2 else "#4ADE80"
                        _pill_ico2 = "🗓️ Future:" if _is_fut_eff2 else "🟢"
                        st.markdown(
                            f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                            f'<span style="background: {_pill_bg2}; color: {_pill_fg2}; border: 1.5px solid {_pill_bd2}; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap;">{_pill_ico2} {_eff_str2}</span>'
                            f'</div>',
                            unsafe_allow_html=True
                        )

                # Executive Summary of Rate Changes Table (with % Diff)
                if change_summary:
                    st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)
                    is_any_new = any(cs.get("is_new_deck") for cs in change_summary)
                    if is_any_new:
                        st.markdown("**🎯 Configured Target Rates & Billing Pulses:**")
                        c_rows_display = []
                        for cs in change_summary:
                            sc_lbl = f" ({cs.get('scope')})" if cs.get('scope') and cs.get('scope') != 'All' else ""
                            c_rows_display.append({
                                "Destination": f"{cs['destination']}{sc_lbl}",
                                "Target Rate": cs["new_rate"],
                                "Billing Pulse": cs.get("pulse", "Standard"),
                                "Codes Impacted": cs["rows_updated"],
                                "Status": "✅ Configured"
                            })
                    else:
                        st.markdown("**📋 Rate Updates & Billing Pulse Breakdown:**")
                        c_rows_display = []
                        for cs in change_summary:
                            sc_lbl = f" ({cs.get('scope')})" if cs.get('scope') and cs.get('scope') != 'All' else ""
                            try:
                                _old_f = float(str(cs.get("old_rate") or 0).strip())
                                _diff_f = float(cs.get("diff", 0) or 0)
                                _pct_s = f" ({(_diff_f / _old_f * 100.0):+.1f}%)" if _old_f > 0 else ""
                            except Exception:
                                _pct_s = ""
                            c_rows_display.append({
                                "Destination": f"{cs['destination']}{sc_lbl}",
                                "Old Rate": cs.get("old_rate", "-"),
                                "New Rate": cs["new_rate"],
                                "Billing Pulse": cs.get("pulse", "Standard"),
                                "Action / Trend": (
                                    f"📈 +{cs.get('diff', 0):.4f}{_pct_s} (INC)"
                                    if cs.get("trend") == "INC"
                                    else f"📉 {cs.get('diff', 0):.4f}{_pct_s} (DEC)"
                                ),
                                "Rows Impacted": cs["rows_updated"]
                            })
                    st.dataframe(pd.DataFrame(c_rows_display), use_container_width=True, hide_index=True)

                # Added from Master Summary Table
                if item.get("added_from_master_summary"):
                    st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)
                    st.markdown("**➕ Fresh Destinations Imported from Master Reference (Zero Duplicates):**")
                    m_rows_disp = []
                    for ms in item["added_from_master_summary"]:
                        m_rows_disp.append({
                            "Destination": ms["destination"],
                            "Scope": ms.get("scope", "All"),
                            "Source Master": ms.get("source", "Master"),
                            "New Rate": ms["new_rate"],
                            "Rows Added": ms["rows_added"],
                            "Status": "✅ Added (Unique)"
                        })
                    st.dataframe(pd.DataFrame(m_rows_disp), use_container_width=True, hide_index=True)

                # Interactive Missing Destinations Action Box
                if item.get("missing_destinations"):
                    st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
                    st.markdown(
                        f'<div style="background: #FFFBEB; border: 1.5px solid #F59E0B; border-radius: 8px; padding: 12px 14px; margin-bottom: 8px;">'
                        f'<div style="font-weight: 700; color: #B45309; font-size: 0.95rem; margin-bottom: 4px;">'
                        f'⚠️ {len(item["missing_destinations"])} Destination(s) Not Found in Customer Deck'
                        f'</div>'
                        f'<div style="color: #92400E; font-size: 0.84rem; margin-bottom: 10px;">'
                        f'You can import these missing destinations directly from Master CC or Master CLI with 1 click (Zero-Duplicate Verified):'
                        f'</div>'
                        f'</div>',
                        unsafe_allow_html=True
                    )
                    for m_idx, m_item in enumerate(list(item["missing_destinations"])):
                        c_m_info, c_m_cc, c_m_cli = st.columns([2.2, 1.2, 1.2])
                        with c_m_info:
                            sc_txt = f"[{m_item.get('scope', 'All')}]"
                            st.markdown(f"📍 **{m_item['destination']}** {sc_txt} &rarr; Target Rate: `{m_item['rate']}`")
                        for src_key, btn_col, btn_prefix in [
                            ("CC", c_m_cc, "btn_add_missing_cc_"),
                            ("CLI", c_m_cli, "btn_add_missing_cli_"),
                        ]:
                            with btn_col:
                                if st.button(f"➕ Add from Master {src_key}", key=f"{btn_prefix}{m_idx}", type="secondary", use_container_width=True):
                                    _save_cust_undo_snapshot()
                                    added_cnt, new_fname = _handle_add_missing_from_master(item, m_idx, m_item, src_key)
                                    if added_cnt > 0:
                                        st.toast(f"✅ {added_cnt} rows added for {m_item['destination']} from Master {src_key} → {new_fname}")
                                        st.rerun()
                                    else:
                                        st.error(f"'{m_item['destination']}' was not found in Master {src_key} either.")

                # Editable Filename text box
                st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
                ed_fname_col, ed_btn_col = st.columns([3.6, 1.2])
                with ed_fname_col:
                    new_name_input = st.text_input("Review / Edit Output Filename:", value=item["filename"].replace(".xlsx", ""), key="cust_fname_edit_input")
                with ed_btn_col:
                    st.write("")
                    st.write("")
                    if st.button("✏️ Rename Deck", type="secondary", use_container_width=True, key="cust_btn_apply_rename"):
                        clean_nn = new_name_input.strip()
                        if clean_nn:
                            _save_cust_undo_snapshot()
                            item["filename"] = f"{clean_nn}.xlsx"
                            csv_base = re.sub(r'\s+(?:various\s+(?:inc|dec|inc\s+dec|same)|standardized|a\s+to\s+z\s+new|new\s+with\s+a-z|a\s+to\s+z(?:\s+updated)?)\b.*$', '', clean_nn, flags=re.I).strip() or clean_nn
                            item["csv_filename"] = core_engine.build_csv_output_filename(csv_base)
                            st.toast("✅ Filename updated!")
                            st.rerun()

                # Download Buttons Row (Excel + CSV)
                _is_deck_email_locked("customer", item)
                c_dl1, c_dl2 = st.columns([3.2, 1.8])
                with c_dl1:
                    st.download_button(
                        label=f"📊 Download: {item['filename']}",
                        data=item["xl_bytes"],
                        file_name=item["filename"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="cust_exec_dl_excel",
                        type="primary",
                        use_container_width=True,
                        on_click=_on_portal_download_click,
                        args=("customer", item),
                    )
                with c_dl2:
                    st.download_button(
                        label="📄 Download CSV",
                        data=item["csv_bytes"],
                        file_name=item["csv_filename"],
                        mime="text/csv",
                        key="cust_exec_dl_csv",
                        type="secondary",
                        use_container_width=True,
                        on_click=_on_portal_download_click,
                        args=("customer", item),
                    )

        _render_customer_card_body(item)
        return

    # 2. TWO-TAB WORKFLOW CONTAINER
    cust_tab1, cust_tab2 = st.tabs([
        "📂 Existing Customer Deck",
        "➕ New Customer Deck"
    ])

    with cust_tab1:
        with st.container(border=True):
            col_t1_h, col_t1_rst = st.columns([3.5, 1.2])
            with col_t1_h:
                st.markdown("""
                <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 8px;">
                    <span style="font-size: 1.05rem; font-weight: 700; color: #0F172A;">📁 Upload Customer Rate Sheet</span>
                </div>
                """, unsafe_allow_html=True)
            with col_t1_rst:
                if st.button("🗑️ Clear / Reset Sheet", key="cust_tab1_reset_btn", type="secondary", use_container_width=True):
                    st.session_state.cust_uploader_key = st.session_state.get("cust_uploader_key", 0) + 1
                    _reset_customer_dest_state("cust", clear_result=True)
                    st.rerun()

            cust_up_key = f"cust_main_uploader_{st.session_state.get('cust_uploader_key', 0)}"
            uploaded_cust_file = st.file_uploader(
                "Upload Customer Rate Deck",
                type=["xlsx", "xls", "csv"],
                key=cust_up_key,
                label_visibility="collapsed"
            )
            
            if not uploaded_cust_file:
                if st.session_state.get("cust_raw_file_name") or st.session_state.get("cust_dest_items"):
                    _reset_customer_dest_state("cust", clear_result=False)
            if uploaded_cust_file:
                f_size = int(getattr(uploaded_cust_file, "size", 0) or 0)
                cur_file_sig = f"{uploaded_cust_file.name}:{f_size}"

                # Cache parsed customer raw dataframe (ONLY read bytes when file actually changes!)
                if ("cust_raw_df" not in st.session_state or
                    st.session_state.get("cust_raw_file_sig") != cur_file_sig):
                    _reset_customer_dest_state("cust", clear_result=False)
                    st.session_state["cust_raw_file_sig"] = cur_file_sig
                    try:
                        raw_bytes = uploaded_cust_file.getvalue()
                        if uploaded_cust_file.name.lower().endswith(".csv"):
                            parsed_df = load_csv_safely(io.BytesIO(raw_bytes))
                        else:
                            parsed_df = _read_excel_fast(io.BytesIO(raw_bytes), dtype=str)
                        if all(isinstance(c, int) for c in parsed_df.columns) or any(str(c).isdigit() for c in parsed_df.columns):
                            try:
                                h_row, h_map = core_engine.detect_header_row_and_columns(parsed_df)
                                if h_row is not None and h_row >= 0 and ('dial_code' in h_map or 'destination' in h_map or 'rate' in h_map):
                                    parsed_df.columns = [str(c).strip() for c in parsed_df.iloc[h_row].values]
                                    parsed_df = parsed_df.iloc[h_row + 1:].copy().reset_index(drop=True)
                            except Exception:
                                pass
                        if all(isinstance(c, int) for c in parsed_df.columns) or any(str(c).isdigit() for c in parsed_df.columns):
                            for r_idx in range(min(15, len(parsed_df))):
                                row_vals = [str(v).strip().lower() for v in parsed_df.iloc[r_idx].values]
                                has_code = any(any(k in v for k in ['dial code', 'dialcode', 'code', 'prefix', 'key']) for v in row_vals)
                                has_dest = any(any(k in v for k in ['summary', 'dest', 'country', 'description']) for v in row_vals)
                                has_rate = any(any(k in v for k in ['rate', 'price', 'tariff', 'cost']) for v in row_vals)
                                if (has_code and has_dest) or (has_code and has_rate) or (has_dest and has_rate):
                                    parsed_df.columns = [str(c).strip() for c in parsed_df.iloc[r_idx].values]
                                    parsed_df = parsed_df.iloc[r_idx + 1:].copy().reset_index(drop=True)
                                    break
                        # Keep full parsed DataFrame in session cache so clicking Standardize avoids re-reading Excel (~20s saved)
                        st.session_state["cust_full_parsed_df"] = parsed_df
                        cols_lower = {str(c).lower().strip(): c for c in parsed_df.columns}
                        sum_col = next((cols_lower[k] for k in ['rate summary', 'summary', 'destination', 'rate sumr', 'country', 'description', 'dest'] if k in cols_lower), None)
                        if not sum_col:
                            sum_col = next((cols_lower[k] for k in cols_lower if any(x in k for x in ['summary', 'dest', 'country', 'desc'])), None)
                        if sum_col and 'Summary' not in parsed_df.columns:
                            parsed_df['Summary'] = parsed_df[sum_col]
                        code_col = next((cols_lower[k] for k in ['rate key', 'dial code', 'dialcode', 'code', 'prefix', 'key'] if k in cols_lower), None)
                        if not code_col:
                            code_col = next((cols_lower[k] for k in cols_lower if any(x in k for x in ['dial', 'code', 'prefix', 'key'])), None)
                        if code_col and 'Dial Code' not in parsed_df.columns:
                            parsed_df['Dial Code'] = parsed_df[code_col]
                        keep_cols = [c for c in ['Summary', 'Dial Code'] if c in parsed_df.columns]
                        for c in parsed_df.columns:
                            cl = str(c).strip().lower()
                            if c not in keep_cols and (cl in ['minimum', 'min', 'dur min', 'initial_increment', 'increment', 'inc', 'dur inc', 'subsequent_increment'] or 'min/inc' in cl or 'dur' in cl):
                                keep_cols.append(c)
                        slim_df = parsed_df[keep_cols].copy() if keep_cols else parsed_df
                        _get_df_lookup_index(slim_df)
                        st.session_state.cust_raw_df = slim_df
                        st.session_state.cust_raw_file_name = uploaded_cust_file.name
                        _ist_now_up = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
                        st.session_state["cust_sheet_future_info"] = _detect_sheet_future_dates(parsed_df, _ist_now_up)
                    except Exception:
                        st.session_state.cust_raw_df = None
                        st.session_state["cust_full_parsed_df"] = None
                        st.session_state["cust_sheet_future_info"] = None

                # 1. Clean Deck / Customer Name + Compact Single-Line Future Date Pill
                default_deck_name = os.path.splitext(uploaded_cust_file.name)[0].strip()
                ist_today_cust = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
                st.markdown("<div style='font-size: 1.05rem; font-weight: 700; color: #0F172A; margin: 4px 0 6px 0;'>📝 Customer / Trunk Deck Name</div>", unsafe_allow_html=True)

                _fut_info = st.session_state.get("cust_sheet_future_info") or {}
                c_fn1, c_fn2 = st.columns([2.6, 1.4], vertical_alignment="bottom")
                deck_name_widget_key = f"cust_deck_name_in_{st.session_state.get('cust_uploader_key', 0)}_{cur_file_sig}"
                with c_fn1:
                    cust_deck_name_in = st.text_input(
                        "Customer / Deck Name:",
                        value=default_deck_name,
                        key=deck_name_widget_key,
                        help=f"Original File: {uploaded_cust_file.name}",
                        autocomplete="off",
                    )
                with c_fn2:
                    _sheet_fut_max = str(_fut_info.get("max_date") or "").strip() if int(_fut_info.get("count", 0) or 0) > 0 else ""
                    _date_lbl = f"📅 Effective Date (Sheet Future: {_sheet_fut_max}):" if _sheet_fut_max else "📅 Effective Date:"
                    sel_eff_date = st.date_input(_date_lbl, value=ist_today_cust, format="MM/DD/YYYY", key="cust_date_selector")
                if sel_eff_date > ist_today_cust or _sheet_fut_max:
                    st.markdown("""
                    <style>
                    [class*="st-key-cust_date_selector"] div[data-baseweb="input"],
                    [class*="st-key-cust_date_selector"] div[data-baseweb="base-input"] {
                        background: #FFFBEB !important;
                        border: 1.5px solid #F59E0B !important;
                        border-radius: 8px !important;
                    }
                    [class*="st-key-cust_date_selector"] > label {
                        color: #B45309 !important;
                        font-weight: 700 !important;
                    }
                    </style>
                    """, unsafe_allow_html=True)

                _cust_paste_key = _render_bulk_rate_paste_box(
                    "cust_dest_items",
                    "cust",
                    f"{st.session_state.get('cust_uploader_key', 0)}_{cur_file_sig}",
                    heading_title="🎯 Destinations & Rates (Optional)",
                )

                if "cust_dest_items" not in st.session_state:
                    st.session_state.cust_dest_items = []

                all_dest_ready = _render_progressive_dest_rows(
                    st.session_state.cust_dest_items,
                    st.session_state.get("cust_raw_df"),
                    is_new=False
                )

                show_missing_fb = _any_customer_dest_missing(
                    st.session_state.get("cust_raw_df"),
                    st.session_state.cust_dest_items,
                )
                if show_missing_fb:
                    col_add_dest, col_fb = st.columns([1.2, 1.8], vertical_alignment="bottom")
                else:
                    col_add_dest, _col_spacer = st.columns([1.2, 1.8], vertical_alignment="bottom")
                    col_fb = None

                with col_add_dest:
                    if st.button(
                        "➕ Add Manual Row",
                        type="secondary",
                        key="cust_btn_add_dest_row",
                        disabled=not all_dest_ready,
                        use_container_width=True,
                    ):
                        st.session_state.cust_dest_items.append({"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"})
                        st.rerun()

                if col_fb is not None:
                    with col_fb:
                        sel_missing_fallback = st.selectbox(
                            "If missing in sheet:",
                            ["❓ Ask me (Show Options)", "📊 Auto-Import from Master CC", "📊 Auto-Import from Master CLI"],
                            index=0,
                            key="cust_missing_fb_sel"
                        )
                else:
                    sel_missing_fallback = "❓ Ask me (Show Options)"

                _c_conflicts, _c_diffs = _detect_customer_conflicts_and_diff(
                    st.session_state.cust_dest_items,
                    paste_key=_cust_paste_key,
                    prefix="cust",
                    lookup_df=st.session_state.get("cust_raw_df"),
                    full_df=st.session_state.get("cust_full_parsed_df"),
                )
                if _c_conflicts:
                    st.warning("⚠️ Duplicate / Overlapping Dial Code Conflict:\n- " + "\n- ".join(_c_conflicts))
                if _c_diffs:
                    with st.expander(f"📊 Rate Diff Preview ({len(_c_diffs)} destination match)", expanded=False):
                        st.dataframe(pd.DataFrame(_c_diffs), use_container_width=True, hide_index=True)

                st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
                if st.button("⚡ Standardize & Update Customer Rate Deck", type="primary", use_container_width=True, key="cust_btn_process"):
                    _merge_pasted_into_customer_items("cust_dest_items", "cust", _cust_paste_key, clear_widget=True)
                    missing_rates = []
                    for c_idx, di in enumerate(st.session_state.cust_dest_items):
                        c_rk = _dest_row_key(di, c_idx)
                        if f"cust_dest_in_{c_rk}" in st.session_state:
                            di["dest"] = str(st.session_state.get(f"cust_dest_in_{c_rk}") or "").strip()
                        if f"cust_rate_in_{c_rk}" in st.session_state and di.get("dest", "").strip():
                            di["rate"] = str(st.session_state.get(f"cust_rate_in_{c_rk}") or "").strip()
                        d_val = di.get("dest", "").strip()
                        r_val = di.get("rate", "").strip()
                        if d_val and not r_val:
                            missing_rates.append(f"Destination #{c_idx+1} ('{d_val}')")
                    if missing_rates:
                        st.error(f"⚠️ Rate is required for: {', '.join(missing_rates)}. Please enter a rate or clear the destination.")
                        st.stop()

                    fb_mode = None
                    if "Master CC" in sel_missing_fallback:
                        fb_mode = "CC"
                    elif "Master CLI" in sel_missing_fallback:
                        fb_mode = "CLI"

                    valid_updates = []
                    for di in st.session_state.cust_dest_items:
                        d_val = di.get("dest", "").strip()
                        r_val = di.get("rate", "").strip()
                        s_val = di.get("scope", "🌐 All")
                        p_val = di.get("pulse", "Keep")
                        t_codes = di.get("target_dial_codes")
                        b_name = di.get("breakout_name")
                        if d_val and r_val:
                            valid_updates.append({
                                "destination": d_val,
                                "scope": s_val,
                                "rate": r_val,
                                "pulse": p_val,
                                "dial_codes": t_codes,
                                "breakout_name": b_name,
                                "source": fb_mode
                            })
                            
                    pipeline_placeholder = st.empty()
                    t_start = time.time()
                    _render_pipeline_progress(pipeline_placeholder, 1, 0.0)

                    try:
                        _cached_cust_df = st.session_state.get("cust_full_parsed_df") if st.session_state.get("cust_raw_file_sig") == cur_file_sig else None
                        _render_pipeline_progress(pipeline_placeholder, 2, round(time.time() - t_start, 1))
                        ok, msg, res = process_customer_rate_deck(
                            uploaded_cust_file.getvalue() if _cached_cust_df is None else b"",
                            uploaded_cust_file.name,
                            valid_updates,
                            sel_eff_date,
                            curr_u,
                            custom_deck_name=cust_deck_name_in,
                            cached_df=_cached_cust_df,
                        )
                    except Exception as _cust_err:
                        logging.getLogger("telecom_portal").exception("Customer deck processing failed")
                        ok, msg, res = False, f"Could not process this customer sheet: {_cust_err}", None

                    if ok:
                        _save_cust_undo_snapshot()
                        _render_pipeline_progress(pipeline_placeholder, 5, round(time.time() - t_start, 1))
                        st.session_state.cust_processed_result = res
                        st.session_state.cust_just_processed = True
                        st.toast("✅ Customer rate deck standardized successfully!")
                        st.rerun()
                    else:
                        pipeline_placeholder.empty()
                        st.error(msg)

    with cust_tab2:
        with st.container(border=True):
            col_t2_h, col_t2_rst = st.columns([3.5, 1.2])
            with col_t2_h:
                st.markdown("""
                <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 4px;">
                    <span style="font-size: 1.05rem; font-weight: 700; color: #0F172A;">➕ New Customer Deck</span>
                </div>
                """, unsafe_allow_html=True)
            with col_t2_rst:
                if st.button("🗑️ Clear / Reset Form", key="btn_reset_new_cust_deck", type="secondary", use_container_width=True):
                    _reset_customer_dest_state("cust_new", clear_result=True)
                    st.session_state.cust_new_dest_items = []
                    st.rerun()

            c_n1, c_n2 = st.columns([1.5, 2.5])
            with c_n1:
                sel_service = st.selectbox(
                    "Service Type:",
                    ["CC", "CLI"],
                    format_func=lambda x: "CC Master" if x == "CC" else "CLI Master",
                    key="new_cust_service_sel"
                )
            master_ref_df = get_master_reference_df(sel_service)
            trunk_options = _get_master_trunk_entities(master_ref_df)
            trunk_name_map = {t["code"]: t["name"] for t in trunk_options}
            trunk_codes = [t["code"] for t in trunk_options]
            if st.session_state.get("new_cust_trunk_sel") not in trunk_codes and trunk_codes:
                # Reset only if current key holds an invalid value (migrating cleanly from dict to str)
                cur_t = st.session_state.get("new_cust_trunk_sel")
                if isinstance(cur_t, dict) and cur_t.get("code") in trunk_codes:
                    st.session_state["new_cust_trunk_sel"] = cur_t["code"]
            with c_n2:
                sel_trunk_code = st.selectbox(
                    "🎯 Trunk Reference Profile:",
                    trunk_codes,
                    format_func=lambda c: trunk_name_map.get(c, c),
                    key="new_cust_trunk_sel"
                )

            ist_today_new = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
            c_nc1, c_nc2 = st.columns([2.6, 1.4], vertical_alignment="bottom")
            with c_nc1:
                new_c_name = st.text_input("New Customer Name:", placeholder="e.g. Dexatel VoIP or Zadarma", key="new_cust_name_in", autocomplete="off")
            with c_nc2:
                sel_n_eff_date = st.date_input("📅 Effective Date:", value=ist_today_new, format="MM/DD/YYYY", key="cust_new_date_selector")
            if sel_n_eff_date > ist_today_new:
                st.markdown("""
                <style>
                [class*="st-key-cust_new_date_selector"] div[data-baseweb="input"],
                [class*="st-key-cust_new_date_selector"] div[data-baseweb="base-input"] {
                    background: #FFFBEB !important;
                    border: 1.5px solid #F59E0B !important;
                    border-radius: 8px !important;
                }
                [class*="st-key-cust_new_date_selector"] > label {
                    color: #B45309 !important;
                    font-weight: 700 !important;
                }
                </style>
                """, unsafe_allow_html=True)

            _new_cust_paste_key = _render_bulk_rate_paste_box(
                "cust_new_dest_items",
                "cust_new",
                "new",
                heading_title="🎯 Destinations & Rates (Optional)",
            )

            if "cust_new_dest_items" not in st.session_state:
                st.session_state.cust_new_dest_items = []

            all_new_ready = _render_progressive_dest_rows(
                st.session_state.cust_new_dest_items,
                master_ref_df,
                is_new=True
            )

            if st.button(
                "➕ Add Manual Row",
                type="secondary",
                key="cust_new_btn_add_dest_row",
                disabled=not all_new_ready,
                use_container_width=True,
            ):
                st.session_state.cust_new_dest_items.append({"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"})
                st.rerun()

            _nc_conflicts, _ = _detect_customer_conflicts_and_diff(
                st.session_state.cust_new_dest_items,
                paste_key=_new_cust_paste_key,
                prefix="cust_new",
                lookup_df=master_ref_df,
            )
            if _nc_conflicts:
                st.warning("⚠️ Duplicate Destination Conflict:\n- " + "\n- ".join(_nc_conflicts))

            st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
            if st.button("⚡ Generate Customer Rate Deck", type="primary", use_container_width=True, key="cust_btn_generate_new"):
                _merge_pasted_into_customer_items("cust_new_dest_items", "cust_new", _new_cust_paste_key, clear_widget=True)
                clean_cname = new_c_name.strip()
                if not clean_cname:
                    st.warning("⚠️ Please enter a Customer Name before generating.")
                else:
                    missing_n_rates = []
                    for c_i, di in enumerate(st.session_state.cust_new_dest_items):
                        c_rk = _dest_row_key(di, c_i)
                        if f"cust_new_dest_in_{c_rk}" in st.session_state:
                            di["dest"] = str(st.session_state.get(f"cust_new_dest_in_{c_rk}") or "").strip()
                        if f"cust_new_rate_in_{c_rk}" in st.session_state and di.get("dest", "").strip():
                            di["rate"] = str(st.session_state.get(f"cust_new_rate_in_{c_rk}") or "").strip()
                        d_val = di.get("dest", "").strip()
                        r_val = di.get("rate", "").strip()
                        if d_val and not r_val:
                            missing_n_rates.append(f"Override #{c_i+1} ('{d_val}')")
                    if missing_n_rates:
                        st.error(f"⚠️ Rate is required for: {', '.join(missing_n_rates)}. Please enter a rate or clear the destination.")
                        st.stop()

                    valid_n_updates = []
                    for di in st.session_state.cust_new_dest_items:
                        d_val = di.get("dest", "").strip()
                        r_val = di.get("rate", "").strip()
                        s_val = di.get("scope", "🌐 All")
                        p_val = di.get("pulse", "Keep")
                        if d_val and r_val:
                            valid_n_updates.append({"destination": d_val, "scope": s_val, "rate": r_val, "pulse": p_val})

                    pipeline_new_ph = st.empty()
                    t_new_0 = time.time()
                    _render_pipeline_progress(pipeline_new_ph, 2, 0.0)
                    try:
                        ok, msg, res = generate_new_customer_deck_from_master(
                            sel_service,
                            sel_trunk_code,
                            clean_cname,
                            valid_n_updates,
                            sel_n_eff_date,
                            curr_u
                        )
                    except Exception as _new_err:
                        logging.getLogger("telecom_portal").exception("New customer deck generation failed")
                        ok, msg, res = False, f"Could not generate the rate deck: {_new_err}", None
                    if ok:
                        _save_cust_undo_snapshot()
                        _render_pipeline_progress(pipeline_new_ph, 5, round(time.time() - t_new_0, 1))
                        st.session_state.cust_processed_result = res
                        st.session_state.cust_just_processed = True
                        st.toast(f"✅ Rate deck for '{clean_cname}' generated successfully!")
                        st.rerun()
                    else:
                        pipeline_new_ph.empty()
                        st.error(msg)


def render_billing_portal_view():
    """
    Lightweight, compact Billing Portal built for single or bulk multi-sheet processing:
    1) Upload multiple rate sheets (.xlsx, .xls, .csv)
    2) Compact 2-column name editor + single Effective Date control for changed billings
    3) Disk-backed Excel/CSV caching (low RAM) + compact result cards showing summary & dates
    """
    if "billing_portal_results" not in st.session_state:
        st.session_state["billing_portal_results"] = []
    if "bp_uploader_key" not in st.session_state:
        st.session_state["bp_uploader_key"] = 0

    ist_today = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()

    # Compact Date + Upload bar side by side cleanly on exact horizontal baseline
    c_u1, c_u2 = st.columns([2.15, 1.35], vertical_alignment="top")
    with c_u1:
        uploaded_bp_files = st.file_uploader(
            "Upload Rate Sheet(s)",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key=f"bp_file_uploader_{st.session_state['bp_uploader_key']}"
        )
    with c_u2:
        st.markdown(
            "<div style='font-size: 0.875rem; font-weight: 500; color: #0F172A; margin-bottom: 6px; line-height: 1.4;'>Effective Date</div>",
            unsafe_allow_html=True
        )
        c_d1, c_d2 = st.columns([1.05, 1.15], vertical_alignment="center")
        with c_d1:
            update_date_flag = st.checkbox(
                "Update Date",
                value=True,
                key="bp_update_date_flag"
            )
        with c_d2:
            chosen_date_val = st.date_input(
                "New Eff. Date",
                value=ist_today,
                disabled=not update_date_flag,
                key="bp_new_eff_date",
                label_visibility="collapsed"
            )

    # Compact 2-column Name Editor only when files are uploaded
    bp_file_names = {}
    if uploaded_bp_files:
        n_up = len(uploaded_bp_files)
        with st.expander(f"✏️ Output File Names ({n_up} file{'s' if n_up > 1 else ''})", expanded=(n_up <= 4)):
            for i in range(0, n_up, 2):
                cols_n = st.columns(2)
                for j in range(2):
                    idx_f = i + j
                    if idx_f >= n_up:
                        break
                    uf = uploaded_bp_files[idx_f]
                    default_stem = re.sub(r'^(?:name\s*[-:]?\s*)', '', uf.name.rsplit('.', 1)[0], flags=re.I).strip()
                    default_out = f"{default_stem} Billing change {active_member}"
                    with cols_n[j]:
                        bp_file_names[idx_f] = st.text_input(
                            f"`{uf.name}`",
                            value=default_out,
                            key=f"bp_fname_{st.session_state['bp_uploader_key']}_{idx_f}_{active_member}_{uf.name}",
                            label_visibility="visible"
                        )

        c_act1, c_act2 = st.columns([4, 1])
        with c_act2:
            if st.button("🗑️ Clear Files", key=f"bp_clear_up_{st.session_state['bp_uploader_key']}", use_container_width=True):
                st.session_state["bp_uploader_key"] += 1
                st.rerun()
        with c_act1:
            run_bp_clicked = st.button(f"⚡ Process {n_up} Sheet{'s' if n_up > 1 else ''} & Apply Standard Billing", type="primary", use_container_width=True, key=f"bp_run_btn_{st.session_state['bp_uploader_key']}")
        if run_bp_clicked:
            qc_codes = core_engine.load_qc_exception_codes()
            new_results = []
            prog = st.progress(0.0, text="Processing sheets...")
            os.makedirs(OUTPUT_DIR, exist_ok=True)
            prune_generated_output()
            import uuid as _uuid
            ts_tag = f"{int(time.time())}_{_uuid.uuid4().hex[:10]}"

            for f_i, uf in enumerate(uploaded_bp_files):
                t_s = time.time()
                fname = uf.name
                buf = io.BytesIO(uf.getvalue())
                df_raw = None
                try:
                    if fname.lower().endswith(".csv"):
                        df_raw = load_csv_safely(buf)
                    else:
                        xl = load_excel_safely(buf, fname)
                        target_sheet = core_engine.select_best_excel_sheet(xl)
                        df_raw = xl.parse(target_sheet, header=None)
                        try:
                            xl.close()
                        except Exception:
                            pass
                except Exception as e:
                    st.error(f"Could not read '{fname}': {e}")
                    continue

                if df_raw is None or len(df_raw) == 0:
                    st.warning(f"File '{fname}' is empty.")
                    continue

                df_clean, _, bp_stats = core_engine.fast_process_dataframe(df_raw, qc_codes, fname, drop_high_non_china=True)
                del df_raw
                if df_clean is None or len(df_clean) == 0:
                    st.warning(f"No valid rate rows extracted from '{fname}'.")
                    continue

                # Billing Portal applies Country Billing.xlsx (including missing pulses; protected countries skipped)
                has_mm, mm_list, mm_summary, _ = bm.audit_dataframe_billing(df_clean, include_missing=True) if hasattr(bm, "audit_dataframe_billing") else (False, [], {}, 0)

                prot_count = 0
                for d_v, c_v in zip(df_clean['Summary'].tolist(), df_clean['Dial Code'].tolist()):
                    d_low = str(d_v).lower()
                    c_str = bm.clean_dial_code_str(c_v)
                    if (any(k in d_low for k in ['colombia', 'philippine', 'phili', 'indonesia', 'russia', 'china']) or
                        c_str.startswith(('57', '63', '62', '86')) or
                        (c_str.startswith('7') and not c_str.startswith(('76', '77')))):
                        prot_count += 1

                eff_arg = chosen_date_val if update_date_flag else None
                df_final = bm.apply_standard_billing_to_dataframe(df_clean, mm_list, new_effective_date=eff_arg) if mm_list else df_clean.copy()

                country_labels, _ = _group_mismatches_by_country(mm_list)

                def _build_bp_preview(base_df, final_df, mm_rows):
                    pv = []
                    for mm in (mm_rows or [])[:200]:
                        r_i = mm.get("row_idx", -1)
                        raw_d = str(mm.get("destination", "")).strip()
                        can_d = str(mm.get("canonical_destination", "")).strip()
                        d_disp = f"{raw_d} ({can_d})" if (can_d and raw_d.lower() != can_d.lower()) else raw_d
                        pv.append({
                            "Dial Code": mm.get("dial_code", ""),
                            "Destination": d_disp,
                            "Old Billing": mm.get("vendor_pulse", ""),
                            "New Billing": mm.get("standard_pulse", ""),
                            "Old Date": (str(base_df.iloc[r_i].get("Eff. Date", "")).strip() or "-") if (0 <= r_i < len(base_df)) else "-",
                            "New Date": (str(final_df.iloc[r_i].get("Eff. Date", "")).strip() or "-") if (0 <= r_i < len(final_df)) else "-",
                        })
                    return pv

                changed_preview = _build_bp_preview(df_clean, df_final, mm_list)

                xl_bytes = core_engine.generate_target_excel_bytes(df_final)
                csv_bytes = core_engine.generate_target_csv_bytes(df_final)

                src_stem_fb = re.sub(r'^(?:name\s*[-:]?\s*)', '', fname.rsplit('.', 1)[0], flags=re.I).strip()
                fallback_out = f"{src_stem_fb} Billing change {active_member}"
                raw_out_name = bp_file_names.get(f_i, fallback_out)
                out_stem = re.sub(r'[/\\:*?"<>|]', '_', str(raw_out_name or fallback_out).strip()).strip()
                if out_stem.lower().endswith(".xlsx"):
                    out_stem = out_stem[:-5].strip()
                if not out_stem:
                    out_stem = re.sub(r'[/\\:*?"<>|]', '_', fallback_out).strip()

                xl_filename = f"{out_stem}.xlsx"
                # CSV follows the Vendor/Customer rule: strip any "(<member>) Billing change..." anywhere so CSV never carries user/billing tags
                csv_base = re.sub(r'(?:[\s_-]+(?<![a-z0-9])(?:kaif|arhama|aliba)(?![a-z0-9]))?[\s_-]*(?<![a-z0-9])billing[\s_-]+change(?![a-z0-9]).*$', '', out_stem, flags=re.I).strip(' -_')
                if active_member:
                    csv_base = re.sub(rf'[\s_-]*(?<![a-z0-9]){re.escape(str(active_member).strip())}(?![a-z0-9])\s*$', '', csv_base, flags=re.I).strip(' -_')
                clean_src_fb = re.sub(r'(?:[\s_-]+(?<![a-z0-9])(?:kaif|arhama|aliba)(?![a-z0-9]))?[\s_-]*(?<![a-z0-9])billing[\s_-]+change(?![a-z0-9]).*$', '', src_stem_fb, flags=re.I).strip(' -_')
                csv_filename = core_engine.build_csv_output_filename(csv_base or clean_src_fb or src_stem_fb)

                # Store outputs + pre-fix base snapshot on disk for low memory footprint & selective re-apply
                xl_disk_p = os.path.join(OUTPUT_DIR, f"bp_{ts_tag}_{f_i}.xlsx")
                csv_disk_p = os.path.join(OUTPUT_DIR, f"bp_{ts_tag}_{f_i}.csv")
                base_disk_p = os.path.join(OUTPUT_DIR, f"bp_{ts_tag}_{f_i}_base.pkl")
                with open(xl_disk_p, "wb") as fx:
                    fx.write(xl_bytes)
                with open(csv_disk_p, "wb") as fc:
                    fc.write(csv_bytes)
                try:
                    import pickle as _pkl
                    with open(base_disk_p, "wb") as fp:
                        _pkl.dump({"df_base": df_clean, "mm_list": mm_list, "eff_arg": eff_arg}, fp)
                except Exception:
                    base_disk_p = None

                n_tot = len(df_final)
                del df_clean, df_final, xl_bytes, csv_bytes
                gc.collect()

                new_results.append({
                    "source_name": fname,
                    "xl_filename": xl_filename,
                    "csv_filename": csv_filename,
                    "xl_disk_p": xl_disk_p,
                    "csv_disk_p": csv_disk_p,
                    "base_disk_p": base_disk_p,
                    "total_rows": n_tot,
                    "protected_count": prot_count,
                    "rates_minus1_count": int((bp_stats or {}).get("rates_minus1_count", 0) or 0),
                    "high_rate_removed": int((bp_stats or {}).get("high_rate_removed", 0) or 0),
                    "changed_count": len(mm_list),
                    "changed_preview": changed_preview,
                    "summary_map": [(f"{k[0]} → {k[1]}", v) for k, v in mm_summary.items()] if mm_summary else [],
                    "country_labels": country_labels,
                    "selected_labels": list(country_labels),
                    "rev": 0,
                    "date_applied_label": chosen_date_val.strftime("%m/%d/%Y") if update_date_flag else "Original Dates Kept",
                    "elapsed": time.time() - t_s
                })
                prog.progress((f_i + 1) / n_up, text=f"Processed {f_i + 1}/{n_up}: {fname}")

            prog.empty()
            if new_results:
                st.session_state["billing_portal_results"] = new_results
                st.session_state["bp_uploader_key"] += 1
                st.rerun()

    # Compact Results List (Fits cleanly on screen even for 5-10 files)
    results_bp = st.session_state["billing_portal_results"]
    if results_bp:
        c_hdr_l, c_hdr_r = st.columns([4, 1])
        with c_hdr_l:
            st.markdown(f"#### ✅ Processed Sheets ({len(results_bp)})")
        with c_hdr_r:
            if st.button("🗑️ Clear", key="bp_clear_results", use_container_width=True):
                for r_old in results_bp:
                    for pk in ("xl_disk_p", "csv_disk_p", "base_disk_p"):
                        try:
                            if r_old.get(pk) and os.path.exists(r_old[pk]):
                                os.remove(r_old[pk])
                        except Exception:
                            pass
                st.session_state["billing_portal_results"] = []
                st.session_state["bp_uploader_key"] += 1
                st.rerun()

        _bp_tot_rows = sum(int(x.get("total_rows", 0) or 0) for x in results_bp)
        _bp_tot_chg = sum(int(x.get("changed_count", 0) or 0) for x in results_bp)
        _bp_tot_prot = sum(int(x.get("protected_count", 0) or 0) for x in results_bp)
        _bp_tot_same = max(0, _bp_tot_rows - _bp_tot_chg)
        st.markdown(
            f'<div class="th-kpi-strip">'
            f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">Total Rows</span><span class="th-kpi-pill-val">{_bp_tot_rows:,}</span></div>'
            f'<div class="th-kpi-pill {"is-warn" if _bp_tot_chg > 0 else "is-ok"}"><span class="th-kpi-pill-lbl">Billing Changed</span><span class="th-kpi-pill-val">{_bp_tot_chg:,}</span></div>'
            f'<div class="th-kpi-pill is-ok"><span class="th-kpi-pill-lbl">Unchanged</span><span class="th-kpi-pill-val">{_bp_tot_same:,}</span></div>'
            f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">Protected</span><span class="th-kpi-pill-val">{_bp_tot_prot:,}</span></div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        _st_bp_frag = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None) or (lambda fn: fn)

        @_st_bp_frag
        def _render_bp_card_frag(idx, item):
            n_changed = item.get("changed_count", 0)
            n_total = item.get("total_rows", 0)
            rev_n = item.get("rev", 0)
            xl_name = item.get("xl_filename", "Billing change Kaif.xlsx")
            csv_name = item.get("csv_filename", "rate_deck.csv")
            sum_badges = " • ".join([f"{lbl} ({cnt:,})" for lbl, cnt in item.get("summary_map", [])])

            badge_bg = "var(--th-warning-bg)" if n_changed > 0 else "#DCFCE7"
            badge_col = "#92400E" if n_changed > 0 else "#166534"
            badge_txt = f"⚡ {n_changed:,} Changed" if n_changed > 0 else "✅ 0 Changes"

            st.markdown(f"""
            <div style="background: #FFFFFF; border: 1.5px solid #CBD5E1; border-radius: 8px; padding: 10px 14px; margin-bottom: 6px;">
                <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 6px;">
                    <div style="font-weight: 800; color: #0C4A6E; font-size: 0.92rem;">📁 {_html.escape(str(xl_name))}</div>
                    <div style="display: flex; gap: 6px; align-items: center;">
                        <span style="background: {badge_bg}; color: {badge_col}; font-size: 0.72rem; font-weight: 700; padding: 2px 8px; border-radius: 10px;">{badge_txt}</span>
                        <span style="background: var(--th-primary-100); color: #075985; font-size: 0.72rem; font-weight: 700; padding: 2px 8px; border-radius: 10px;">{n_total:,} Rows</span>
                    </div>
                </div>
                <div style="font-size: 0.74rem; color: #64748B; margin-top: 2px;">
                    📅 <b>{item.get('date_applied_label', 'Kept')}</b>{(' • ' + sum_badges) if sum_badges else ''}
                </div>
            </div>
            """, unsafe_allow_html=True)

            _is_deck_email_locked("billing", item, xl_disk_path=item.get("xl_disk_p"))
            c_dl1, c_dl2, c_pop = st.columns([1.3, 1.3, 1.1])
            with c_dl1:
                st.download_button(
                    label="📥 Excel (.xlsx)",
                    data=read_disk_bytes(item.get("xl_disk_p")),
                    file_name=xl_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"bp_dl_xl_{idx}_{rev_n}",
                    type="primary",
                    use_container_width=True,
                    on_click=_on_portal_download_click,
                    args=("billing", item, item.get("xl_disk_p"), item.get("csv_disk_p")),
                )
            with c_dl2:
                st.download_button(
                    label="📄 CSV (.csv)",
                    data=read_disk_bytes(item.get("csv_disk_p")),
                    file_name=csv_name,
                    mime="text/csv",
                    key=f"bp_dl_csv_{idx}_{rev_n}",
                    use_container_width=True,
                    on_click=_on_portal_download_click,
                    args=("billing", item, item.get("xl_disk_p"), item.get("csv_disk_p")),
                )
            with c_pop:
                preview_rows = item.get("changed_preview", [])
                country_opts = item.get("country_labels", [])
                pop_lbl = f"📋 {n_changed:,} Changes ▾" if n_changed > 0 else "📋 0 Changes ▾"
                with st.popover(pop_lbl, use_container_width=True):
                    st.caption(
                        f"**{item.get('source_name', '')}** • Date: **{item.get('date_applied_label', 'Kept')}**"
                        + (f" • {sum_badges}" if sum_badges else "")
                    )
                    base_dp = item.get("base_disk_p")
                    if country_opts and base_dp and os.path.exists(base_dp):
                        chosen_lbls = st.multiselect(
                            "Destinations Applied:",
                            options=country_opts,
                            default=item.get("selected_labels", country_opts),
                            key=f"bp_sel_cntry_{idx}_{rev_n}"
                        )
                        if st.button("🔄 Apply Selected Only", key=f"bp_reapply_btn_{idx}_{rev_n}", type="primary", use_container_width=True):
                            import pickle as _pkl
                            with open(base_dp, "rb") as fp:
                                snap = _pkl.load(fp)
                            df_base = snap["df_base"]
                            all_mm_snap = snap["mm_list"]
                            eff_snap = snap["eff_arg"]
                            _, lbl_map_snap = _group_mismatches_by_country(all_mm_snap)
                            chosen_mm = [m for l in chosen_lbls for m in lbl_map_snap.get(l, [])]
                            df_new = bm.apply_standard_billing_to_dataframe(df_base, chosen_mm, new_effective_date=eff_snap) if chosen_mm else df_base.copy()
                            with open(item["xl_disk_p"], "wb") as fx:
                                fx.write(core_engine.generate_target_excel_bytes(df_new))
                            with open(item["csv_disk_p"], "wb") as fc:
                                fc.write(core_engine.generate_target_csv_bytes(df_new))
                            new_sum = {}
                            new_pv = []
                            for mm in chosen_mm:
                                k_s = (mm.get("vendor_pulse", ""), mm.get("standard_pulse", ""))
                                new_sum[k_s] = new_sum.get(k_s, 0) + 1
                            for mm in chosen_mm[:200]:
                                r_i = mm.get("row_idx", -1)
                                raw_d = str(mm.get("destination", "")).strip()
                                can_d = str(mm.get("canonical_destination", "")).strip()
                                d_disp = f"{raw_d} ({can_d})" if (can_d and raw_d.lower() != can_d.lower()) else raw_d
                                new_pv.append({
                                    "Dial Code": mm.get("dial_code", ""),
                                    "Destination": d_disp,
                                    "Old Billing": mm.get("vendor_pulse", ""),
                                    "New Billing": mm.get("standard_pulse", ""),
                                    "Old Date": (str(df_base.iloc[r_i].get("Eff. Date", "")).strip() or "-") if (0 <= r_i < len(df_base)) else "-",
                                    "New Date": (str(df_new.iloc[r_i].get("Eff. Date", "")).strip() or "-") if (0 <= r_i < len(df_new)) else "-",
                                })
                            item["changed_count"] = len(chosen_mm)
                            item["changed_preview"] = new_pv
                            item["summary_map"] = [(f"{k[0]} → {k[1]}", v) for k, v in new_sum.items()]
                            item["selected_labels"] = list(chosen_lbls)
                            item["rev"] = rev_n + 1
                            st.rerun()
                    if preview_rows:
                        st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True, height=260)
                        if n_changed > 200:
                            st.caption(f"Showing first 200 of {n_changed:,} changed rows (all {n_changed:,} in Excel & CSV).")
                    elif not country_opts:
                        st.info("All rows already matched Country Billing standard — original billing kept.")

        for idx, item in enumerate(results_bp):
            _render_bp_card_frag(idx, item)


# Sidebar already mounted at top

# ----------------- ROUTER DISPATCH -----------------
_route_slug = _portal_slug(active_portal)
if _route_slug == "super_admin":
    render_super_admin_accounts_tabs()
    st.stop()

elif _route_slug == "team_chat":
    import team_chat
    team_chat.render_team_chat_view(current_user, dark_mode=bool(st.session_state.get("th_dark_mode", False)))
    st.stop()

elif _route_slug == "billing":
    render_billing_portal_view()
    st.stop()

elif _route_slug == "customer":
    if is_admin:
        customer_nav_mode = st.radio(
            "Customer Navigation:",
            ["⚡ Customer Rate Standardizer", "👑 Customer Admin Controls"],
            horizontal=True,
            key="cust_main_nav_toggle",
            label_visibility="collapsed"
        )
    else:
        customer_nav_mode = "⚡ Customer Rate Standardizer"
    
    if is_admin and customer_nav_mode == "👑 Customer Admin Controls":
        render_customer_master_az_tab()
        st.stop()
    else:
        render_customer_standardizer_view()
        st.stop()

elif _route_slug == "vendor":
    if is_admin:
        vendor_nav_mode = st.radio(
            "Vendor Navigation:",
            ["⚡ Rate Deck Standardizer", "👑 Vendor Admin Controls"],
            horizontal=True,
            key="vend_main_nav_toggle",
            label_visibility="collapsed"
        )
    else:
        vendor_nav_mode = "⚡ Rate Deck Standardizer"

    if is_admin and vendor_nav_mode == "👑 Vendor Admin Controls":
        render_billing_rules_tab()
        st.stop()

st.write("")

qc_codes = load_qc_exception_codes()

# Initialize active session processed results (Fresh session on login, no cross-session restore)
if "processed_results" not in st.session_state:
    st.session_state.processed_results = None
    st.session_state.elapsed_time = None

# If sheets were just processed, trigger automatic browser download via JS
if st.session_state.get("just_processed") and st.session_state.processed_results:
    st.session_state.pop("just_processed", None)
    first_item = st.session_state.processed_results[0]
    f_b = first_item.get("bytes") or read_disk_bytes(first_item.get("cached_path"))
    # Only trigger JS download for small payloads (<250KB) to avoid WebSocket buffer overflow and browser freeze
    if f_b and len(f_b) < 250_000:
        try:
            b64_str = base64.b64encode(f_b).decode('utf-8')
            fname_dl = first_item["filename"]
            fname_js = json.dumps(str(fname_dl)).replace("</", "<\\/")  # safe JS string literal
            components.html(f"""
            <script>
                try {{
                    var a = document.createElement('a');
                    a.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64_str}';
                    a.download = {fname_js};
                    document.body.appendChild(a);
                    a.click();
                }} catch(e) {{}}
            </script>
            """, height=0, width=0)
        except Exception:
            pass


def _compute_vendor_date_badge(eff_date_obj, today_dt=None):
    """Returns (badge_type, badge_label) comparing effective date against IST today."""
    if not eff_date_obj:
        return "green", "Live"
    if today_dt is None:
        today_dt = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
    date_display_str = eff_date_obj.strftime("%d-%b-%Y")
    if eff_date_obj > today_dt:
        return "red", f"Future: {date_display_str}"
    if eff_date_obj < today_dt:
        return "orange", f"Past: {date_display_str}"
    return "green", f"Live: {date_display_str}"


def _apply_vendor_missing_date(item, picked_date):
    """Applies a user-selected Effective Date to a dateless Vendor deck and refreshes Excel/CSV bytes on disk.
    Preserves Country Billing fallback pulses if they were applied."""
    if not isinstance(item, dict) or picked_date is None:
        return
    if isinstance(picked_date, datetime.datetime):
        picked_date = picked_date.date()
    df_clean = item.get("df_clean")
    if df_clean is None or len(df_clean) == 0:
        return

    dt_dt = datetime.datetime.combine(picked_date, datetime.time.min)
    eff_short = picked_date.strftime("%m-%d-%y")
    df_clean = df_clean.copy()
    df_clean["_dt_obj"] = [dt_dt] * len(df_clean)
    df_clean["Eff. Date"] = [eff_short] * len(df_clean)
    item["df_clean"] = df_clean

    xl_bytes = core_engine.generate_target_excel_bytes(df_clean)
    csv_bytes = core_engine.generate_target_csv_bytes(df_clean)

    for disk_p, payload in ((item.get("cached_path"), xl_bytes), (item.get("cached_csv_path"), csv_bytes)):
        if disk_p:
            try:
                with open(disk_p, "wb") as fh:
                    fh.write(payload)
            except Exception:
                pass
    for sp in (item.get("saved_paths") or []):
        try:
            if str(sp).lower().endswith(".csv"):
                with open(sp, "wb") as fh:
                    fh.write(csv_bytes)
            elif str(sp).lower().endswith(".xlsx"):
                with open(sp, "wb") as fh:
                    fh.write(xl_bytes)
        except Exception:
            pass

    b_type, b_label = _compute_vendor_date_badge(picked_date)
    item["date_badge_type"] = b_type
    item["date_badge_label"] = b_label
    item["applied_date_iso"] = picked_date.strftime("%Y-%m-%d")
    item["effective_date"] = item["applied_date_iso"]
    item.pop("_email_sent_for_id", None)
    del xl_bytes, csv_bytes
    gc.collect()


_st_vendor_frag = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None) or (lambda fn: fn)


@_st_vendor_frag
def render_executive_deck_card(idx, item, is_single=False):
    out_name = re.sub(r'\bupdated\b', 'Updated', str(item["filename"]), flags=re.IGNORECASE)
    cached_p = item.get("cached_path") or os.path.join(OUTPUT_DIR, out_name)
    out_bytes = read_disk_bytes(cached_p)
    stats = item.get("stats", {})
    for _cw in stats.get('column_warnings') or []:
        st.warning(f"⚠️ {_cw}")

    clean_rows_display = stats.get('final_clean_rows', item.get('rows_count', 0))
    initial_rows = stats.get('initial_rows', clean_rows_display)
    qc_ex = stats.get('qc_excluded', 0)
    nanp_ex = stats.get('nanp_excluded', 0)
    minus1_ex = stats.get('rates_minus1_count', 0)
    dedup_ex = stats.get('dedup_excluded', 0)

    # Date Badge
    date_badge_type = item.get("date_badge_type", "green")
    date_badge_label = item.get("date_badge_label", "Live")
    if date_badge_type == "red":
        date_pill = f'<span style="background: var(--th-danger-bg); color: #DC2626; border: 1.5px solid #F87171; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap; display: inline-block;">🔴 {date_badge_label}</span>'
    elif date_badge_type == "orange":
        date_pill = f'<span style="background: #FFF7ED; color: #EA580C; border: 1.5px solid #FB923C; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap; display: inline-block;">🟠 {date_badge_label}</span>'
    else:
        date_pill = f'<span style="background: #F0FDF4; color: #16A34A; border: 1.5px solid #4ADE80; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap; display: inline-block;">🟢 {date_badge_label}</span>'

    # Country Billing fallback info banner
    fallback_banner = ""
    if stats.get('billing_from_country_fallback'):
        fallback_banner = (
            f'<div style="margin-bottom: 8px; padding: 10px 12px; background: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 8px; display: flex; align-items: center; gap: 8px;">'
            f'<span style="font-size: 1.1rem;">ℹ️</span>'
            f'<span style="color: #1D4ED8; font-weight: 600; font-size: 0.85rem;">Vendor sheet had no billing columns — Minimum &amp; Increment filled from Country Billing.</span>'
            f'</div>'
        )

    mismatches = item.get("mismatches", [])
    has_mm = len(mismatches) > 0

    dedup_chip = (
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: var(--th-danger-bg); border: 1px solid #FECACA; border-radius: 6px;">'
        f'<span style="color: #991B1B; font-weight: 700;">✂️ DUPLICATES REMOVED</span>'
        f'<span style="color: #DC2626; font-weight: 800; font-size: 0.95rem;">{dedup_ex:,}</span>'
        f'</div>'
    ) if dedup_ex > 0 else ""

    sheet_tag = stats.get('selected_sheet')
    billing_tag = stats.get('billing_mode')
    meta_chips = ""
    if sheet_tag:
        meta_chips += (
            f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 6px;">'
            f'<span style="color: #1D4ED8; font-weight: 700;">📑 SHEET TAB</span>'
            f'<span style="color: #1E3A8A; font-weight: 800; font-size: 0.85rem;">{sheet_tag}</span>'
            f'</div>'
        )
    if billing_tag:
        meta_chips += (
            f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #ECFDF5; border: 1px solid #A7F3D0; border-radius: 6px;">'
            f'<span style="color: #047857; font-weight: 700;">⏱️ BILLING MODE</span>'
            f'<span style="color: #065F46; font-weight: 800; font-size: 0.85rem;">{billing_tag}</span>'
            f'</div>'
        )

    stats_html = (
        f'<div style="min-width: 260px; font-family: -apple-system, BlinkMacSystemFont, sans-serif;">'
        f'{fallback_banner}'
        f'<div style="font-weight: 700; color: #0C4A6E; font-size: 0.88rem; margin-bottom: 8px; border-bottom: 1.5px solid #E2E8F0; padding-bottom: 6px;">'
        f'📊 Row Breakdown & QC Stats'
        f'</div>'
        f'<div style="display: flex; flex-direction: column; gap: 6px; font-size: 0.82rem;">'
        f'{meta_chips}'
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: var(--th-bg); border: 1px solid var(--th-border); border-radius: 6px;">'
        f'<span style="color: #0369A1; font-weight: 700;">📥 VENDOR INPUT</span>'
        f'<span style="color: #0C4A6E; font-weight: 800; font-size: 0.95rem;">{initial_rows:,}</span>'
        f'</div>'
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px;">'
        f'<span style="color: #15803D; font-weight: 700;">✅ CLEAN OUTPUT</span>'
        f'<span style="color: #166534; font-weight: 800; font-size: 0.95rem;">{clean_rows_display:,}</span>'
        f'</div>'
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #FFFBEB; border: 1px solid #FDE68A; border-radius: 6px;">'
        f'<span style="color: #92400E; font-weight: 700;">🚫 BLOCKED CODES</span>'
        f'<span style="color: #B45309; font-weight: 800; font-size: 0.95rem;">{qc_ex:,}</span>'
        f'</div>'
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px;">'
        f'<span style="color: var(--th-text-muted); font-weight: 700;">🚫 NANP (+1)</span>'
        f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{nanp_ex:,}</span>'
        f'</div>'
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px;">'
        f'<span style="color: var(--th-text-muted); font-weight: 700;">🚫 RATES TO -1</span>'
        f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{minus1_ex:,}</span>'
        f'</div>'
        f'{dedup_chip}'
        f'</div>'
        f'</div>'
    )

    prefix_tag = f'<span style="background: #E2E8F0; color: var(--th-text-muted); font-size: 0.72rem; font-weight: 800; padding: 2px 6px; border-radius: 4px; margin-right: 4px;">#{idx+1}</span>' if not is_single else ""
    orig_name = item.get("original_filename") or item.get("vendor_name") or out_name

    with st.container(border=True):
        if fallback_banner:
            st.markdown(fallback_banner, unsafe_allow_html=True)
        if has_mm:
            st.markdown(f"""
            <style>
            div.st-key-popover_mm_{idx}_{is_single} button {{
                background-color: #FFFBEB !important;
                border: 1.5px solid #FCD34D !important;
                color: #B45309 !important;
                font-weight: 700 !important;
                font-size: 0.78rem !important;
            }}
            div.st-key-popover_mm_{idx}_{is_single} button:hover {{
                background-color: var(--th-warning-bg) !important;
                border-color: #F59E0B !important;
                color: #78350F !important;
            }}
            </style>
            """, unsafe_allow_html=True)

            c_name, c_mm, c_fix, c_stats, c_date = st.columns([2.3, 1.2, 1.2, 0.8, 1.1])
            with c_name:
                st.markdown(
                    f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                    f'{prefix_tag}📁 {_html.escape(str(orig_name))}'
                    f'</div>',
                    unsafe_allow_html=True
                )
            _render_mismatch_popover_and_fix_all(
                item,
                mismatches,
                c_mm,
                c_fix,
                key_prefix=f"vend_{idx}_{is_single}",
                is_customer=False,
                pop_key=f"popover_mm_{idx}_{is_single}",
                fix_key=f"btn_apply_std_billing_{idx}_{is_single}"
            )
            with c_stats:
                with st.popover("📊 Stats ▾", use_container_width=True, key=f"popover_stats_{idx}_{is_single}"):
                    st.markdown(stats_html, unsafe_allow_html=True)
            with c_date:
                st.markdown(
                    f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                    f'{date_pill}'
                    f'</div>',
                    unsafe_allow_html=True
                )
        else:
            c_name, c_stats, c_date = st.columns([3.5, 0.9, 1.2])
            with c_name:
                st.markdown(
                    f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                    f'{prefix_tag}📁 {_html.escape(str(orig_name))}'
                    f'</div>',
                    unsafe_allow_html=True
                )
            with c_stats:
                with st.popover("📊 Stats ▾", use_container_width=True, key=f"popover_stats_{idx}_{is_single}"):
                    st.markdown(stats_html, unsafe_allow_html=True)
            with c_date:
                st.markdown(
                    f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                    f'{date_pill}'
                    f'</div>',
                    unsafe_allow_html=True
                )

        if item.get("date_missing"):
            ist_today = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
            applied_iso = item.get("applied_date_iso")
            suggested_iso = item.get("suggested_date_iso") or ""
            try:
                def_dt = datetime.date.fromisoformat(applied_iso or suggested_iso) if (applied_iso or suggested_iso) else ist_today
            except ValueError:
                def_dt = ist_today
            c_dt_msg, c_dt_pick, c_dt_btn = st.columns([2.2, 1.3, 1.0], vertical_alignment="bottom")
            with c_dt_msg:
                if applied_iso:
                    st.success(f"📅 Effective Date set to **{item.get('date_badge_label', '')}** in Excel & CSV.")
                elif suggested_iso:
                    st.warning(
                        f"⚠️ No Effective Date in the sheet. The file name has **{def_dt.strftime('%m-%d-%Y')}**, "
                        "but the Excel & CSV are still blank: click **✅ Apply Date** to write it."
                    )
                else:
                    st.warning("⚠️ No Effective Date found in sheet — select date (from email) if needed:")
            with c_dt_pick:
                picked_dt = st.date_input(
                    "Effective Date:",
                    value=def_dt,
                    format="MM-DD-YYYY",
                    key=f"vend_missing_date_in_{idx}_{is_single}_{item.get('filename', '')}",
                )
            with c_dt_btn:
                apply_clicked = st.button(
                    "✅ Apply Date",
                    key=f"vend_btn_apply_date_{idx}_{is_single}",
                    type="secondary",
                    use_container_width=True,
                )
            if apply_clicked or (picked_dt != def_dt):
                _apply_vendor_missing_date(item, picked_dt)
                st.rerun()

        # Download Buttons: Excel (Standardized A to Z) + CSV + Partial
        csv_name = item.get("csv_filename") or core_engine.build_csv_output_filename(item.get("vendor_name", out_name))
        cached_csv_p = item.get("cached_csv_path") or os.path.join(OUTPUT_DIR, csv_name)
        csv_data = read_disk_bytes(cached_csv_p)
        _is_deck_email_locked("vendor", item, xl_disk_path=cached_p)
        c_dl1, c_dl2, c_dl3 = st.columns([2.6, 1.2, 1.2])
        with c_dl1:
            st.download_button(
                label=f"📊 Download: {out_name}",
                data=out_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"exec_dl_excel_{idx}_{is_single}",
                type="primary",
                use_container_width=True,
                on_click=_on_portal_download_click,
                args=("vendor", item, cached_p, cached_csv_p),
            )
        with c_dl2:
            st.download_button(
                label="📄 Download CSV",
                data=csv_data,
                file_name=csv_name,
                mime="text/csv",
                key=f"exec_dl_csv_{idx}_{is_single}",
                type="secondary",
                use_container_width=True,
                on_click=_on_portal_download_click,
                args=("vendor", item, cached_p, cached_csv_p),
            )
        with c_dl3:
            partial_name = core_engine.build_partial_filename(out_name)
            st.download_button(
                label="📑 Partial (.xlsx)",
                data=out_bytes,
                file_name=partial_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                help=f"Download with Partial filename: {partial_name}",
                key=f"exec_dl_partial_{idx}_{is_single}",
                type="secondary",
                use_container_width=True,
                on_click=_on_portal_download_click,
                args=("vendor", item, cached_p, cached_csv_p),
            )

# Display persistent results AT THE TOP (Never hidden below the fold!)
if st.session_state.processed_results:
    results = st.session_state.processed_results
    elapsed_sec = st.session_state.get("elapsed_time")

    _v_clean = sum(int((r.get("stats") or {}).get("final_clean_rows", r.get("rows_count", 0)) or 0) for r in results)
    _v_filtered = sum(int((r.get("stats") or {}).get("qc_excluded", 0) or 0) + int((r.get("stats") or {}).get("nanp_excluded", 0) or 0) for r in results)
    _v_minus1 = sum(int((r.get("stats") or {}).get("rates_minus1_count", 0) or 0) for r in results)
    _v_mm = sum(len(r.get("mismatches") or []) for r in results)
    st.markdown(
        f'<div class="th-kpi-strip">'
        f'<div class="th-kpi-pill is-ok"><span class="th-kpi-pill-lbl">Clean Output</span><span class="th-kpi-pill-val">{_v_clean:,}</span></div>'
        f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">QC + NANP Removed</span><span class="th-kpi-pill-val">{_v_filtered:,}</span></div>'
        f'<div class="th-kpi-pill"><span class="th-kpi-pill-lbl">Rates Set -1</span><span class="th-kpi-pill-val">{_v_minus1:,}</span></div>'
        f'<div class="th-kpi-pill {"is-warn" if _v_mm > 0 else "is-ok"}"><span class="th-kpi-pill-lbl">Billing Mismatch</span><span class="th-kpi-pill-val">{_v_mm:,}</span></div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    st.markdown("---")
    col_hdr, col_clr = st.columns([3.8, 1.2])
    with col_hdr:
        elapsed_badge = f'<span style="background: #DCFCE7; color: #166534; font-weight: 700; font-size: 0.78rem; padding: 2px 10px; border-radius: 12px; border: 1px solid #86EFAC;">⏱️ {elapsed_sec:.2f}s</span>' if elapsed_sec is not None else ""
        st.markdown(
            f'<div class="th-banner-shimmer" style="display: inline-flex; align-items: center; gap: 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 20px; padding: 4px 14px; margin: 2px 0;">'
            f'<span style="font-weight: 700; color: #166534; font-size: 0.88rem;">🎉 {len(results)} Sheet(s) Standardized Successfully</span>'
            f'{elapsed_badge}'
            f'</div>',
            unsafe_allow_html=True
        )
    with col_clr:
        if st.button("🗑️ Clear / Reset", type="secondary", use_container_width=True, key="top_clear_results_btn"):
            curr_u = current_user.get("username", "kaif") if ("current_user" in locals() and isinstance(current_user, dict)) else "kaif"
            clear_user_processed_cache(curr_u)
            for _old in (st.session_state.get("processed_results") or []):
                for _pk in ("cached_path", "cached_csv_path"):
                    _dp = _old.get(_pk) if isinstance(_old, dict) else None
                    if _dp and os.path.dirname(os.path.abspath(_dp)) == os.path.abspath(OUTPUT_DIR) and os.path.exists(_dp):
                        try:
                            os.remove(_dp)
                        except OSError:
                            pass
            for z_key in ["batch_zip_xl_path", "batch_zip_csv_path"]:
                z_p = st.session_state.get(z_key)
                if z_p and os.path.exists(z_p):
                    try:
                        os.remove(z_p)
                    except Exception:
                        pass
                st.session_state[z_key] = None
            st.session_state.processed_results = None
            st.session_state.elapsed_time = None
            st.session_state["cache_cleared"] = True
            st.session_state.uploader_key = st.session_state.get("uploader_key", 0) + 1
            gc.collect()
            st.rerun()

    if len(results) > 1:
        st.markdown(f"**📦 {len(results)} Sheets Standardized** ({elapsed_sec:.2f}s)")

        summary_rows = []
        for idx, item in enumerate(results):
            s = item.get("stats", {})
            summary_rows.append({
                "#": idx + 1,
                "Standardized File": item["filename"],
                "Clean Rows": f"{s.get('final_clean_rows', item.get('rows_count', 0)):,}",
                "Blocked Codes": f"{s.get('qc_excluded', 0):,}",
                "NANP (+1)": f"{s.get('nanp_excluded', 0):,}",
                "Status": "✅ Complete"
            })
        st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

        for idx, item in enumerate(results):
            render_executive_deck_card(idx, item, is_single=False)
    else:
        item = results[0]
        render_executive_deck_card(0, item, is_single=True)
    st.markdown("---")

if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

# File Uploader in clean light card
with st.container(border=True):
    st.markdown("**📁 Upload Vendor Rate Sheet(s)**")

    uploaded_files = st.file_uploader(
        "Upload Vendor Rate Sheet(s)",
        type=["xlsx", "xls", "csv", "zip"],
        accept_multiple_files=True,
        key=f"vendor_file_uploader_{st.session_state.uploader_key}",
        label_visibility="collapsed",
    )

if uploaded_files:
    raw_files = []
    for uploaded in uploaded_files:
        if uploaded.name.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(uploaded) as z:
                    for filename in z.namelist():
                        if filename.lower().endswith(('.xlsx', '.xls', '.csv')) and not filename.startswith('__MACOSX'):
                            file_bytes = z.read(filename)
                            raw_files.append((os.path.basename(filename), io.BytesIO(file_bytes)))
            except Exception as e:
                st.error(f"Error reading ZIP file '{uploaded.name}': {e}")
        else:
            raw_files.append((uploaded.name, uploaded))

    if len(raw_files) > 10:
        st.warning(f"⚠️ Maximum 10 sheets allowed per batch. Processing first 10 files out of {len(raw_files)}.")
        raw_files = raw_files[:10]

    if len(raw_files) > 1:
        st.markdown(f"**📝 Vendor / Trunk Names ({len(raw_files)} files)**")
    else:
        st.markdown("**📝 Vendor / Trunk Name**")

    vendor_names = {}
    for idx, (fname, f_content) in enumerate(raw_files):
        clean_stem = os.path.splitext(fname)[0]
        clean_stem = re.sub(r'_\d{8,}.*$', '', clean_stem).strip()
        default_vendor_name = f"Name - {clean_stem}"

        short_fname = fname if len(fname) <= 35 else (fname[:32] + "...")
        v_name = st.text_input(
            f"#{idx+1}: {short_fname}",
            value=default_vendor_name,
            key=f"v_name_input_{st.session_state.uploader_key}_{idx}",
            help=f"Original File: {fname}"
        )
        vendor_names[idx] = v_name

    st.write("")

    # User's explicit requested button name: Proceed for Download
    btn_label = f"⚡ Proceed for Download ({len(raw_files)} Sheets)" if len(raw_files) > 1 else "⚡ Proceed for Download"
    if st.button(btn_label, type="primary", use_container_width=True, key=f"proceed_btn_{st.session_state.uploader_key}"):
        pipeline_placeholder = st.empty()
        t_start = time.time()
        processed_list = []
        progress_bar = st.progress(0)
        prune_generated_output()

        user_dl_dir = os.path.join(os.path.expanduser('~'), 'Downloads')
        kaif_dir = r"C:\Kaif\Standardized_Sheets"
        os.makedirs(kaif_dir, exist_ok=True)

        for f_idx, (fname, f_content) in enumerate(raw_files):
            _render_pipeline_progress(pipeline_placeholder, 1, round(time.time() - t_start, 1))
            f_content.seek(0)
            df_raw = None
            xl = None
            try:
                if fname.lower().endswith(('.xlsx', '.xlsm', '.xls', '.xlsb')):
                    xl = load_excel_safely(f_content, fname)
                    target_sheet = core_engine.select_best_excel_sheet(xl)
                    df_raw = xl.parse(target_sheet, header=None)
                elif fname.lower().endswith('.csv'):
                    target_sheet = 'CSV'
                    df_raw = load_csv_safely(f_content)
            except Exception as e:
                st.error(f"Could not parse file '{fname}': {e}")
                continue
            finally:
                if xl is not None:
                    try:
                        xl.close()
                    except Exception:
                        pass
                    del xl

            if df_raw is None or len(df_raw) == 0:
                st.warning(f"File '{fname}' is empty.")
                continue

            _render_pipeline_progress(pipeline_placeholder, 2, round(time.time() - t_start, 1))
            df_clean, df_excluded, stats = core_engine.fast_process_dataframe(df_raw, qc_codes, fname)
            stats['selected_sheet'] = target_sheet
            del df_raw, df_excluded
            gc.collect()

            user_base = vendor_names.get(f_idx, f"Name - {fname}")
            final_filename = core_engine.build_output_filename(user_base, stats['comments_tag'], active_member)
            final_csv_filename = core_engine.build_csv_output_filename(user_base)

            # Pipeline step 3: Country Billing & Audit
            _render_pipeline_progress(pipeline_placeholder, 3, round(time.time() - t_start, 1))
            try:
                if hasattr(bm, "audit_dataframe_billing"):
                    res_audit = bm.audit_dataframe_billing(df_clean)
                    if isinstance(res_audit, tuple) and len(res_audit) == 4:
                        has_mm, mm_list, mm_summary, learned_count = res_audit
                    elif isinstance(res_audit, tuple) and len(res_audit) == 3:
                        has_mm, mm_list, mm_summary = res_audit
                        learned_count = 0
                    else:
                        has_mm, mm_list, mm_summary, learned_count = False, [], {}, 0
                else:
                    has_mm, mm_list, mm_summary, learned_count = False, [], {}, 0
            except Exception:
                has_mm, mm_list, mm_summary, learned_count = False, [], {}, 0
            if learned_count > 0:
                st.toast(f"🧠 Auto-learned & added {learned_count} new dial code(s) to Master Billing!", icon="✅")

            # Compute accurate date badge
            today_dt = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()

            def extract_fn_date(filename):
                return extract_date_from_filename(filename)

            eff_date_obj = None
            if '_dt_obj' in df_clean.columns:
                v_dates = [d.date() if isinstance(d, datetime.datetime) else d for d in df_clean['_dt_obj'] if d is not None and isinstance(d, (datetime.date, datetime.datetime))]
                if v_dates:
                    future_v_dates = [d for d in v_dates if d > today_dt]
                    if future_v_dates:
                        eff_date_obj = max(future_v_dates)
                    elif any(d == today_dt for d in v_dates):
                        eff_date_obj = today_dt
                    else:
                        fn_d = extract_fn_date(fname)
                        if fn_d and fn_d >= max(v_dates):
                            eff_date_obj = fn_d
                        else:
                            eff_date_obj = max(v_dates)

            date_from_filename_only = None
            if not eff_date_obj:
                fn_d = extract_fn_date(fname)
                if fn_d:
                    eff_date_obj = fn_d
                    date_from_filename_only = fn_d

            raw_dates = df_clean['Eff. Date'].dropna().tolist() if 'Eff. Date' in df_clean.columns else []
            raw_dates = [d for d in raw_dates if str(d).strip() and str(d).strip().lower() not in ('nan', 'none', 'nat')]
            date_missing = False
            suggested_date_iso = ""
            if date_from_filename_only and not raw_dates:
                date_missing = True
                suggested_date_iso = date_from_filename_only.strftime("%Y-%m-%d")
                date_badge_type = "orange"
                date_badge_label = f"File name date {date_from_filename_only.strftime('%m-%d-%y')}: not applied"
            elif eff_date_obj:
                date_badge_type, date_badge_label = _compute_vendor_date_badge(eff_date_obj, today_dt=today_dt)
            elif raw_dates:
                date_badge_type = "green"
                date_badge_label = f"Date: {raw_dates[0]}"
            else:
                date_missing = True
                date_badge_type = "orange"
                date_badge_label = "No Date in Sheet"

            # Pipeline step 4: Generating Excel & CSV
            _render_pipeline_progress(pipeline_placeholder, 4, round(time.time() - t_start, 1))

            excel_bytes = core_engine.generate_target_excel_bytes(df_clean)
            csv_bytes = core_engine.generate_target_csv_bytes(df_clean)
            clean_rows_count = len(df_clean)

            saved_paths = []
            try:
                dl_path = os.path.join(user_dl_dir, final_filename)
                with open(dl_path, "wb") as f_out:
                    f_out.write(excel_bytes)
                saved_paths.append(dl_path)
            except Exception:
                pass

            try:
                dl_csv_path = os.path.join(user_dl_dir, final_csv_filename)
                with open(dl_csv_path, "wb") as f_out:
                    f_out.write(csv_bytes)
                saved_paths.append(dl_csv_path)
            except Exception:
                pass

            try:
                kaif_path = os.path.join(kaif_dir, final_filename)
                with open(kaif_path, "wb") as f_out:
                    f_out.write(excel_bytes)
                saved_paths.append(kaif_path)
            except Exception:
                pass

            try:
                kaif_csv_path = os.path.join(kaif_dir, final_csv_filename)
                with open(kaif_csv_path, "wb") as f_out:
                    f_out.write(csv_bytes)
                saved_paths.append(kaif_csv_path)
            except Exception:
                pass

            cached_path = unique_output_path(final_filename)
            cached_csv_path = unique_output_path(final_csv_filename)
            try:
                with open(cached_path, "wb") as f_out:
                    f_out.write(excel_bytes)
            except Exception as _w_err:
                logging.getLogger("telecom_portal").warning("Could not save Excel output %s: %s", cached_path, _w_err)
                st.warning(f"⚠️ Could not save the Excel file for {fname}: {_w_err}")
            try:
                with open(cached_csv_path, "wb") as f_out:
                    f_out.write(csv_bytes)
            except Exception as _w_err:
                logging.getLogger("telecom_portal").warning("Could not save CSV output %s: %s", cached_csv_path, _w_err)
                st.warning(f"⚠️ Could not save the CSV file for {fname}: {_w_err}")

            del excel_bytes, csv_bytes
            gc.collect()

            processed_list.append({
                "filename": final_filename,
                "original_filename": fname,
                "csv_filename": final_csv_filename,
                "vendor_name": user_base,
                "bytes": None,
                "csv_bytes": None,
                "cached_path": cached_path,
                "cached_csv_path": cached_csv_path,
                "stats": stats,
                "rows_count": clean_rows_count,
                "saved_paths": saved_paths,
                "df_clean": df_clean,
                "date_badge_type": date_badge_type,
                "date_badge_label": date_badge_label,
                "date_missing": date_missing,
                "suggested_date_iso": suggested_date_iso,
                "has_mismatch": has_mm,
                "mismatches": mm_list,
                "mismatch_summary": mm_summary
            })

            progress_bar.progress((f_idx + 1) / len(raw_files))

        t_end = time.time()
        elapsed_sec = round(t_end - t_start, 2)

        _render_pipeline_progress(pipeline_placeholder, 5, elapsed_sec)

        st.session_state.batch_zip_xl_path = None
        st.session_state.batch_zip_csv_path = None

        st.session_state.pop("cache_cleared", None)
        st.session_state.processed_results = processed_list
        st.session_state.elapsed_time = elapsed_sec
        st.session_state.just_processed = True
        save_user_processed_cache(current_user.get("username", "kaif"), processed_list, elapsed_sec)

        st.session_state.uploader_key += 1
        gc.collect()
        st.rerun()
