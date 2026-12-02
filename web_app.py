import os
import datetime
import io
import csv
import re
import gc
import time
import json
import base64
import zipfile
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import importlib
from streamlit_cookies_controller import CookieController

# Initialize controller early in script execution
controller = CookieController()

import auth_manager as am
import billing_manager as bm
try:
    importlib.reload(am)
    importlib.reload(bm)
except Exception:
    pass

# Bulletproof self-contained avatar resolution
def resolve_user_avatar(username):
    u = str(username or '').strip().lower()
    if "arhama" in u:
        return "avatar_niqab_classic.png"
    elif "kaif" in u:
        return "avatar_man_glasses.png"
    elif "aliba" in u:
        return "avatar_hijab_niqab_dark.png"
    # Assign pleasant deterministic avatar from pool
    h = sum(ord(c) for c in u) % len(SAFE_AVAILABLE_AVATARS)
    return SAFE_AVAILABLE_AVATARS[h]["id"]

SAFE_AVAILABLE_AVATARS = [
    # 🧕 15 Female & Hijab Avatars (Arhama, Aliba & Girls)
    {"id": "avatar_niqab_classic.png", "title": "1. Classic Black Niqab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_niqab_dark.png", "title": "2. Dark Niqab Veil", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_bw_art.png", "title": "3. Floral Art Silhouette", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_black.png", "title": "4. Black Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_charcoal.png", "title": "5. Charcoal Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_gold.png", "title": "6. Gold Mustard Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_ruby_red.png", "title": "7. Ruby Red Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_shades_green.png", "title": "8. Green with Shades", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_coral_pink.png", "title": "9. Coral Pink Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_green_trim.png", "title": "10. Green Trim Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_hijab_silver_gray.png", "title": "11. Silver Gray Hijab", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_cartoon_curly_hair.png", "title": "12. Curly Hair Girl", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_cartoon_asian_woman.png", "title": "13. Yellow Top Specs", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_cartoon_short_hair_glasses.png", "title": "14. Short Hair Specs", "category": "Female & Hijab", "badge": ""},
    {"id": "avatar_cartoon_modern_woman.png", "title": "15. Modern Chic Girl", "category": "Female & Hijab", "badge": ""},

    # 🧔 6 Male & Executive Avatars (Kaif & Boys)
    {"id": "avatar_man_glasses.png", "title": "16. Bearded Specs (Kaif)", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_beard_suit.png", "title": "17. Suit & Beard", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_bearded_specs.png", "title": "18. Executive Specs", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_young_man.png", "title": "19. Young Casual", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_blonde_glasses.png", "title": "20. Blonde Specs", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_teen_brown_hair.png", "title": "21. Brown Hair Casual", "category": "Male & Executive", "badge": ""}
]

def save_user_avatar_choice(u_name, avatar_id):
    if hasattr(am, "update_user_avatar"):
        try:
            return am.update_user_avatar(u_name, avatar_id)
        except Exception:
            pass
    try:
        db_p = os.path.join(os.path.dirname(__file__), "users_db.json")
        if os.path.exists(db_p):
            with open(db_p, "r", encoding="utf-8") as f:
                d = json.load(f)
            u = str(u_name).strip().lower()
            if u in d.get("users", {}):
                d["users"][u]["avatar"] = avatar_id
                with open(db_p, "w", encoding="utf-8") as f:
                    json.dump(d, f, indent=2)
            return True, "Avatar updated."
    except Exception as e:
        return False, str(e)
    return True, "Avatar updated."
import core_engine
try:
    importlib.reload(core_engine)
except Exception:
    pass
import secrets
from config_manager import load_config, add_member, remove_member, set_active_member
from core_engine import (
    detect_header_row_and_columns,
    load_qc_exception_codes,
    fast_process_dataframe,
    generate_target_excel_bytes,
    generate_target_csv_bytes,
    build_output_filename,
    build_csv_output_filename,
    analyze_vendor_comments,
    TEMPLATE_DIR
)

# Output directory for reliable caching of generated Excel files
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "generated_output")
os.makedirs(OUTPUT_DIR, exist_ok=True)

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


# ----------------- SESSION STORE (TTL 8H, SERVER-SIDE + IN-MEMORY) -----------------
@st.cache_resource
def get_session_cache():
    """In-memory cache mapping sha256(token) -> {user, exp}. Fast lookups across runs."""
    return {}

# Strictly enforce authentication: session cookie + server store (no URL tokens)
def authenticate_current_session():
    if st.session_state.get("auth_logged_out"):
        return None

    # 1. Active memory user in current WebSocket session
    user = st.session_state.get("user")
    if user:
        return user

    # 2. Read tp_sid session cookie via WebSocket CookieController
    token = None
    try:
        token = controller.get("tp_sid")
    except Exception:
        pass

    # Fallback to HTTP context cookies if available
    if not token:
        try:
            if hasattr(st, "context") and hasattr(st.context, "cookies") and st.context.cookies:
                token = st.context.cookies.get("tp_sid") or st.context.cookies.get("kaif_auth_token")
        except Exception:
            pass

    if token:
        token_str = str(token).strip()
        cache = get_session_cache()
        th = am.hash_token(token_str)
        now = time.time()
        
        valid_user = None
        # Check fast in-memory cache
        if th in cache and cache[th].get("exp", 0) > now:
            valid_user = cache[th].get("user")
        else:
            # Fallback to server store
            valid_user = am.get_server_session_user(token_str)
            if valid_user:
                cache[th] = {"user": valid_user, "exp": now + 8 * 3600}

        if valid_user:
            st.session_state.user = valid_user
            st.session_state.active_token = token_str
            st.session_state.cookie_synced = True
            return valid_user

    # Never expose tokens in st.query_params - scrub any stray query params
    try:
        for k in ["tp_sid", "session_token", "_auth_sync"]:
            if k in st.query_params:
                del st.query_params[k]
    except Exception:
        pass

    return None

def set_login_session(session_data):
    st.session_state.user = session_data
    token = session_data.get("token")
    st.session_state.active_token = token
    st.session_state.cookie_synced = False
    st.session_state.auth_logged_out = False
    cache = get_session_cache()
    if token:
        cache[am.hash_token(token)] = {"user": session_data, "exp": time.time() + 8 * 3600}

def clear_current_session():
    tok = st.session_state.get("active_token")
    if not tok:
        try:
            tok = controller.get("tp_sid")
        except Exception:
            pass
    if tok:
        am.delete_server_session(tok)
        am.destroy_session(tok)
        cache = get_session_cache()
        th = am.hash_token(tok)
        if th in cache:
            del cache[th]
    try:
        controller.remove("tp_sid", path="/")
    except Exception:
        pass
    for z_key in ["batch_zip_xl_path", "batch_zip_csv_path"]:
        z_p = st.session_state.get(z_key)
        if z_p and os.path.exists(z_p):
            try:
                os.remove(z_p)
            except Exception:
                pass
        st.session_state[z_key] = None
    st.session_state.user = None
    st.session_state.active_token = None
    st.session_state.cookie_id = None
    st.session_state.cookie_synced = False
    st.session_state.pending_totp_user = None
    st.session_state.processed_results = None
    st.session_state.elapsed_time = None
    st.session_state.auth_logged_out = True
    gc.collect()
    try:
        for k in ["tp_sid", "session_token", "_auth_sync"]:
            if k in st.query_params:
                del st.query_params[k]
    except Exception:
        pass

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

def load_user_processed_cache(username):
    try:
        cache_file = os.path.join(OUTPUT_DIR, f"last_results_{username}.json")
        if os.path.exists(cache_file):
            with open(cache_file, "r", encoding="utf-8") as f:
                data = json.load(f)
            items = []
            for item in data.get("items", []):
                p = item.get("cached_path")
                # Do NOT load file bytes into memory. Use read_disk_bytes on demand!
                if (p and os.path.exists(p)) or os.path.exists(os.path.join(OUTPUT_DIR, item.get("filename", ""))):
                    item["bytes"] = None
                    item["csv_bytes"] = None
                    items.append(item)
            if items:
                return items, data.get("elapsed_time", 0.0)
    except Exception:
        pass
    return None, None

def clear_user_processed_cache(username):
    try:
        cache_file = os.path.join(OUTPUT_DIR, f"last_results_{username}.json")
        if os.path.exists(cache_file):
            os.remove(cache_file)
        # Also clean any stale batch zip files for this user
        for fname in os.listdir(OUTPUT_DIR):
            if fname.startswith(f"batch_") and username in fname and fname.endswith(".zip"):
                try:
                    os.remove(os.path.join(OUTPUT_DIR, fname))
                except Exception:
                    pass
    except Exception:
        pass

st.set_page_config(
    page_title="Telecom Hub",
    page_icon="🌐",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Styling (Theme 4: Deep Ocean Teal & Frost - Cloud Terminal / Tech Precision)
st.markdown("""
<style>
    /* Complete True Full-Screen Layout */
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
    }
    .block-container,
    div[data-testid="stMainBlockContainer"],
    div.stMainBlockContainer {
        width: 100% !important;
        max-width: 100% !important;
        padding-top: 1.0rem !important;
        padding-bottom: 2rem !important;
        padding-left: 3.5rem !important;
        padding-right: 2rem !important;
    }
    .stApp {
        background-color: #F0F9FF !important;
    }
    .main-title {
        font-size: 1.85rem;
        font-weight: 700;
        color: #0C4A6E !important;
        margin-bottom: 0.15rem;
    }
    .sub-title {
        font-size: 0.92rem;
        color: #475569 !important;
        margin-bottom: 0.8rem;
    }
    .badge-success {
        background-color: #E0F2FE;
        color: #0369A1;
        padding: 8px 16px;
        border-radius: 6px;
        font-weight: 600;
        display: inline-block;
        margin: 8px 0;
        font-size: 1rem;
    }
    .auto-dl-banner {
        background-color: #E0F2FE;
        border-left: 4px solid #0E7490;
        padding: 12px 18px;
        color: #0C4A6E;
        font-weight: 600;
        border-radius: 4px;
        margin: 12px 0;
        font-size: 1rem;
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
        min-width: 260px !important;
        max-width: 280px !important;
        width: 270px !important;
        margin-left: 0px !important;
        transform: none !important;
        visibility: visible !important;
        display: block !important;
        background-color: #F8FAFC !important;
        border-right: 1.5px solid #E2E8F0 !important;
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
        background: #0E7490 !important;
        color: #FFFFFF !important;
        border: 1.5px solid #0891B2 !important;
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
        background: #0891B2 !important;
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
        color: #0E7490 !important;
        box-shadow: none !important;
        border: none !important;
        cursor: pointer !important;
    }
    section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"] svg {
        fill: #0E7490 !important;
        stroke: #0E7490 !important;
        color: #0E7490 !important;
    }

    /* Big, Bold, Premium Card-style Portal Buttons in Sidebar */
    section[data-testid="stSidebar"] div[role="radiogroup"] {
        display: flex !important;
        flex-direction: column !important;
        gap: 8px !important;
        background: transparent !important;
        border: none !important;
        padding: 0 !important;
        width: 100% !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label {
        display: flex !important;
        align-items: center !important;
        padding: 10px 14px !important;
        background: #FFFFFF !important;
        border: 1.5px solid #CBD5E1 !important;
        border-radius: 8px !important;
        cursor: pointer !important;
        font-weight: 700 !important;
        font-size: 0.90rem !important;
        color: #0F172A !important;
        transition: all 0.15s ease-in-out !important;
        box-shadow: 0 1px 3px rgba(0,0,0,0.03) !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        border-color: #0E7490 !important;
        background: #F0F9FF !important;
        color: #0E7490 !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label[data-checked="true"],
    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
        background: #0E7490 !important;
        border-color: #0891B2 !important;
        color: #FFFFFF !important;
        box-shadow: 0 2px 6px rgba(14, 116, 144, 0.25) !important;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) span,
    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) p {
        color: #FFFFFF !important;
        font-weight: 800 !important;
    }
    
    /* Segmented Pill Navigation Control */
    div[role="radiogroup"] {
        background: #E0F2FE !important;
        border: 1px solid #BAE6FD !important;
        border-radius: 8px !important;
        padding: 3px !important;
        display: inline-flex !important;
        gap: 3px !important;
        margin-bottom: 8px !important;
    }
    div[role="radiogroup"] input[type="radio"] {
        position: absolute !important;
        opacity: 0 !important;
        width: 1px !important;
        height: 1px !important;
        pointer-events: none !important;
    }
    div[role="radiogroup"] > label {
        padding: 6px 16px !important;
        border-radius: 6px !important;
        font-weight: 500 !important;
        font-size: 0.88rem !important;
        color: #475569 !important;
        cursor: pointer !important;
        transition: all 0.15s ease !important;
        margin: 0 !important;
        background: transparent !important;
    }
    div[role="radiogroup"] > label:has(input:focus-visible) {
        outline: 2px solid #0E7490 !important;
        outline-offset: 2px !important;
    }
    div[role="radiogroup"] > label:has(input:checked) {
        background: #FFFFFF !important;
        color: #0C4A6E !important;
        font-weight: 600 !important;
        box-shadow: 0 1px 3px rgba(14, 116, 144, 0.15) !important;
    }

    /* Clean SaaS Card Container Styling */
    [data-testid="stVerticalBlockBorderWrapper"] {
        background: #FFFFFF !important;
        border: 1px solid #BAE6FD !important;
        border-radius: 10px !important;
        box-shadow: 0 1px 4px rgba(12, 74, 110, 0.04) !important;
        padding: 16px 20px !important;
        margin-bottom: 12px !important;
    }

    /* Executive Deck Result Card & Structured KPI Strip */
    .deck-result-card {
        background: #FFFFFF !important;
        border: 1px solid #BAE6FD !important;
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
        border-bottom: 1px solid #E0F2FE !important;
    }
    .deck-name {
        font-size: 1.02rem !important;
        font-weight: 700 !important;
        color: #0C4A6E !important;
        word-break: break-all !important;
    }
    .deck-badge-eff {
        background: #FEF3C7 !important;
        color: #92400E !important;
        border: 1px solid #F59E0B !important;
        padding: 3px 10px !important;
        border-radius: 6px !important;
        font-weight: 700 !important;
        font-size: 0.82rem !important;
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
        background: #F0F9FF !important;
        border: 1px solid #BAE6FD !important;
    }
    .kpi-neutral .kpi-label { color: #475569 !important; }
    .kpi-neutral .kpi-val { color: #0C4A6E !important; }

    .kpi-success {
        background: #F0FDF4 !important;
        border: 1px solid #BBF7D0 !important;
    }
    .kpi-success .kpi-label { color: #166534 !important; }
    .kpi-success .kpi-val { color: #15803D !important; }

    .kpi-danger {
        background: #FEF2F2 !important;
        border: 1px solid #FECACA !important;
    }
    .kpi-danger .kpi-label { color: #991B1B !important; }
    .kpi-danger .kpi-val { color: #DC2626 !important; }

    .kpi-warning {
        background: #FFFBEB !important;
        border: 1px solid #FDE68A !important;
    }
    .kpi-warning .kpi-label { color: #92400E !important; }
    .kpi-warning .kpi-val { color: #B45309 !important; }

    .kpi-subtle {
        background: #F0F9FF !important;
        border: 1px solid #BAE6FD !important;
    }
    .kpi-subtle .kpi-label { color: #475569 !important; }
    .kpi-subtle .kpi-val { color: #0C4A6E !important; }

    /* Subtle Compact Buttons for Top Profile: Logout & Avatar */
    div.st-key-top_logout_btn > button,
    div.st-key-btn_toggle_avatar_picker > button,
    button[key="top_logout_btn"],
    button[key="btn_toggle_avatar_picker"] {
        padding: 1px 8px !important;
        min-height: 22px !important;
        height: 22px !important;
        font-size: 0.68rem !important;
        font-weight: 600 !important;
        line-height: 1 !important;
        border-radius: 6px !important;
        border: 1px solid #CBD5E1 !important;
        background-color: #FFFFFF !important;
        color: #475569 !important;
        box-shadow: 0 1px 2px rgba(0,0,0,0.03) !important;
    }
    div.st-key-top_logout_btn > button:hover,
    button[key="top_logout_btn"]:hover {
        background-color: #FEF2F2 !important;
        border-color: #F87171 !important;
        color: #DC2626 !important;
    }
    div.st-key-btn_toggle_avatar_picker > button:hover,
    button[key="btn_toggle_avatar_picker"]:hover {
        background-color: #F0F9FF !important;
        border-color: #38BDF8 !important;
        color: #0284C7 !important;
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
    .auto-dl-banner, .badge-success, [data-testid="stDataFrame"], .stTabs {
        animation: fadeInUp 0.3s ease-out;
    }
    button[kind="primary"] {
        background-color: #0E7490 !important;
        color: #FFFFFF !important;
        border: 1px solid #0E7490 !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    button[kind="primary"]:hover {
        background-color: #155E75 !important;
        color: #FFFFFF !important;
        transform: translateY(-1.5px) !important;
        box-shadow: 0 4px 12px rgba(14, 116, 144, 0.25) !important;
    }
    button[kind="secondary"] {
        border: 1px solid #7DD3FC !important;
        color: #0C4A6E !important;
        background: #FFFFFF !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    button[kind="secondary"]:hover {
        background-color: #F0F9FF !important;
        border-color: #0E7490 !important;
        color: #083344 !important;
        transform: translateY(-1.5px) !important;
        box-shadow: 0 4px 10px rgba(14, 116, 144, 0.08) !important;
    }
    [data-testid="stFileUploaderDropzone"] {
        transition: transform 0.2s ease, border-color 0.2s ease, box-shadow 0.2s ease !important;
        background: #F0F9FF !important;
        border: 2px dashed #BAE6FD !important;
        border-radius: 8px !important;
    }
    [data-testid="stFileUploaderDropzone"]:hover {
        transform: translateY(-2px) !important;
        border-color: #0E7490 !important;
        box-shadow: 0 6px 14px rgba(14, 116, 144, 0.1) !important;
    }

    /* Responsive Adjustments for Mobile */
    @media (max-width: 768px) {
        .main-title {
            font-size: 1.45rem !important;
        }
        div[role="radiogroup"] {
            width: 100% !important;
            justify-content: center !important;
        }
    }
</style>
""", unsafe_allow_html=True)

# ----------------- AUTHENTICATION CHECK -----------------
st.session_state.user = authenticate_current_session()


if "pending_totp_user" not in st.session_state:
    st.session_state.pending_totp_user = None

if "email_otp_sent_for" not in st.session_state:
    st.session_state.email_otp_sent_for = None

if st.session_state.user is None:
    # Client-side session cookie management
    if st.session_state.get("auth_logged_out"):
        components.html("""
        <script>
        (function() {
            var sec = window.location.protocol === "https:" ? "; Secure" : "";
            try {
                parent.document.cookie = "tp_sid=; path=/" + sec + "; Max-Age=0; SameSite=Lax";
                parent.document.cookie = "kaif_auth_token=; path=/" + sec + "; Max-Age=0; SameSite=Lax";
            } catch(e) {
                document.cookie = "tp_sid=; path=/" + sec + "; Max-Age=0; SameSite=Lax";
                document.cookie = "kaif_auth_token=; path=/" + sec + "; Max-Age=0; SameSite=Lax";
            }
            try {
                parent.sessionStorage.removeItem("tp_sid");
                parent.sessionStorage.removeItem("kaif_auth_token");
            } catch(e) {}
            try {
                if (parent.location.search) {
                    parent.history.replaceState({}, '', parent.location.pathname);
                }
            } catch(e) {}
        })();
        </script>
        """, height=0)
        st.session_state.auth_logged_out = False

    # Render Login Page (Centered Box)
    login_c1, login_c2, login_c3 = st.columns([1, 1.8, 1])
    with login_c2:
        st.markdown("""
        <div style="background: white; padding: 26px 30px; border-radius: 12px; border: 1px solid #BAE6FD; box-shadow: 0 4px 6px -1px rgba(12, 74, 110, 0.06); margin-top: 30px; margin-bottom: 20px;">
            <div style="text-align: center; margin-bottom: 18px;">
                <div style="font-size: 2.3rem;">🔐</div>
                <div style="font-size: 1.55rem; font-weight: 700; color: #0C4A6E; margin-top: 4px;">Rate Standardizer Portal</div>
                <div style="font-size: 0.88rem; color: #475569;">Authorized access with Password + Authy 2FA.</div>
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
                    ok_t, session_data = am.complete_totp_login(pending, totp_input)
                    if ok_t:
                        new_sid = session_data["token"]
                        set_login_session(session_data)
                        st.session_state.pending_totp_user = None
                        st.session_state.auth_logged_out = False
                        st.rerun()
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
    st.stop()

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


def refresh_current_user_role():
    """Live-syncs current user's role/name/avatar from users_db.json on every rerun."""
    cu = st.session_state.get("user")
    if not cu or not isinstance(cu, dict):
        return cu or {}
    uname = (cu.get("username") or "").strip().lower()
    rec = get_fresh_user_record(uname)
    if rec is None:
        if uname != "kaif":
            clear_current_session()
            st.warning("Your account is no longer active. Please log in again.")
            st.stop()
        return cu
    fresh_role = "super_admin" if uname == "kaif" else str(rec.get("role") or "user").strip().lower()
    cu["role"] = fresh_role
    if rec.get("name"):
        cu["name"] = rec["name"]
    if rec.get("avatar"):
        cu["avatar"] = rec["avatar"]
    st.session_state["user"] = cu
    return cu


def clear_all_caches():
    if hasattr(bm, "clear_all_module_caches"):
        bm.clear_all_module_caches()
    elif hasattr(bm, "invalidate_cache"):
        bm.invalidate_cache()
    if hasattr(core_engine, "invalidate_core_caches"):
        core_engine.invalidate_core_caches()
    elif hasattr(core_engine, "invalidate_qc_cache"):
        core_engine.invalidate_qc_cache()
    try:
        st.cache_data.clear()
    except Exception:
        pass
    g = globals()
    if isinstance(g.get("_MASTER_SHEETS_CACHE"), dict):
        g["_MASTER_SHEETS_CACHE"].clear()
    if "_master_dest_cache" in g:
        g["_master_dest_cache"] = None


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


current_user = refresh_current_user_role() or {}
u_name = (current_user.get("username") or "kaif").strip().lower()
user_role = (current_user.get("role") or "user").strip().lower()

# 3-Role Hierarchy: Super Admin (Kaif), Admin, User
is_super_admin, is_admin = role_flags(current_user)
is_user = True
active_member = current_user.get("name", "Kaif")
global_sync_guard()

# Ensure persistent session cookie is saved in browser for F5 reload persistence (run ONCE per login)
active_tok = st.session_state.get("active_token")
if active_tok and not st.session_state.get("cookie_synced"):
    try:
        controller.set("tp_sid", active_tok, max_age=28800, path="/")
    except Exception:
        pass
    components.html(f"""
    <script>
    (function() {{
        var sec = window.location.protocol === "https:" ? "; Secure; SameSite=None" : "; SameSite=Lax";
        var cVal = "tp_sid={active_tok}; path=/; max-age=28800" + sec;
        try {{ parent.document.cookie = cVal; }} catch(e) {{ document.cookie = cVal; }}
        try {{ parent.sessionStorage.setItem("tp_sid", "{active_tok}"); }} catch(e) {{}}
    }})();
    </script>
    """, height=0)
    st.session_state["cookie_synced"] = True

def get_avatar_base64(filename):
    if not filename:
        filename = "avatar_man_glasses.png"
    p = os.path.join(os.path.dirname(__file__), "assets", "avatars", filename)
    if not os.path.exists(p):
        p = os.path.join(os.path.dirname(__file__), "assets", "avatars", "avatar_man_glasses.png")
    if os.path.exists(p):
        try:
            with open(p, "rb") as f:
                return base64.b64encode(f.read()).decode("utf-8")
        except Exception:
            return ""
    return ""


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


def get_cached_template_file(filename_or_key):
    data, _, _ = get_signed_template_file(filename_or_key)
    return data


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
    st.markdown("""
    <div style="padding: 4px 0 8px 0; border-bottom: 1.5px solid #E2E8F0; margin-bottom: 10px;">
        <div style="font-size: 0.68rem; font-weight: 800; text-transform: uppercase; letter-spacing: 0.08em; color: #64748B;">Navigation</div>
        <div style="font-size: 1.05rem; font-weight: 800; color: #0C4A6E;">🌐 Telecom Hub</div>
    </div>
    """, unsafe_allow_html=True)
    
    sidebar_portals = ["🏢 Vendor Portal", "👥 Customer Portal", "⏱️ Billing Portal"]
    if is_super_admin:
        sidebar_portals.append("👑 Super Admin (Accounts)")
        
    if "current_portal_choice" not in st.session_state:
        st.session_state["current_portal_choice"] = "🏢 Vendor Portal"
        
    def sync_from_sidebar():
        st.session_state["current_portal_choice"] = st.session_state["app_active_portal_selector"]
        
    active_portal = st.radio(
        "Select Portal:",
        sidebar_portals,
        index=sidebar_portals.index(st.session_state["current_portal_choice"]) if st.session_state["current_portal_choice"] in sidebar_portals else 0,
        key="app_active_portal_selector",
        label_visibility="collapsed",
        on_change=sync_from_sidebar
    )
    st.session_state["current_portal_choice"] = active_portal
    
    st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)

    # Single unified Standard Formats & Templates menu containing ONLY the 6 official sheets
    # Each download button is keyed by the live file SHA256 so browsers ALWAYS receive the newest file.
    with st.expander("📁 Standard Formats & Templates ▾", expanded=False):
        sample_live, sample_sig, _ = get_signed_template_file("vendor_sample")
        sep_live, sep_sig, _ = get_signed_template_file("separate_codes")
        qc_live, qc_sig, _ = get_signed_template_file("qc_exception")
        cc_b, cc_fn, cc_sig = safe_get_cc_master_bytes()
        cli_b, cli_fn, cli_sig = safe_get_cli_master_bytes()
        cb_live, cb_sig = safe_get_master_excel_bytes()

        if sample_live:
            st.download_button(
                label="📄 Vendor Sample Sheet (.xlsx)",
                data=sample_live,
                file_name="Vendor Sample sheet.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"sb_dl_vendor_sample_{bm.sig_token(sample_sig)}",
                use_container_width=True
            )
        if sep_live:
            st.download_button(
                label="📁 Separate Codes Sheet (.xls)",
                data=sep_live,
                file_name="Separate_codes_sample_ratesheet.xls",
                mime="application/vnd.ms-excel",
                key=f"sb_dl_sep_codes_{bm.sig_token(sep_sig)}",
                use_container_width=True
            )
        if qc_live:
            st.download_button(
                label="📑 QC Exception Vlookup (.xlsx)",
                data=qc_live,
                file_name="QC exception Vlookup.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"sb_dl_qc_blocked_{bm.sig_token(qc_sig)}",
                use_container_width=True
            )
        if cc_b:
            st.download_button(
                label="📊 CC Rates Sheet (.xlsx)",
                data=cc_b,
                file_name=cc_fn,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"sb_dl_cc_master_{bm.sig_token(cc_sig)}",
                use_container_width=True
            )
        if cli_b:
            st.download_button(
                label="📊 CLI Rates Sheet (.xlsx)",
                data=cli_b,
                file_name=cli_fn,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"sb_dl_cli_master_{bm.sig_token(cli_sig)}",
                use_container_width=True
            )
        if cb_live:
            st.download_button(
                label="⏱️ Country Billing (.xlsx)",
                data=cb_live,
                file_name="Country Billing.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"sb_dl_country_billing_{bm.sig_token(cb_sig)}",
                use_container_width=True
            )
        man_sb = bm.read_manifest() if hasattr(bm, "read_manifest") else {}
        if man_sb.get("last_changed_label"):
            st.caption(f"Live sync: **{man_sb['last_changed_label']}** (by `{man_sb.get('updated_by', 'admin')}`)")
    
    st.markdown("---")
    
    # Bottom User Profile Card
    curr_u = (current_user.get("username") or "kaif").strip().lower()
    cur_u_av = (current_user.get("avatar") if isinstance(current_user, dict) else None) or resolve_user_avatar(curr_u)
    cur_av_b64 = get_avatar_base64(cur_u_av)
    role_display = "👑 Super Admin" if is_super_admin else ("🛡️ Admin" if is_admin else "👤 User")
    
    st.markdown(f"""
    <div style="background: #F8FAFC; border: 1.5px solid #E2E8F0; border-radius: 10px; padding: 10px 12px; margin-bottom: 8px;">
        <div style="display: flex; align-items: center; gap: 10px;">
            <img src="data:image/png;base64,{cur_av_b64}" style="width: 38px; height: 38px; border-radius: 8px; border: 1.5px solid #0E7490; object-fit: cover;" />
            <div style="overflow: hidden;">
                <div style="font-weight: 800; font-size: 0.90rem; color: #0F172A; white-space: nowrap; text-overflow: ellipsis; overflow: hidden;">{active_member}</div>
                <div style="font-size: 0.70rem; font-weight: 700; color: #0284C7;">{role_display}</div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    col_sb_act1, col_sb_act2 = st.columns([1, 1])
    with col_sb_act1:
        if st.button("🎨 Avatar", key="sb_btn_toggle_avatar", use_container_width=True, help="Change your profile avatar"):
            st.session_state["show_avatar_picker"] = not st.session_state.get("show_avatar_picker", False)
            st.rerun()
    with col_sb_act2:
        if st.button("🚪 Logout", key="sb_btn_logout", use_container_width=True, help="Logout from portal"):
            clear_current_session()
            components.html("""
            <script>
            setTimeout(function() {
                try { parent.window.location.reload(); } catch(e) { window.location.reload(); }
            }, 150);
            </script>
            <div style="font-family: sans-serif; color: #0E7490; padding: 10px; text-align: center;">Logging out...</div>
            """, height=50)
            st.stop()

    if hasattr(st, "fragment"):
        @st.fragment(run_every="10s")
        def _live_sync_watcher():
            if hasattr(bm, "global_token") and bm.global_token() != st.session_state.get("_seen_sheet_token"):
                st.rerun()

        _live_sync_watcher()

# ----------------- MAIN PORTAL HEADER (Clean, Full-Width, No Badges) -----------------
if active_portal == "👑 Super Admin (Accounts)":
    st.markdown('<div class="main-title">👑 Super Admin Control Panel</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">Master user management: View all IDs & passwords, edit display names, create/delete accounts, and security controls.</div>', unsafe_allow_html=True)
elif active_portal == "👥 Customer Portal":
    st.markdown('<div class="main-title">👥 Customer Rate Sheet Standardizer</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">Standardize customer rate decks against Master A-Z CC & CLI ratesheets with zero data loss.</div>', unsafe_allow_html=True)
elif active_portal == "⏱️ Billing Portal":
    st.markdown('<div class="main-title">⏱️ Billing Portal</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">Auto-apply standard Minimum/Increment billing by Dial Code (LPM) & update Effective Date for changed destinations.</div>', unsafe_allow_html=True)
else:
    st.markdown('<div class="main-title">⚡ Vendor Rate Sheet Standardizer</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">High-speed wholesale rate deck standardization, zero data loss, exact sample formatting.</div>', unsafe_allow_html=True)

# Expandable Profile Avatar Selector
if st.session_state.get("show_avatar_picker", False):
    with st.container():
        st.markdown("""
        <div style="background: #FFFFFF; border: 1.5px solid #BAE6FD; border-radius: 12px; padding: 14px 18px; margin: 10px 0 15px 0; box-shadow: 0 2px 8px rgba(14, 116, 144, 0.08);">
            <div style="display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid #E0F2FE; padding-bottom: 8px; margin-bottom: 8px;">
                <div style="font-weight: 700; color: #0C4A6E; font-size: 0.98rem;">
                    🎨 Choose Your Profile Avatar (21 Curated Options)
                </div>
                <span style="font-size: 0.78rem; color: #0369A1; font-weight: 700; background: #E0F2FE; border: 1px solid #BAE6FD; padding: 4px 12px; border-radius: 14px;">
                    🧕 15 Female / Hijab &nbsp;|&nbsp; 🧔 6 Male
                </span>
            </div>
            <div style="font-size: 0.82rem; color: #475569;">
                Apne pasandida avatar ke niche <b>'Select'</b> click karein:
            </div>
        </div>
        """, unsafe_allow_html=True)
        
        av_tab1, av_tab2, av_tab3 = st.tabs([
            "🧕 Female / Hijab & Girls (15 Avatars)",
            "🧔 Male & Executive / Boys (6 Avatars)",
            "🌟 All 21 Avatars (Single View)"
        ])
        
        with av_tab1:
            female_avatars = [a for a in SAFE_AVAILABLE_AVATARS if a["category"] == "Female & Hijab"]
            chunk_size = 5
            for i in range(0, len(female_avatars), chunk_size):
                chunk = female_avatars[i:i + chunk_size]
                cols = st.columns(len(chunk))
                for idx, av in enumerate(chunk):
                    with cols[idx]:
                        is_active = (av["id"] == cur_u_av)
                        border_col = "#0E7490" if is_active else "#BAE6FD"
                        bg_col = "#E0F2FE" if is_active else "#FFFFFF"
                        b64 = get_avatar_base64(av["id"])
                        badge_html = f"<div style='font-size: 0.65rem; color: #0E7490; font-weight: 700;'>★ Active</div>" if is_active else ""
                        st.markdown(f"""
                        <div style="text-align: center; background: {bg_col}; border: 1.5px solid {border_col}; border-radius: 10px; padding: 8px 4px; margin-bottom: 6px;">
                            <img src="data:image/png;base64,{b64}" style="width: 52px; height: 52px; border-radius: 8px; object-fit: cover;" />
                            <div style="font-size: 0.74rem; font-weight: 600; color: #0C4A6E; margin-top: 4px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="{av['title']}">
                                {av['title']}
                            </div>
                            {badge_html}
                        </div>
                        """, unsafe_allow_html=True)
                        if st.button("Select", key=f"sel_f_av_{av['id']}", use_container_width=True, type="primary" if is_active else "secondary"):
                            ok, msg = save_user_avatar_choice(curr_u, av["id"])
                            if ok:
                                if isinstance(current_user, dict):
                                    current_user["avatar"] = av["id"]
                                if "user" in st.session_state and isinstance(st.session_state.user, dict):
                                    st.session_state.user["avatar"] = av["id"]
                                st.toast(f"✅ Avatar updated to {av['title']}!")
                                st.session_state["show_avatar_picker"] = False
                                st.rerun()

        with av_tab2:
            male_avatars = [a for a in SAFE_AVAILABLE_AVATARS if a["category"] == "Male & Executive"]
            chunk_size = 6
            for i in range(0, len(male_avatars), chunk_size):
                chunk = male_avatars[i:i + chunk_size]
                cols = st.columns(len(chunk))
                for idx, av in enumerate(chunk):
                    with cols[idx]:
                        is_active = (av["id"] == cur_u_av)
                        border_col = "#0E7490" if is_active else "#BAE6FD"
                        bg_col = "#E0F2FE" if is_active else "#FFFFFF"
                        b64 = get_avatar_base64(av["id"])
                        badge_html = f"<div style='font-size: 0.65rem; color: #0E7490; font-weight: 700;'>★ Active</div>" if is_active else ""
                        st.markdown(f"""
                        <div style="text-align: center; background: {bg_col}; border: 1.5px solid {border_col}; border-radius: 10px; padding: 8px 4px; margin-bottom: 6px;">
                            <img src="data:image/png;base64,{b64}" style="width: 52px; height: 52px; border-radius: 8px; object-fit: cover;" />
                            <div style="font-size: 0.74rem; font-weight: 600; color: #0C4A6E; margin-top: 4px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="{av['title']}">
                                {av['title']}
                            </div>
                            {badge_html}
                        </div>
                        """, unsafe_allow_html=True)
                        if st.button("Select", key=f"sel_m_av_{av['id']}", use_container_width=True, type="primary" if is_active else "secondary"):
                            ok, msg = save_user_avatar_choice(curr_u, av["id"])
                            if ok:
                                if isinstance(current_user, dict):
                                    current_user["avatar"] = av["id"]
                                if "user" in st.session_state and isinstance(st.session_state.user, dict):
                                    st.session_state.user["avatar"] = av["id"]
                                st.toast(f"✅ Avatar updated to {av['title']}!")
                                st.session_state["show_avatar_picker"] = False
                                st.rerun()

        with av_tab3:
            st.caption("Showing all 21 avatars together:")
            chunk_size = 7
            for i in range(0, len(SAFE_AVAILABLE_AVATARS), chunk_size):
                chunk = SAFE_AVAILABLE_AVATARS[i:i + chunk_size]
                cols = st.columns(len(chunk))
                for idx, av in enumerate(chunk):
                    with cols[idx]:
                        is_active = (av["id"] == cur_u_av)
                        border_col = "#0E7490" if is_active else "#BAE6FD"
                        bg_col = "#E0F2FE" if is_active else "#FFFFFF"
                        b64 = get_avatar_base64(av["id"])
                        st.markdown(f"""
                        <div style="text-align: center; background: {bg_col}; border: 1.5px solid {border_col}; border-radius: 10px; padding: 6px 2px; margin-bottom: 6px;">
                            <img src="data:image/png;base64,{b64}" style="width: 48px; height: 48px; border-radius: 8px; object-fit: cover;" />
                            <div style="font-size: 0.70rem; font-weight: 600; color: #0C4A6E; margin-top: 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="{av['title']}">
                                {av['title']}
                            </div>
                        </div>
                        """, unsafe_allow_html=True)
                        if st.button("Select", key=f"sel_all_av_{av['id']}", use_container_width=True, type="primary" if is_active else "secondary"):
                            ok, msg = save_user_avatar_choice(curr_u, av["id"])
                            if ok:
                                if isinstance(current_user, dict):
                                    current_user["avatar"] = av["id"]
                                if "user" in st.session_state and isinstance(st.session_state.user, dict):
                                    st.session_state.user["avatar"] = av["id"]
                                st.toast(f"✅ Avatar updated to {av['title']}!")
                                st.session_state["show_avatar_picker"] = False
                                st.rerun()

        col_cls1, col_cls2 = st.columns([4, 1])
        with col_cls2:
            if st.button("✖ Close Selector", key="btn_close_av_picker", use_container_width=True):
                st.session_state["show_avatar_picker"] = False
                st.rerun()

def get_historical_file_bytes(filename):
    if not filename:
        return None
    p = os.path.join(OUTPUT_DIR, filename)
    if os.path.exists(p):
        try:
            with open(p, "rb") as f:
                return f.read()
        except Exception:
            pass
    dl_p = os.path.join(os.path.expanduser("~"), "Downloads", filename)
    if os.path.exists(dl_p):
        try:
            with open(dl_p, "rb") as f:
                return f.read()
        except Exception:
            pass
    return None

def get_historical_csv_bytes(filename, excel_bytes=None):
    if not filename:
        return None, ""
    base = filename.rsplit(".", 1)[0]
    csv_fname = base + ".csv"
    p_csv = os.path.join(OUTPUT_DIR, csv_fname)
    if os.path.exists(p_csv):
        try:
            with open(p_csv, "rb") as f:
                return f.read(), csv_fname
        except Exception:
            pass
    dl_csv = os.path.join(os.path.expanduser("~"), "Downloads", csv_fname)
    if os.path.exists(dl_csv):
        try:
            with open(dl_csv, "rb") as f:
                return f.read(), csv_fname
        except Exception:
            pass
    if excel_bytes:
        try:
            df = pd.read_excel(io.BytesIO(excel_bytes), engine="openpyxl")
            buf = io.StringIO()
            df.to_csv(buf, index=False)
            return buf.getvalue().encode("utf-8"), csv_fname
        except Exception:
            pass
    return None, csv_fname


def render_activity_history_tab(prefix="vend"):
    st.subheader("📜 User Processing History & Download Center")
    st.caption("Complete tracking of every rate sheet standardized by all team members with 1-click Excel and CSV downloads.")
    
    history = am.get_processing_history()
    if not history:
        st.info("ℹ️ No rate sheets processed yet. As users process files, complete activity records will appear here in real time.")
        return

    def extract_entry_date(ts):
        if not ts:
            return None
        try:
            s = str(ts).strip()[:10]
            return datetime.datetime.strptime(s, "%Y-%m-%d").date()
        except Exception:
            return None

    now_ist = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
    today = now_ist.date()
    all_dates = [extract_entry_date(h.get("timestamp")) for h in history]
    valid_dates = [d for d in all_dates if d is not None]
    min_available_date = min(valid_dates) if valid_dates else today

    cutoff_7d = today - datetime.timedelta(days=7)
    sheets_7d = [h for h in history if extract_entry_date(h.get("timestamp")) and extract_entry_date(h.get("timestamp")) >= cutoff_7d]
    total_sheets = len(sheets_7d)
    arhama_total = sum(1 for h in sheets_7d if "arhama" in (str(h.get("username", "")) + str(h.get("user_name", "")) + str(h.get("output_filename", ""))).lower())
    kaif_total = sum(1 for h in sheets_7d if "kaif" in (str(h.get("username", "")) + str(h.get("user_name", "")) + str(h.get("output_filename", ""))).lower())
    aliba_total = sum(1 for h in sheets_7d if "aliba" in (str(h.get("username", "")) + str(h.get("user_name", "")) + str(h.get("output_filename", ""))).lower())

    m1, m2, m3, m4, m5 = st.columns([1.5, 1.2, 1.2, 1.2, 1])
    m1.metric("📁 Rolling 7-Day Sheets", f"{total_sheets:,}")
    m2.metric("👩 Arhama", f"{arhama_total}")
    m3.metric("👨 Kaif", f"{kaif_total}")
    m4.metric("👩 Aliba", f"{aliba_total}")
    with m5:
        st.write("")
        if st.button("🗑️ Clear Log", key=f"{prefix}_clear_hist_btn", use_container_width=True):
            am.clear_processing_history()
            st.success("Activity log cleared!")
            time.sleep(0.8)
            st.rerun()

    st.info("🕒 **Strict 7-Day Auto-Retention Active:** All rate sheets and audit records are saved for exactly 7 days (168 hours) from upload, after which they are automatically deleted.")
    st.divider()

    # Date Filter Mode Selector
    st.markdown("**📅 Filter History by Date:**")
    date_filter_mode = st.radio(
        "Choose Date View:",
        ["⚡ Last 7 Days (Default)", "🌐 All Time", "📆 Date Range"],
        horizontal=True,
        key=f"{prefix}_hist_date_filter_mode"
    )

    sel_start_date = None
    sel_end_date = None

    if date_filter_mode == "⚡ Last 7 Days (Default)":
        sel_start_date = today - datetime.timedelta(days=7)
        sel_end_date = today

    elif date_filter_mode == "📆 Date Range":
        col_dr1, col_dr2 = st.columns(2)
        with col_dr1:
            from_d = st.date_input("From Date:", value=(min_available_date if min_available_date else (today - datetime.timedelta(days=7))), key=f"{prefix}_hist_from_date_input")
        with col_dr2:
            to_d = st.date_input("To Date:", value=today, key=f"{prefix}_hist_to_date_input")
        sel_start_date = min(from_d, to_d)
        sel_end_date = max(from_d, to_d)

    elif date_filter_mode == "🌐 All Time":
        sel_start_date = None
        sel_end_date = None

    # Secondary Filters: User and Keyword Search
    fc1, fc2 = st.columns([1.5, 2.5])
    with fc1:
        user_options = ["All Users", "Arhama", "Kaif", "Aliba"]
        selected_user = st.selectbox("Filter by User:", user_options, key=f"{prefix}_audit_filter_user")
    with fc2:
        filter_kw = st.text_input("Search by Vendor or File Name:", key=f"{prefix}_audit_search_kw", placeholder="Type vendor or filename to search...")

    # Filtering logic
    filtered = []
    for entry in history:
        e_date = extract_entry_date(entry.get("timestamp"))
        
        if sel_start_date and sel_end_date:
            if not e_date or not (sel_start_date <= e_date <= sel_end_date):
                continue
        
        if selected_user != "All Users":
            u_match = (str(entry.get("user_name", "")) + " " + str(entry.get("username", ""))).lower()
            f_match = str(entry.get("output_filename", "")).lower()
            sel_low = selected_user.lower()
            if sel_low not in u_match and sel_low not in f_match:
                continue
        
        if filter_kw:
            kw_low = filter_kw.strip().lower()
            v_name = str(entry.get("vendor_name", "")).lower()
            out_f = str(entry.get("output_filename", "")).lower()
            u_f = (str(entry.get("user_name", "")) + " " + str(entry.get("username", ""))).lower()
            if kw_low not in v_name and kw_low not in out_f and kw_low not in u_f:
                continue
                
        filtered.append(entry)

    st.markdown(f"**Showing {len(filtered)} Rate Sheet(s) Matching Filter:**")

    if not filtered:
        st.warning("⚠️ No processing records found for the selected date / filter criteria.")
    else:
        # 1-Click Instant Sheet Download
        st.markdown("#### ⚡ 1-Click Instant Sheet Download")
        sheet_options = [h["output_filename"] for h in filtered if h.get("output_filename")]
        if sheet_options:
            sel_sheet = st.selectbox("Select any Rate Sheet to download immediately:", sheet_options, key=f"{prefix}_admin_quick_dl_select")
            if sel_sheet:
                xl_bytes = get_historical_file_bytes(sel_sheet)
                csv_b, csv_fn = get_historical_csv_bytes(sel_sheet, xl_bytes)
                
                c_dl1, c_dl2 = st.columns(2)
                with c_dl1:
                    if xl_bytes:
                        st.download_button(
                            label=f"📊 Download Excel (.xlsx)",
                            data=xl_bytes,
                            file_name=sel_sheet,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"{prefix}_admin_hist_quick_dl_xl_{sel_sheet}",
                            type="primary",
                            use_container_width=True
                        )
                    else:
                        st.button(f"Excel File Not in Cache", disabled=True, use_container_width=True, key=f"{prefix}_btn_no_xl_{sel_sheet}")
                with c_dl2:
                    if csv_b:
                        st.download_button(
                            label=f"📄 Download CSV (.csv)",
                            data=csv_b,
                            file_name=csv_fn,
                            mime="text/csv",
                            key=f"{prefix}_admin_hist_quick_dl_csv_{sel_sheet}",
                            use_container_width=True
                        )
                    else:
                        st.button(f"CSV Not in Cache", disabled=True, use_container_width=True, key=f"{prefix}_btn_no_csv_{sel_sheet}")

        st.markdown("---")
        st.markdown("#### 📜 Complete Activity & History Table")

        table_rows = []
        for entry in filtered:
            u_disp = entry.get("user_name") or entry.get("username") or "Unknown"
            ts = str(entry.get("timestamp", ""))
            elapsed = entry.get("elapsed_sec", 0)

            time_disp = ""
            if entry.get("time_range"):
                time_disp = entry.get("time_range")
            elif entry.get("start_time") and entry.get("end_time"):
                time_disp = f"{entry.get('start_time')} - {entry.get('end_time')} ({elapsed}s)"
            elif len(ts) >= 19:
                try:
                    end_dt = datetime.datetime.strptime(ts[:19], "%Y-%m-%d %H:%M:%S")
                    start_dt = end_dt - datetime.timedelta(seconds=float(elapsed))
                    time_disp = f"{start_dt.strftime('%H:%M:%S')} - {end_dt.strftime('%H:%M:%S')} ({elapsed}s)"
                except Exception:
                    time_disp = ts[11:19]
            else:
                time_disp = ts

            clean_fn = re.sub(r'\bupdated\b', 'Updated', str(entry.get("output_filename", "")), flags=re.IGNORECASE)
            table_rows.append({
                "Date": ts[:10] if len(ts) >= 10 else "",
                "Time (Kitne Baje Se Kitne Baje Tak)": time_disp,
                "User Name": u_disp,
                "Vendor / Trunk Name": entry.get("vendor_name"),
                "Standardized File": clean_fn,
                "Clean Rows": f"{entry.get('clean_rows', 0):,}",
                "Blocked Codes": f"{entry.get('qc_excluded', 0):,}",
                "Duration": f"{elapsed}s"
            })
        
        df_audit = pd.DataFrame(table_rows)
        st.dataframe(df_audit, use_container_width=True, hide_index=True)

        csv_data = df_audit.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📥 Download This History (CSV)",
            data=csv_data,
            file_name=f"audit_history_{today.strftime('%Y%m%d')}.csv",
            mime="text/csv",
            key=f"{prefix}_btn_download_audit_csv"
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


def sync_to_github(paths, message):
    """Pushes all changed template & derived files in ONE atomic GitHub commit."""
    token = _get_secret("GITHUB_TOKEN")
    if not token:
        return {"status": "missing_token", "detail": "GITHUB_TOKEN not found in st.secrets or environment."}
    repo = _get_secret("GITHUB_REPO", "KAIF431/telecom-rate-portal")
    branch = _get_secret("GITHUB_BRANCH", "main")
    base = f"https://api.github.com/repos/{repo}"
    root = os.path.dirname(os.path.abspath(__file__))
    try:
        for attempt in (1, 2):
            ref = _gh_api("GET", f"{base}/git/ref/heads/{branch}", token)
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
                _gh_api("PATCH", f"{base}/git/refs/heads/{branch}", token, {"sha": commit["sha"]})
                return {"status": "ok", "detail": f"Committed {len(entries)} file(s) to {repo}@{branch} ({commit['sha'][:7]})."}
            except RuntimeError:
                if attempt == 2:
                    raise
    except Exception as ex:
        return {"status": "failed", "detail": str(ex).replace(token, "***")}
    return {"status": "failed", "detail": "Unknown GitHub sync error."}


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


def render_persistence_health():
    if not github_configured():
        st.warning("⚠️ Cloud Persistence Warning: `GITHUB_TOKEN` is not configured in Streamlit Secrets. Live replacements work across all users immediately, but won't persist across container restarts.")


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
    """Unified Admin Sheet Manager: Download & Live-Replace official system sheets cleanly."""
    st.subheader(title_text or "👑 Master Sheets & Templates Manager")
    st.caption(
        caption_text or
        "Billing across ALL portals (Vendor, Customer & Billing Portal) reads strictly from **Country Billing.xlsx**. "
        "Any replacement made by an Admin/Super Admin applies live to every logged-in user & portal immediately."
    )
    render_persistence_health()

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
            "title": "⏱️ Country Billing (Master Billing)",
            "filename": "Country Billing.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "desc": f"Single billing source across all portals (Dial Code LPM). Active codes: {cb_rows_count:,}",
            "bg": "#F0FDF4", "bd": "#86EFAC", "fg": "#166534",
        },
        {
            "id": "qc_exception",
            "title": "📑 QC Exception Vlookup",
            "filename": "QC exception Vlookup.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "desc": f"Blocked Satellite/Freephone/High-Risk codes filtered automatically. Active codes: {qc_count:,}",
            "bg": "#FEF2F2", "bd": "#FCA5A5", "fg": "#991B1B",
        },
        {
            "id": "cc_rates",
            "title": "📊 CC Rates Sheet",
            "filename": "CC_Rates_Sheet_2026_02_01.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "desc": "Master A-Z Call Center (CC) deck for Customer Portal & New Deck Generator.",
            "bg": "#F0F9FF", "bd": "#BAE6FD", "fg": "#0C4A6E",
        },
        {
            "id": "cli_rates",
            "title": "📊 CLI Rates Sheet",
            "filename": "CLI_Rate_sheet_2026_02_01.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "desc": "Master A-Z CLI / Conversational deck for Customer Portal & New Deck Generator.",
            "bg": "#F0F9FF", "bd": "#BAE6FD", "fg": "#0C4A6E",
        },
        {
            "id": "vendor_sample",
            "title": "📄 Vendor Sample Sheet",
            "filename": "Vendor Sample sheet.xlsx",
            "types": ["xlsx"],
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "desc": "Standard Vendor output format reference template.",
            "bg": "#F8FAFC", "bd": "#CBD5E1", "fg": "#1E293B",
        },
        {
            "id": "separate_codes",
            "title": "📁 Separate Codes Sheet",
            "filename": "Separate_codes_sample_ratesheet.xls",
            "types": ["xls"],
            "mime": "application/vnd.ms-excel",
            "desc": "Separate-codes reference rate sheet template (.xls).",
            "bg": "#F8FAFC", "bd": "#CBD5E1", "fg": "#1E293B",
        },
    ]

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
            meta_txt = st.session_state.get(f"meta_{sid}", "")

            with cols_pair[col_offset]:
                st.markdown(f"""
                <div style="background: {cfg['bg']}; border: 1.5px solid {cfg['bd']}; border-radius: 10px; padding: 14px 16px; margin-bottom: 10px;">
                    <div style="font-weight: 800; color: {cfg['fg']}; font-size: 0.98rem;">{cfg['title']}</div>
                    <div style="color: #334155; font-size: 0.80rem; margin: 4px 0;">File: <code>{cfg['filename']}</code> ({len(cur_bytes)/1024 if cur_bytes else 0:.1f} KB) • ver <code>{sig_short}</code>{meta_txt}</div>
                    <div style="color: #475569; font-size: 0.76rem;">{cfg['desc']}</div>
                </div>
                """, unsafe_allow_html=True)

                if cur_bytes:
                    st.download_button(
                        label=f"📥 Download {cfg['filename']}",
                        data=cur_bytes,
                        file_name=cfg["filename"],
                        mime=cfg["mime"],
                        key=f"mgr_dl_{section_key}_{sid}_{sig_short}",
                        use_container_width=True
                    )

                up_f = st.file_uploader(
                    f"Replace {cfg['filename']}:",
                    type=cfg["types"],
                    key=f"mgr_up_{section_key}_{sid}_{st.session_state[ver_key]}"
                )
                if up_f is not None:
                    if st.button(f"⚡ Save & Apply {cfg['title']}", type="primary", key=f"mgr_btn_{section_key}_{sid}_{st.session_state[ver_key]}", use_container_width=True):
                        with st.spinner(f"Validating & publishing {cfg['filename']} globally..."):
                            res = replace_official_sheet(sid, up_f.getvalue(), up_f.name, u_name)
                        if res["ok"]:
                            now_s = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).strftime("%d-%b %H:%M")
                            info = res.get("info") or {}
                            extra = ""
                            if info.get("rules_count"):
                                extra = f" — {info['rules_count']:,} billing rules (sheet '{info.get('sheet')}', header row {info.get('header_row')})"
                            elif info.get("destinations_count"):
                                extra = f" — {info['destinations_count']:,} destinations indexed"
                            st.session_state["sheet_mgr_notice"] = (
                                f"✅ **{cfg['title']}** replaced & synced live for ALL users! (`{up_f.name}`{extra})"
                            )
                            st.session_state["sheet_mgr_gh_status"] = res.get("github")
                            st.session_state[f"meta_{sid}"] = f" • Updated by `{u_name}` ({now_s})"
                            st.session_state[ver_key] += 1
                            st.rerun()
                        else:
                            st.error(f"❌ Not replaced: {res.get('error', 'Unknown error')}")
        st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)

def render_billing_rules_tab():
    render_all_templates_manager(
        section_key="vendor_admin",
        allowed_ids=["country_billing", "qc_exception", "vendor_sample", "separate_codes"],
        title_text="🏢 Vendor Admin Controls: Country Billing & Templates",
        caption_text="Replace Country Billing.xlsx (billing source for all portals), QC Exception Vlookup, Vendor Sample Sheet, or Separate Codes Sheet."
    )

def render_customer_master_az_tab():
    render_all_templates_manager(
        section_key="cust_admin",
        allowed_ids=["cc_rates", "cli_rates"],
        title_text="👥 Customer Admin Controls: Master CC & CLI Ratesheets",
        caption_text="Download or replace Master A-Z CC and CLI ratesheets for Customer Portal & New Deck Generator."
    )

def render_super_admin_accounts_tabs():
    sa_tab1, sa_tab_edit, sa_tab2, sa_tab_del, sa_tab3, sa_tab4, sa_tab_sheets, sa_tab_email = st.tabs([
        "👥 All Users (IDs & Passwords)",
        "✏️ Edit User Names & Roles",
        "➕ Create New User",
        "🗑️ Delete User",
        "🔑 Reset Passwords",
        "🔔 Pending Reset Requests",
        "📁 Replace Master Sheets",
        "📧 Auto-Email Dispatcher (Setup)"
    ])
    
    with sa_tab1:
        st.subheader("👥 Registered Users Master Table")
        st.caption(f"🔑 **Shared Master Authy Key:** `{am.get_master_totp_secret()}` (All accounts authenticate using this key on Admin's device)")
        all_u = am.get_all_users()
        u_data = []
        for uk, uv in all_u.items():
            u_data.append({
                "Username": uk,
                "Name": uv.get("name"),
                "Password": uv.get("password"),
                "Role": uv.get("role", "user").upper(),
                "Avatar": uv.get("avatar", ""),
                "Authy Key": uv.get("totp_secret", am.get_master_totp_secret()),
                "Created At": uv.get("created_at")
            })
        st.dataframe(pd.DataFrame(u_data), use_container_width=True, hide_index=True)
        
        act_otp = getattr(am, 'get_last_active_otp', lambda: None)()
        if act_otp:
            st.info(f"📧 **Latest Active Email OTP:** Code: `{act_otp['otp']}` for User: `{act_otp['username']}` (Sent to: {act_otp['target_email']})")

        deletable_u = [u for u in all_u.keys() if u.lower() != "kaif"]
        if deletable_u:
            st.divider()
            st.markdown("**🗑️ Quick User Delete:**")
            q_del_c1, q_del_c2 = st.columns([3, 1])
            with q_del_c1:
                q_sel = st.selectbox("Select user account to delete:", deletable_u, key="sa_quick_del_user_sel")
            with q_del_c2:
                st.write("")
                if st.button("🗑️ Delete This User", type="secondary", use_container_width=True, key=f"sa_btn_quick_del_{q_sel}"):
                    ok_qd, msg_qd = am.delete_user(q_sel)
                    if ok_qd:
                        st.success(msg_qd)
                        time.sleep(1)
                        st.rerun()
                    else:
                        st.error(msg_qd)

    with sa_tab_edit:
        st.subheader("✏️ Edit User Display Name & Avatar")
        st.caption("Change the full name and assign profile avatar for Admin (yourself) or any user. Changes reflect immediately across the portal.")
        all_users_dict = am.get_all_users()
        selected_edit_u = st.selectbox("Select User Account to Edit:", list(all_users_dict.keys()), key="sa_edit_u_select")
        u_info = all_users_dict[selected_edit_u]
        
        cur_u_av = u_info.get("avatar") or resolve_user_avatar(selected_edit_u)
        cur_av_b64 = get_avatar_base64(cur_u_av)
        
        e_col1, e_col2 = st.columns([1, 4])
        with e_col1:
            st.markdown(f"""
            <div style="text-align: center; padding: 10px; background: #F0F9FF; border: 1.5px solid #BAE6FD; border-radius: 10px;">
                <img src="data:image/png;base64,{cur_av_b64}" style="width: 55px; height: 55px; border-radius: 8px; object-fit: cover; border: 1px solid #0E7490;" />
                <div style="font-size: 0.70rem; color: #0C4A6E; font-weight: 600; margin-top: 4px;">Current Avatar</div>
            </div>
            """, unsafe_allow_html=True)
        with e_col2:
            st.info(f"**Username:** `{selected_edit_u}` | **Current Full Name:** `{u_info.get('name')}` | **Role:** `{u_info.get('role', 'user').upper()}`")
        
        ed_c1, ed_c2 = st.columns(2)
        with ed_c1:
            new_name_val = st.text_input("New Full Name / Display Name:", value=u_info.get("name", ""), key=f"sa_input_edit_name_{selected_edit_u}")
        with ed_c2:
            role_options = ["user", "admin", "super_admin"]
            role_labels = {"super_admin": "👑 Super Admin", "admin": "🛡️ Admin", "user": "👤 User"}
            current_r = u_info.get("role", "user")
            r_idx = role_options.index(current_r) if current_r in role_options else 0
            new_role_val = st.selectbox("Assign Role:", role_options, index=r_idx, format_func=lambda x: role_labels.get(x, x), key=f"sa_sel_edit_role_{selected_edit_u}")
        
        av_opts = [a["id"] for a in SAFE_AVAILABLE_AVATARS]
        av_dict = {a["id"]: f"{a['title']} ({a['category']})" for a in SAFE_AVAILABLE_AVATARS}
        cur_idx = av_opts.index(cur_u_av) if cur_u_av in av_opts else 0
        new_av_val = st.selectbox("Assign Profile Avatar:", av_opts, index=cur_idx, format_func=lambda x: av_dict.get(x, x), key=f"sa_sel_edit_av_{selected_edit_u}")
        
        if st.button("💾 Save Updated User Details", type="primary", use_container_width=True, key=f"sa_btn_save_name_{selected_edit_u}"):
            if new_name_val and new_name_val.strip():
                ok_n, msg_n = am.update_user_name(selected_edit_u, new_name_val.strip())
                ok_a, msg_a = save_user_avatar_choice(selected_edit_u, new_av_val)
                if hasattr(am, "update_user_role"):
                    am.update_user_role(selected_edit_u, new_role_val)
                if ok_n and ok_a:
                    if selected_edit_u == current_user.get("username"):
                        current_user["name"] = new_name_val.strip()
                        current_user["avatar"] = new_av_val
                        current_user["role"] = new_role_val
                        if "user" in st.session_state and isinstance(st.session_state.user, dict):
                            st.session_state.user["name"] = new_name_val.strip()
                            st.session_state.user["avatar"] = new_av_val
                            st.session_state.user["role"] = new_role_val
                    st.success(f"Details updated successfully for '{selected_edit_u}'!")
                    time.sleep(1)
                    st.rerun()
                else:
                    st.error(msg_n or msg_a)
            else:
                st.warning("Name cannot be empty.")

    with sa_tab2:
        st.subheader("➕ Create New User")
        st.caption(f"ℹ️ New user account will automatically use Admin's Master Authy 2FA (`{am.get_master_totp_secret()}`).")
        with st.form("sa_create_user_form", clear_on_submit=False):
            cu_col1, cu_col2 = st.columns(2)
            with cu_col1:
                nu_uname = st.text_input("Username", key="sa_nu_uname", placeholder="e.g. newuser")
                nu_name = st.text_input("Full Name", key="sa_nu_name", placeholder="e.g. User Name")
            with cu_col2:
                nu_pw = st.text_input("Password (Set Directly)", key="sa_nu_pw", placeholder="e.g. User@123")
                nu_role = st.selectbox("Role", ["user", "admin", "super_admin"], format_func=lambda x: {"super_admin": "👑 Super Admin", "admin": "🛡️ Admin", "user": "👤 User"}.get(x, x), key="sa_nu_role")
            nu_email = st.text_input("Email (Optional)", key="sa_nu_email")
            
            av_opts = [a["id"] for a in SAFE_AVAILABLE_AVATARS]
            av_dict = {a["id"]: f"{a['title']} ({a['category']})" for a in SAFE_AVAILABLE_AVATARS}
            nu_avatar = st.selectbox("Initial Profile Avatar:", av_opts, format_func=lambda x: av_dict.get(x, x), key="sa_nu_avatar")
            
            submitted = st.form_submit_button("🚀 Create User Account Now", type="primary", use_container_width=True)
            if submitted:
                clean_u = (nu_uname or "").strip().lower()
                clean_p = (nu_pw or "").strip()
                clean_n = (nu_name or "").strip()
                if clean_u and clean_p:
                    ok_cu, msg_cu = am.create_user(clean_u, clean_n, clean_p, nu_role, nu_email.strip())
                    if ok_cu:
                        save_user_avatar_choice(clean_u, nu_avatar)
                        st.success(f"✅ User '{clean_u}' created successfully with role '{nu_role}'!")
                        time.sleep(1)
                        st.rerun()
                    else:
                        st.error(msg_cu)
                else:
                    st.warning("⚠️ Both Username and Password are required.")

    with sa_tab_del:
        st.subheader("🗑️ Delete User Account")
        st.caption("Permanently delete a registered user account. The Master Admin account ('kaif') is protected and cannot be deleted.")
        all_u_del = am.get_all_users()
        deletable_users = [u for u in all_u_del.keys() if u.lower() != "kaif"]
        if not deletable_users:
            st.info("ℹ️ No other user accounts available to delete. Only Master Admin ('kaif') exists.")
        else:
            del_c1, del_c2 = st.columns([2, 1])
            with del_c1:
                sel_del_u = st.selectbox("Select User Account to Delete:", deletable_users, key="sa_sel_del_user")
                target_info = all_u_del[sel_del_u]
                st.warning(f"⚠️ **Confirm Deletion:** You are about to permanently delete **{sel_del_u}** (Name: `{target_info.get('name')}`, Role: `{target_info.get('role', 'user').upper()}`). This cannot be undone.")
            with del_c2:
                st.write("")
                st.write("")
                if st.button(f"🗑️ Delete User '{sel_del_u}'", type="secondary", use_container_width=True, key=f"sa_btn_exec_del_{sel_del_u}"):
                    ok_del, msg_del = am.delete_user(sel_del_u)
                    if ok_del:
                        st.success(msg_del)
                        time.sleep(1)
                        st.rerun()
                    else:
                        st.error(msg_del)

    with sa_tab3:
        st.subheader("🔑 Reset Any User's Password")
        all_u = am.get_all_users()
        sel_u = st.selectbox("Select User Account:", list(all_u.keys()), key="sa_sel_reset_u")
        st.info(f"Selected: **{sel_u}** | Current Password: `{all_u[sel_u].get('password', '')}` | Authy Key: `{all_u[sel_u].get('totp_secret', am.get_master_totp_secret())}`")
        new_pw_main = st.text_input("Enter New Password to Set:", key=f"sa_new_pw_input_{sel_u}")
        if st.button("💾 Save New Password", type="primary", use_container_width=True, key=f"sa_btn_save_pw_{sel_u}"):
            if new_pw_main:
                ok_up, msg_up = am.update_password(sel_u, new_pw_main)
                if ok_up:
                    st.success(msg_up)
                    time.sleep(1)
                    st.rerun()
                else:
                    st.error(msg_up)
            else:
                st.warning("Password cannot be blank.")

    with sa_tab4:
        st.subheader("🔔 Password Reset Requests from Users")
        p_reqs = am.get_pending_reset_requests()
        if not p_reqs:
            st.success("✅ No pending reset requests. Everything is up to date!")
        else:
            for rq in p_reqs:
                st.markdown(f"""
                <div style="background: #FFFBEB; border-left: 4px solid #F59E0B; padding: 12px 16px; border-radius: 6px; margin-bottom: 12px;">
                    <b>User:</b> {rq['username']} ({rq['name']})<br>
                    <b>Current Password:</b> <code>{rq.get('current_password', '')}</code><br>
                    <b>Note:</b> {rq.get('note', 'No note')}<br>
                    <small style="color: #78350F;">Requested: {rq.get('requested_at', '')}</small>
                </div>
                """, unsafe_allow_html=True)
                new_pw_for_rq = st.text_input(f"New Password for {rq['username']}:", key=f"sa_rq_pw_{rq['username']}")
                rq_c1, rq_c2 = st.columns(2)
                if rq_c1.button(f"Update Password for {rq['username']}", key=f"sa_btn_set_{rq['username']}", type="primary", use_container_width=True):
                    if new_pw_for_rq:
                        am.update_password(rq['username'], new_pw_for_rq)
                        st.success(f"Password updated for {rq['username']}!")
                        time.sleep(1)
                        st.rerun()
                    else:
                        st.warning("Please enter a new password.")
                if rq_c2.button(f"Dismiss Request", key=f"sa_btn_dism_{rq['username']}", use_container_width=True):
                    am.dismiss_reset_request(rq['username'])
                    st.rerun()
                st.divider()

    with sa_tab_sheets:
        render_all_templates_manager("super_admin")

    with sa_tab_email:
        st.subheader("📧 Automated Rate Sheet Email Dispatcher")
        st.caption("Configure automated email dispatch so that every standardized rate sheet is instantly emailed upon successful processing.")
        
        st.markdown("""
        <div style="background: #FFFBEB; border: 1.5px solid #FDE68A; border-radius: 10px; padding: 12px 16px; margin-bottom: 14px;">
            <div style="font-weight: 700; color: #92400E; font-size: 0.88rem;">🟡 Status: Upper Setup UI Active (Backend Auto-Email Hook in Next Phase)</div>
            <div style="font-size: 0.78rem; color: #78350F; margin-top: 3px;">
                Jab bhi Kaif, Arhama ya Aliba koi bhi rate sheet successfully process karenge, system automated email ke sath finalized Excel file attach karke notification bhej dega. Local history save karne ka magajmari khatam!
            </div>
        </div>
        """, unsafe_allow_html=True)
        
        with st.container(border=True):
            st.markdown("**⚙️ Email Dispatcher Configuration:**")
            em_c1, em_c2 = st.columns(2)
            with em_c1:
                st.text_input("SMTP Server Host:", value="smtp.gmail.com", disabled=True, key="sa_em_smtp_host")
                st.text_input("Sender Email Address:", value="kaifofficial4@gmail.com", key="sa_em_sender")
                st.checkbox("Auto-attach processed Excel file (.xlsx)", value=True, key="sa_em_attach_xlsx")
            with em_c2:
                st.text_input("SMTP Port:", value="587 (TLS)", disabled=True, key="sa_em_smtp_port")
                st.text_input("Default Notification Recipient(s):", value="kaifofficial4@gmail.com", help="Separate multiple emails with commas", key="sa_em_recipients")
                st.checkbox("Send instant alert upon processing errors / mismatches", value=True, key="sa_em_alert_err")
                
            st.info("💡 **Kaif's Workflow:** Processed rate sheets will dispatch directly to your inbox automatically.")
            if st.button("💾 Save Email Dispatcher Settings", type="primary", key="sa_btn_save_email_cfg"):
                st.success("✅ Email Dispatcher settings recorded! SMTP pipeline will activate on schedule.")


# ==============================================================================
# 👥 CUSTOMER RATE DECK STANDARDIZER ENGINE
# ==============================================================================

MASTER_TRUNK_ENTITIES = [
    {"code": "MCM", "name": "🏛️ My Country Mobile (MCM)"},
    {"code": "ACE", "name": "🏛️ Ace Peak Investment (ACE)"},
    {"code": "TECH", "name": "🏛️ Techknowledge Open Systems (TECH)"},
    {"code": "TWICH", "name": "🏛️ Twiching General Trading (TWICH)"},
    {"code": "SOFT", "name": "🏛️ Softtop Limited (SOFT)"},
    {"code": "LETS", "name": "🏛️ Lets Dial SG (LETS)"},
    {"code": "AJX", "name": "🏛️ Ajoxi Limited (AJX)"},
    {"code": "MERA", "name": "🏛️ MeraTalk LLC (MERA)"},
    {"code": "TEL", "name": "🏛️ Teloz Limited (TEL)"},
    {"code": "ROZ", "name": "🏛️ Rozper Limited (ROZ)"},
]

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


_MASTER_SHEETS_CACHE = {}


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
            df = pd.read_excel(p, dtype=str)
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
    data = get_master_destinations_data()
    all_dests = data.get("destinations", [])
    if not all_dests:
        return []

    words = [w for w in re.split(r'[\s\-_]+', q) if len(w) > 1]
    if not words:
        return []

    # If the user already typed words matching a valid destination, they did NOT make a typo!
    # Returning [] prevents annoying 'Did you mean: ... FIXED' suggestions when typing normal country names!
    exact_tok = [d for d in all_dests if all(w in d.lower() for w in words)]
    if exact_tok:
        return []

    # Genuine typo detection: Use close matches on destination bases
    close = difflib.get_close_matches(q, [d.lower() for d in all_dests], n=top_n * 2, cutoff=0.7)
    clean_suggs = []
    for c in close:
        orig = next((d for d in all_dests if d.lower() == c), c)
        clean = re.sub(r'\s*\b(?:FIXED|MOBILE|MOB|FIX)\b.*$', '', orig, flags=re.I).strip()
        if clean and clean not in clean_suggs and clean.lower() != q:
            clean_suggs.append(clean)
    return clean_suggs[:top_n]

def resolve_destination_and_scope(dest_str, explicit_scope="All"):
    """
    Extracts base destination query and effective scope:
    - If dest_str contains 'fix', 'fixed', 'landline', 'proper':
      strips keyword and sets scope = 'Fixed' (unless explicit_scope was already Mobile)
    - If dest_str contains 'mob', 'mobile', 'cell', 'cellular':
      strips keyword and sets scope = 'Mobile' (unless explicit_scope was already Fixed)
    - Otherwise uses explicit_scope.
    """
    import re
    q = str(dest_str or "").strip()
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

    clean_q = re.sub(r'\s+', ' ', clean_q).strip()
    if not clean_q:
        clean_q = q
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
    """
    import re
    import pandas as pd
    clean_dest, eff_scope = resolve_destination_and_scope(target_dest, scope)
    dest_escaped = re.escape(clean_dest)

    # 1. Exact substring match on clean destination
    match_mask = df['Summary'].astype(str).str.contains(dest_escaped, case=False, na=False)
    matched_count = int(match_mask.sum())

    # 2. Multi-word token match (e.g. 'kazak' -> all Kazakhstan)
    if matched_count == 0:
        words = [w for w in re.split(r'[\s\-_]+', clean_dest) if len(w) > 1]
        if words:
            match_mask = df['Summary'].astype(str).apply(lambda s: all(w.lower() in s.lower() for w in words))
            matched_count = int(match_mask.sum())

    # 3. Dial Code prefix match
    if matched_count == 0:
        clean_code = re.sub(r'[^\d]', '', clean_dest)
        if clean_code:
            match_mask = df['Dial Code'].astype(str).str.startswith(clean_code, na=False)
            matched_count = int(match_mask.sum())

    # 4. Smart Spell Check Fallback
    if matched_count == 0:
        spell_cands = smart_spell_check_destination(clean_dest, top_n=2)
        for cand in spell_cands:
            cand_clean, _ = resolve_destination_and_scope(cand, "All")
            c_words = [w for w in re.split(r'[\s\-_]+', cand_clean) if len(w) > 1]
            if c_words:
                c_mask = df['Summary'].astype(str).apply(lambda s: all(w.lower() in s.lower() for w in c_words))
                if int(c_mask.sum()) > 0:
                    match_mask = c_mask
                    matched_count = int(c_mask.sum())
                    clean_dest = cand_clean
                    break

    # 5. Apply Scope Filter
    if matched_count > 0:
        mobile_pattern = r'\b(?:mobile|cell|mob|cellular|wireless)\b'
        if eff_scope == "Fixed":
            match_mask = match_mask & ~df['Summary'].astype(str).str.contains(mobile_pattern, case=False, na=False)
        elif eff_scope == "Mobile":
            match_mask = match_mask & df['Summary'].astype(str).str.contains(mobile_pattern, case=False, na=False)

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
def get_master_code_map():
    global _master_code_map_cache
    if _master_code_map_cache is not None:
        return _master_code_map_cache
    import json
    json_path = os.path.join(os.path.dirname(__file__), "templates", "master_code_map.json")
    if os.path.exists(json_path):
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                _master_code_map_cache = json.load(f)
                return _master_code_map_cache
        except Exception:
            pass
    _master_code_map_cache = {}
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
    clean_q = re.sub(r'\b(?:fix|fixed|landline|proper|mob|mobile|cellular|cell)\b', '', q, flags=re.I).strip()
    if not clean_q or len(clean_q) < 2:
        clean_q = q
    if len(clean_q) < 2:
        return {'fixed': [], 'mobile': []}

    c_mask = df[sum_col].astype(str).str.contains(re.escape(clean_q), case=False, na=False)
    if c_mask.sum() == 0:
        words = [w for w in re.split(r'[\s\-_]+', clean_q) if len(w) > 1]
        if words:
            c_mask = df[sum_col].astype(str).apply(lambda s: all(w in s.lower() for w in words))
    if c_mask.sum() == 0:
        return {'fixed': [], 'mobile': []}

    sub = df[c_mask]
    mob_pattern = r'\b(?:mobile|cell|mob|cellular|wireless)\b'
    is_mob = sub[sum_col].astype(str).str.contains(mob_pattern, case=False, na=False)

    df_fix = sub[~is_mob]
    df_mob = sub[is_mob]

    code_map = get_master_code_map()

    fixed_res = []
    if len(df_fix) > 0:
        all_fix_codes = df_fix[code_col].astype(str).str.strip().unique().tolist()
        fixed_res.append(('⭐ All Fixed', all_fix_codes, len(df_fix)))
        
        resolved_fix = {}
        for _, r in df_fix.iterrows():
            c_val = str(r[code_col]).strip()
            s_sheet = str(r[sum_col]).strip()
            m_name = code_map.get(c_val)
            dest_label = m_name if m_name else s_sheet
            if dest_label not in resolved_fix:
                resolved_fix[dest_label] = []
            resolved_fix[dest_label].append(c_val)
            
        for s_lbl, codes in resolved_fix.items():
            u_codes = list(dict.fromkeys(codes))
            fixed_res.append((s_lbl, u_codes, len(u_codes)))

    mobile_res = []
    if len(df_mob) > 0:
        all_mob_codes = df_mob[code_col].astype(str).str.strip().unique().tolist()
        mobile_res.append(('⭐ All Mobile', all_mob_codes, len(df_mob)))
        
        resolved_mob = {}
        for _, r in df_mob.iterrows():
            c_val = str(r[code_col]).strip()
            s_sheet = str(r[sum_col]).strip()
            m_name = code_map.get(c_val)
            dest_label = m_name if m_name else s_sheet
            if dest_label not in resolved_mob:
                resolved_mob[dest_label] = []
            resolved_mob[dest_label].append(c_val)
            
        for s_lbl, codes in resolved_mob.items():
            u_codes = list(dict.fromkeys(codes))
            mobile_res.append((s_lbl, u_codes, len(u_codes)))

    return {'fixed': fixed_res, 'mobile': mobile_res}

def lookup_destination_current_pulse(df, target_dest, scope="All", dial_codes=None):
    """
    Looks up current (Minimum, Increment) pulse from dataframe for target_dest or explicit dial_codes.
    Returns (pulse_str, matched_rows_count). e.g. ("60/1", 12) or (None, 0).
    """
    import re
    if df is None or not isinstance(df, pd.DataFrame) or df.empty or (not target_dest and not dial_codes):
        return None, 0
    try:
        code_col = next((c for c in df.columns if str(c).strip().lower() in ['dial code', 'dialcode', 'rate key', 'ratekey', 'code', 'prefix']), None)
        if not code_col:
            code_col = next((c for c in df.columns if any(k in str(c).lower() for k in ['dial', 'code', 'prefix', 'key'])), None)
        if not code_col:
            code_col = 'Dial Code' if 'Dial Code' in df.columns else df.columns[0]

        if dial_codes:
            clean_codes = set(str(c).strip() for c in dial_codes)
            mask = df[code_col].astype(str).str.strip().isin(clean_codes)
        else:
            mask, _, _ = match_destination_rows(df, target_dest, scope)
        count = int(mask.sum())
        if count == 0:
            return None, 0
        sub_df = df[mask]
        
        # Check standard Minimum / Increment columns
        min_col = next((c for c in sub_df.columns if str(c).strip().lower() in ['minimum', 'min', 'dur min', 'initial_increment']), None)
        inc_col = next((c for c in sub_df.columns if str(c).strip().lower() in ['increment', 'inc', 'dur inc', 'subsequent_increment']), None)
        
        # Or RouteTrust "Dur Min/Inc" (e.g. "60/1")
        dur_col = next((c for c in sub_df.columns if 'min/inc' in str(c).strip().lower() or 'dur' in str(c).strip().lower()), None)
        
        if dur_col and (not min_col or not inc_col):
            dur_val = str(sub_df[dur_col].dropna().iloc[0]).strip()
            m = re.search(r'(\d+)\s*/\s*(\d+)', dur_val)
            if m:
                return f"{m.group(1)}/{m.group(2)}", count
        
        if min_col and inc_col:
            m_val = str(sub_df[min_col].dropna().iloc[0]).split('.')[0].strip()
            i_val = str(sub_df[inc_col].dropna().iloc[0]).split('.')[0].strip()
            if m_val and i_val:
                return f"{m_val}/{i_val}", count
    except Exception:
        pass
    return None, 0

def generate_customer_excel_bytes(df_clean, sheet_name="Rate_Amendment"):
    """
    Lightning-fast vectorized Excel generator matching 'Vendor Sample sheet.xlsx' exactly (<1.5s for 15,000 rows):
    - Sheet Name: 'Rate_Amendment'
    - Headers: ['Dial Code', 'Summary', 'New Rate', 'Eff. Date', 'Minimum', 'Increment']
    - AutoFilter, Column widths, and Silver Header styling.
    - Eff. Date: Native datetime.date with number_format = 'mm-dd-yy'
    - New Rate: Numeric float matching standard template
    """
    import io, gc, datetime
    import pandas as pd
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

    out_df = pd.DataFrame()
    out_df['Dial Code'] = df_clean['Dial Code'].astype(str).str.split('.').str[0].str.strip() if 'Dial Code' in df_clean.columns else ''
    out_df['Summary'] = df_clean['Summary'].astype(str).str.strip() if 'Summary' in df_clean.columns else ''
    out_df['New Rate'] = pd.to_numeric(df_clean['New Rate'], errors='coerce').fillna(0.0)
    
    ist_today = core_engine.get_ist_today() if hasattr(core_engine, "get_ist_today") else (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
    date_col = 'Eff. Date' if 'Eff. Date' in df_clean.columns else ('Effective Date' if 'Effective Date' in df_clean.columns else None)
    if '_dt_obj' in df_clean.columns:
        parsed_objs = [d if isinstance(d, datetime.date) and not isinstance(d, datetime.datetime) else (d.date() if hasattr(d, 'date') else None) for d in df_clean['_dt_obj'].tolist()]
        if date_col and any(x is None for x in parsed_objs):
            fb_objs, _ = core_engine.parse_date_series_smart(df_clean[date_col])
            parsed_objs = [o if o is not None else fb for o, fb in zip(parsed_objs, fb_objs)]
        out_df['Eff. Date'] = [o if o is not None else ist_today for o in parsed_objs]
    elif date_col:
        parsed_objs, _ = core_engine.parse_date_series_smart(df_clean[date_col])
        out_df['Eff. Date'] = [o if o is not None else ist_today for o in parsed_objs]
    else:
        out_df['Eff. Date'] = ist_today
        
    out_df['Minimum'] = pd.to_numeric(df_clean['Minimum'], errors='coerce').fillna(1).astype(int) if 'Minimum' in df_clean.columns else 1
    out_df['Increment'] = pd.to_numeric(df_clean['Increment'], errors='coerce').fillna(1).astype(int) if 'Increment' in df_clean.columns else 1

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        out_df.to_excel(writer, sheet_name=sheet_name, index=False)
        ws = writer.sheets[sheet_name]
        ws.auto_filter.ref = ws.dimensions
        
        fill_22 = PatternFill(fill_type='solid', start_color='D9D9D9', end_color='D9D9D9')
        font_hdr = Font(name='Calibri', size=11, bold=True, color='000000')
        align_hdr = Alignment(horizontal='center', vertical='center')
        thin_border = Border(
            left=Side(style='thin', color='BFBFBF'),
            right=Side(style='thin', color='BFBFBF'),
            top=Side(style='thin', color='BFBFBF'),
            bottom=Side(style='thin', color='BFBFBF')
        )
        for col_idx in range(1, 7):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = fill_22
            cell.font = font_hdr
            cell.alignment = align_hdr
            cell.border = thin_border
            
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

def process_customer_rate_deck(file_bytes, original_filename, dest_updates, effective_date_val, current_username="kaif", custom_deck_name=None):
    import io, re, datetime, time
    import pandas as pd
    import billing_manager as bm
    import core_engine

    t0 = time.time()
    try:
        if str(original_filename).lower().endswith(".csv"):
            df = load_csv_safely(io.BytesIO(file_bytes))
        else:
            df = pd.read_excel(io.BytesIO(file_bytes), dtype=str)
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
        elif (any(x in cl for x in ['new rate', 'current rate', 'tariff', 'price', 'rates', 'rate', 'cost', 'sell rate', 'selling rate', 'cust rate', 'rate/min', 'rate (', 'rate_', 'rate-', 'rate:']) or cl.startswith('rate') or cl == 'rate') and 'intra' not in cl and 'indet' not in cl and 'New Rate' not in col_map.values():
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

    # Format all rates to max 6 decimal places (no floating point glitches)
    df['New Rate'] = df['New Rate'].apply(format_telecom_rate)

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
                new_rate_float = float(str(new_rate_raw).replace("$", "").replace(",", ".").strip())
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
                old_avg_rate = existing_rates_series.dropna().mean()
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
                pulse_disp = f"{min_val}/{inc_val}" if (min_val is not None and inc_val is not None) else "Country Billing"
                change_summary.append({
                    "destination": clean_dest,
                    "scope": eff_scope,
                    "old_rate": f"{old_avg_rate:.4f}",
                    "new_rate": formatted_new_rate,
                    "pulse": pulse_disp,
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
                        pulse_disp = f"{min_val}/{inc_val}" if (min_val is not None and inc_val is not None) else "Country Billing"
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

    # FINAL STRICT DEDUPLICATION: Guarantees 0 duplicate dial codes in entire deck!
    df = df.drop_duplicates(subset=['Dial Code'], keep='last').reset_index(drop=True)

    # 6. Audit entire deck against Country Billing.xlsx for interactive review + Fix All / Fix Selected
    mismatches = _audit_mismatches_filtered(df, manual_override_codes=manual_override_codes)

    # 7. Build smart filename preserving original customer sheet base or custom deck name
    if custom_deck_name and str(custom_deck_name).strip():
        base_clean = re.sub(r'^(?:name\s*[-:]?\s*)', '', str(custom_deck_name).strip(), flags=re.I).strip()
    else:
        base_stem = original_filename.rsplit(".", 1)[0]
        base_clean = re.sub(r'^(?:name\s*[-:]?\s*)', '', base_stem, flags=re.I).strip()
    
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

    suggested_full_name = f"Name - {base_clean} {suffix}"
    suggested_full_name = re.sub(r'[/\\:*?\"<>|]', '_', suggested_full_name).strip()
    final_xl_filename = f"{suggested_full_name}.xlsx"
    final_csv_filename = core_engine.build_csv_output_filename(suggested_full_name)

    # 8. Generate Styled Excel (Vendor Sample formatting with AutoFilter) and CSV bytes
    xl_bytes = generate_customer_excel_bytes(df, sheet_name="Rate_Amendment")
    csv_bytes = core_engine.generate_target_csv_bytes(df)

    elapsed_time = time.time() - t0

    stats = {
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
        df_master = pd.read_excel(p_master, dtype=str)
    except Exception as e:
        return False, f"Could not load Master {service_type} sheet: {e}", None

    if trunk_code not in df_master.columns:
        return False, f"Trunk column '{trunk_code}' not found in Master {service_type} sheet.", None

    initial_rows = len(df_master)
    eff_date_str = str(effective_date_val)

    # Build 6-column base dataframe
    df = pd.DataFrame()
    df['Dial Code'] = df_master['Dial Code'].astype(str).str.strip()
    df['Summary'] = df_master['Summary'].astype(str).str.strip()
    df['New Rate'] = df_master[trunk_code].apply(format_telecom_rate)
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
                new_rate_float = float(str(new_rate_raw).replace("$", "").replace(",", ".").strip())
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
                old_avg_rate = existing_rates_series.dropna().mean()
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
                pulse_disp = f"{min_val}/{inc_val}" if (min_val is not None and inc_val is not None) else "Country Billing"
                change_summary.append({
                    "destination": clean_dest,
                    "scope": eff_scope,
                    "new_rate": formatted_new_rate,
                    "pulse": pulse_disp,
                    "rows_updated": matched_count,
                    "date_rows_updated": int(date_mask.sum()),
                    "is_new_deck": True
                })

    # FINAL STRICT DEDUPLICATION: Guarantees 0 duplicate dial codes in entire deck!
    df = df.drop_duplicates(subset=['Dial Code'], keep='last').reset_index(drop=True)

    # Audit entire generated deck against Country Billing.xlsx so mismatches can be reviewed & fixed (All or Selected)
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
    final_csv_filename = core_engine.build_csv_output_filename(suggested_full_name)

    # Generate Styled Excel matching Vendor Sample sheet exactly
    xl_bytes = generate_customer_excel_bytes(df, sheet_name="Rate_Amendment")
    csv_bytes = core_engine.generate_target_csv_bytes(df)

    elapsed_time = time.time() - t0

    stats = {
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

def on_apply_destination_suggestion(idx, sugg_val, is_new=False):
    prefix = "cust_new_dest_in" if is_new else "cust_dest_in"
    items_key = "cust_new_dest_items" if is_new else "cust_dest_items"
    if items_key in st.session_state and idx < len(st.session_state[items_key]):
        st.session_state[items_key][idx]["dest"] = sugg_val
    st.session_state[f"{prefix}_{idx}"] = sugg_val

def on_pick_master_destination(sugg_val, is_new=False):
    prefix = "cust_new_dest_in" if is_new else "cust_dest_in"
    items_key = "cust_new_dest_items" if is_new else "cust_dest_items"
    if items_key in st.session_state and len(st.session_state[items_key]) > 0:
        st.session_state[items_key][0]["dest"] = sugg_val
    st.session_state[f"{prefix}_0"] = sugg_val

def _commit_portal_billing_fix(item, df_curr, chosen_mm, all_mm, is_customer=False):
    ist_fallback = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date().strftime("%Y-%m-%d")
    eff_d = item.get("effective_date", ist_fallback)
    df_fixed, remaining, new_xl_bytes, new_csv_bytes = _apply_selective_mismatches(
        df_curr, chosen_mm, all_mm, new_eff_date=eff_d, is_customer=is_customer
    )
    if is_customer:
        item["xl_bytes"] = new_xl_bytes
        item["csv_bytes"] = new_csv_bytes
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
                    st.success(f"✅ Applied Country Billing to {len(picked)} selected destination(s)!")
                    time.sleep(0.5)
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
                st.success("✅ All billing mismatches fixed from Country Billing!")
                time.sleep(0.6)
                st.rerun()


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
                components.html(f"""
                <script>
                    try {{
                        var a = document.createElement('a');
                        a.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64_str}';
                        a.download = '{fname_dl}';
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
        
        st.markdown("---")
        col_hdr, col_clr = st.columns([3.8, 1.2])
        with col_hdr:
            elapsed_badge = f'<span style="background: #DCFCE7; color: #166534; font-weight: 700; font-size: 0.78rem; padding: 2px 10px; border-radius: 12px; border: 1px solid #86EFAC;">⏱️ {elapsed_sec:.2f}s</span>' if elapsed_sec is not None else ""
            st.markdown(
                f'<div style="display: inline-flex; align-items: center; gap: 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 20px; padding: 4px 14px; margin: 2px 0;">'
                f'<span style="font-weight: 700; color: #166534; font-size: 0.88rem;">🎉 Customer Rate Sheet Standardized Successfully</span>'
                f'{elapsed_badge}'
                f'</div>',
                unsafe_allow_html=True
            )
        with col_clr:
            if st.button("🗑️ Clear / Reset", type="secondary", use_container_width=True, key="cust_clear_results_btn"):
                st.session_state.cust_uploader_key = st.session_state.get("cust_uploader_key", 0) + 1
                st.session_state.cust_processed_result = None
                st.session_state.pop("cust_dest_items", None)
                st.session_state.pop("cust_new_dest_items", None)
                st.session_state.pop("cust_raw_df", None)
                st.session_state.pop("cust_raw_file_name", None)
                st.session_state.pop("cust_deck_name_in", None)
                st.session_state.new_cust_name_in = ""
                st.rerun()

        # Executive Card Container (Identical in style to Vendor Deck Card!)
        with st.container(border=True):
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
                    background-color: #FEF3C7 !important;
                    border-color: #F59E0B !important;
                    color: #78350F !important;
                }
                </style>
                """, unsafe_allow_html=True)
                
                c_name, c_mm, c_fix, c_stats, c_date = st.columns([2.3, 1.2, 1.2, 0.8, 1.1])
                with c_name:
                    st.markdown(
                        f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                        f'📁 {item["filename"]}'
                        f'</div>',
                        unsafe_allow_html=True
                    )
                _render_mismatch_popover_and_fix_all(
                    item,
                    mismatches,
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
                            f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0F9FF; border: 1px solid #BAE6FD; border-radius: 6px;">'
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
                            f'<span style="color: #475569; font-weight: 700;">🚫 USA/CANADA/PR</span>'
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
                    st.markdown(
                        f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                        f'<span style="background: #F0FDF4; color: #16A34A; border: 1.5px solid #4ADE80; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap;">🟢 {item.get("effective_date")}</span>'
                        f'</div>',
                        unsafe_allow_html=True
                    )
            else:
                c_name, c_stats, c_date = st.columns([3.5, 0.9, 1.2])
                with c_name:
                    st.markdown(
                        f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                        f'📁 {item["filename"]}'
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
                    st.markdown(
                        f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                        f'<span style="background: #F0FDF4; color: #16A34A; border: 1.5px solid #4ADE80; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap;">🟢 {item.get("effective_date")}</span>'
                        f'</div>',
                        unsafe_allow_html=True
                    )

            # Executive Summary of Rate Changes Table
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
                        c_rows_display.append({
                            "Destination": f"{cs['destination']}{sc_lbl}",
                            "Old Rate": cs.get("old_rate", "-"),
                            "New Rate": cs["new_rate"],
                            "Billing Pulse": cs.get("pulse", "Standard"),
                            "Action / Trend": f"📈 +{cs.get('diff', 0):.4f} (INC)" if cs.get("trend") == "INC" else f"📉 {cs.get('diff', 0):.4f} (DEC)",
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
                    with c_m_cc:
                        if st.button(f"➕ Add from Master CC", key=f"btn_add_missing_cc_{m_idx}", type="secondary", use_container_width=True):
                            df_curr = item.get("df_clean")
                            eff_d = item.get("effective_date", str(datetime.date.today()))
                            existing_codes = df_curr['Dial Code'].tolist() if df_curr is not None else None
                            df_new_rows, count_added = import_destination_from_master(
                                m_item['destination'],
                                scope=m_item.get('scope', 'All'),
                                new_rate_str=m_item['rate'],
                                source='CC',
                                eff_date_str=eff_d,
                                existing_dial_codes=existing_codes
                            )
                            if count_added > 0 and df_curr is not None:
                                df_merged = pd.concat([df_curr, df_new_rows], ignore_index=True)
                                df_merged = df_merged.drop_duplicates(subset=['Dial Code'], keep='last').reset_index(drop=True)
                                item["xl_bytes"] = generate_customer_excel_bytes(df_merged, sheet_name="Rate_Amendment")
                                item["df_clean"] = df_merged
                                item["csv_bytes"] = core_engine.generate_target_csv_bytes(df_merged)
                                item["missing_destinations"].pop(m_idx)
                                item.setdefault("added_from_master_summary", []).append({
                                    "destination": m_item['destination'],
                                    "scope": m_item.get('scope', 'All'),
                                    "source": "Master CC",
                                    "rows_added": count_added,
                                    "new_rate": m_item['rate']
                                })
                                item["stats"]["clean_rows"] = len(df_merged)
                                item["stats"]["total_new_rows_added"] = item["stats"].get("total_new_rows_added", 0) + count_added
                                st.success(f"✅ {count_added} rows added for {m_item['destination']} from Master CC with 0 duplicates!")
                                time.sleep(0.6)
                                st.rerun()
                            else:
                                st.error(f"'{m_item['destination']}' Master CC me bhi nahi mila.")
                    with c_m_cli:
                        if st.button(f"➕ Add from Master CLI", key=f"btn_add_missing_cli_{m_idx}", type="secondary", use_container_width=True):
                            df_curr = item.get("df_clean")
                            eff_d = item.get("effective_date", str(datetime.date.today()))
                            existing_codes = df_curr['Dial Code'].tolist() if df_curr is not None else None
                            df_new_rows, count_added = import_destination_from_master(
                                m_item['destination'],
                                scope=m_item.get('scope', 'All'),
                                new_rate_str=m_item['rate'],
                                source='CLI',
                                eff_date_str=eff_d,
                                existing_dial_codes=existing_codes
                            )
                            if count_added > 0 and df_curr is not None:
                                df_merged = pd.concat([df_curr, df_new_rows], ignore_index=True)
                                df_merged = df_merged.drop_duplicates(subset=['Dial Code'], keep='last').reset_index(drop=True)
                                item["xl_bytes"] = generate_customer_excel_bytes(df_merged, sheet_name="Rate_Amendment")
                                item["df_clean"] = df_merged
                                item["csv_bytes"] = core_engine.generate_target_csv_bytes(df_merged)
                                item["missing_destinations"].pop(m_idx)
                                item.setdefault("added_from_master_summary", []).append({
                                    "destination": m_item['destination'],
                                    "scope": m_item.get('scope', 'All'),
                                    "source": "Master CLI",
                                    "rows_added": count_added,
                                    "new_rate": m_item['rate']
                                })
                                item["stats"]["clean_rows"] = len(df_merged)
                                item["stats"]["total_new_rows_added"] = item["stats"].get("total_new_rows_added", 0) + count_added
                                st.success(f"✅ {count_added} rows added for {m_item['destination']} from Master CLI with 0 duplicates!")
                                time.sleep(0.6)
                                st.rerun()
                            else:
                                st.error(f"'{m_item['destination']}' Master CLI me bhi nahi mila.")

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
                        item["filename"] = f"{clean_nn}.xlsx"
                        item["csv_filename"] = core_engine.build_csv_output_filename(clean_nn)
                        st.toast("✅ Filename updated!")
                        st.rerun()

            # Download Buttons Row (Excel + CSV)
            c_dl1, c_dl2 = st.columns([3.2, 1.8])
            with c_dl1:
                st.download_button(
                    label=f"📊 Download: {item['filename']}",
                    data=item["xl_bytes"],
                    file_name=item["filename"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="cust_exec_dl_excel",
                    type="primary",
                    use_container_width=True
                )
            with c_dl2:
                st.download_button(
                    label="📄 Download CSV",
                    data=item["csv_bytes"],
                    file_name=item["csv_filename"],
                    mime="text/csv",
                    key="cust_exec_dl_csv",
                    type="secondary",
                    use_container_width=True
                )

        # Clean single-sheet view: provide a button to process another sheet and stop rendering old form
        st.markdown("<div style='height: 14px;'></div>", unsafe_allow_html=True)
        col_p1, col_p2, col_p3 = st.columns([1, 2, 1])
        with col_p2:
            if st.button("➕ Upload & Process Another Customer Rate Sheet", type="primary", use_container_width=True, key="cust_btn_new_sheet"):
                st.session_state.cust_uploader_key = st.session_state.get("cust_uploader_key", 0) + 1
                st.session_state.cust_processed_result = None
                st.session_state.pop("cust_dest_items", None)
                st.session_state.pop("cust_new_dest_items", None)
                st.session_state.pop("cust_raw_df", None)
                st.session_state.pop("cust_raw_file_name", None)
                st.session_state.pop("cust_deck_name_in", None)
                st.session_state.new_cust_name_in = ""
                st.rerun()
        return

    # 2. TWO-TAB WORKFLOW CONTAINER
    cust_tab1, cust_tab2 = st.tabs([
        "📂 Existing Customer Deck (RouteTrust Update)",
        "➕ New Customer Deck Generator (From Master A-Z)"
    ])

    with cust_tab1:
        with st.container(border=True):
            col_t1_h, col_t1_rst = st.columns([3.5, 1.2])
            with col_t1_h:
                st.markdown("""
                <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 8px;">
                    <span style="font-size: 1.05rem; font-weight: 700; color: #0F172A;">📁 Upload Customer Rate Sheet (RouteTrust / CSV / Excel)</span>
                </div>
                """, unsafe_allow_html=True)
            with col_t1_rst:
                if st.button("🗑️ Clear / Reset Sheet", key="cust_tab1_reset_btn", type="secondary", use_container_width=True):
                    st.session_state.cust_uploader_key = st.session_state.get("cust_uploader_key", 0) + 1
                    st.session_state.cust_processed_result = None
                    st.session_state.pop("cust_dest_items", None)
                    st.session_state.pop("cust_raw_df", None)
                    st.session_state.pop("cust_raw_file_name", None)
                    st.session_state.pop("cust_deck_name_in", None)
                    st.rerun()

            cust_up_key = f"cust_main_uploader_{st.session_state.get('cust_uploader_key', 0)}"
            uploaded_cust_file = st.file_uploader(
                "Upload Customer Rate Deck",
                type=["xlsx", "xls", "csv"],
                key=cust_up_key,
                label_visibility="collapsed"
            )
            
            if uploaded_cust_file:
                st.success(f"📂 **{uploaded_cust_file.name}** loaded successfully ({len(uploaded_cust_file.getvalue())/1024:.1f} KB).")
                
                # Cache parsed customer raw dataframe for instant pulse & breakout lookup
                if ("cust_raw_df" not in st.session_state or 
                    st.session_state.get("cust_raw_file_name") != uploaded_cust_file.name):
                    try:
                        raw_bytes = uploaded_cust_file.getvalue()
                        if uploaded_cust_file.name.lower().endswith(".csv"):
                            parsed_df = load_csv_safely(io.BytesIO(raw_bytes))
                        else:
                            parsed_df = pd.read_excel(io.BytesIO(raw_bytes), dtype=str)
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
                        st.session_state.cust_raw_df = parsed_df
                        st.session_state.cust_raw_file_name = uploaded_cust_file.name
                    except Exception:
                        st.session_state.cust_raw_df = None

                # 1. Deck / Customer Name Configuration right at the start (just like Vendor Portal!)
                raw_stem = os.path.splitext(uploaded_cust_file.name)[0]
                clean_stem = re.sub(r'^(?:name\s*[-:]?\s*)', '', raw_stem, flags=re.I).strip()
                default_deck_name = f"Name - {clean_stem}"

                st.markdown("### 📝 Customer / Trunk Deck Name")
                st.caption("Customize Customer / Trunk deck name for output file. Live final filename preview is shown below:")

                c_fn1, c_fn2 = st.columns([1.8, 2.2])
                with c_fn1:
                    cust_deck_name_in = st.text_input(
                        "Customer / Deck Name:",
                        value=st.session_state.get("cust_deck_name_in", default_deck_name),
                        key="cust_deck_name_in",
                        help=f"Original File: {uploaded_cust_file.name}"
                    )
                with c_fn2:
                    curr_u = current_user.get("username", "kaif") if isinstance(current_user, dict) else "kaif"
                    clean_display_name = re.sub(r'^(?:name\s*[-:]?\s*)', '', cust_deck_name_in.strip(), flags=re.I).strip() if cust_deck_name_in else clean_stem
                    st.markdown(
                        f"<div style='margin-top: 26px; padding: 7px 12px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px; font-size: 0.82rem; color: #166534; font-family: monospace; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;'>"
                        f"<b>Live Filename Preview:</b> Name - {clean_display_name} ... {curr_u}.xlsx"
                        f"</div>",
                        unsafe_allow_html=True
                    )

                st.markdown("---")
                st.markdown("##### 🎯 Update Destinations & Rates (Optional)")
                st.caption("Enter requested destinations, rates, and billing pulse (instant detected from uploaded sheet):")
                
                if "cust_dest_items" not in st.session_state:
                    st.session_state.cust_dest_items = [{"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"}]
                    
                with st.expander("🔍 Search & Pick Master Destination (CC & CLI)", expanded=False):
                    master_d_list = ["-- Select or Type to Search Destination --"] + get_master_destinations_data().get("destinations", [])
                    picked_d = st.selectbox("Search / Browse Master Destination:", master_d_list, key="cust_pick_master_tab1")
                    if picked_d and picked_d != "-- Select or Type to Search Destination --":
                        st.button(
                            f"➕ Use '{picked_d}' in Destination Input",
                            key="btn_apply_picked_t1",
                            on_click=on_pick_master_destination,
                            args=(picked_d, False)
                        )

                for idx, d_item in enumerate(st.session_state.cust_dest_items):
                    dest_val = d_item.get("dest", "").strip()
                    rate_val = d_item.get("rate", "").strip()
                    breakouts = get_country_breakouts_from_df(st.session_state.get("cust_raw_df"), dest_val) if dest_val else {'fixed': [], 'mobile': []}
                    has_breakouts = bool(breakouts.get("fixed") or breakouts.get("mobile"))
                    
                    # DYNAMIC RATE HIGHLIGHT: Pulsing amber border when destination is entered but rate is missing!
                    if dest_val and not rate_val:
                        st.markdown(f"""
                        <style>
                        div.st-key-cust_rate_in_{idx} input {{
                            border: 2.5px solid #F59E0B !important;
                            background-color: #FFFBEB !important;
                            box-shadow: 0 0 10px rgba(245, 158, 11, 0.45) !important;
                            animation: pulse_amber_{idx} 1.8s infinite !important;
                        }}
                        @keyframes pulse_amber_{idx} {{
                            0% {{ box-shadow: 0 0 0 0 rgba(245, 158, 11, 0.7); }}
                            70% {{ box-shadow: 0 0 0 7px rgba(245, 158, 11, 0); }}
                            100% {{ box-shadow: 0 0 0 0 rgba(245, 158, 11, 0); }}
                        }}
                        </style>
                        """, unsafe_allow_html=True)
                    elif dest_val and rate_val:
                        st.markdown(f"""
                        <style>
                        div.st-key-cust_rate_in_{idx} input {{
                            border: 1.5px solid #86EFAC !important;
                            background-color: #F0FDF4 !important;
                        }}
                        </style>
                        """, unsafe_allow_html=True)

                    c_d1, c_d2, c_d3, c_d4, c_d5 = st.columns([1.6, 1.1, 1.1, 1.3, 0.4])
                    with c_d1:
                        d_item["dest"] = st.text_input(f"Destination #{idx+1}:", value=d_item.get("dest", ""), placeholder="e.g. Ghana or 233", key=f"cust_dest_in_{idx}")
                        dest_val = d_item.get("dest", "").strip()
                        if dest_val and len(dest_val) >= 2:
                            suggs = smart_spell_check_destination(dest_val, top_n=3)
                            if suggs and dest_val.lower() != suggs[0].lower():
                                c_sg1, c_sg2 = st.columns([2.8, 1.2])
                                with c_sg1:
                                    st.markdown(f"<span style='font-size: 0.78rem; color: #0E7490; font-weight: 600;'>💡 Did you mean: <b>{suggs[0]}</b>?</span>", unsafe_allow_html=True)
                                with c_sg2:
                                    st.button(
                                        "Apply",
                                        key=f"btn_apply_sugg_{idx}",
                                        type="secondary",
                                        use_container_width=True,
                                        on_click=on_apply_destination_suggestion,
                                        args=(idx, suggs[0], False)
                                    )

                    with c_d2:
                        rate_label = f"👉 Rate #{idx+1} (Required):" if (dest_val and not rate_val) else (f"✅ Rate #{idx+1}:" if (dest_val and rate_val) else f"New Rate #{idx+1}:")
                        rate_placeholder = "e.g. 0.045" if dest_val else "Enter destination first"
                        d_item["rate"] = st.text_input(rate_label, value=d_item.get("rate", ""), placeholder=rate_placeholder, key=f"cust_rate_in_{idx}")
                        rate_val = d_item.get("rate", "").strip()

                    with c_d3:
                        scope_opts = ["🌐 All", "☎️ Fixed Only", "📱 Mobile Only"]
                        curr_sc = d_item.get("scope", "🌐 All")
                        # Auto-detect scope if user typed 'fix' or 'mob' in destination string
                        if "fix" in dest_val.lower() and curr_sc == "🌐 All":
                            curr_sc = "☎️ Fixed Only"
                        elif ("mob" in dest_val.lower() or "cell" in dest_val.lower()) and curr_sc == "🌐 All":
                            curr_sc = "📱 Mobile Only"
                        sc_idx = scope_opts.index(curr_sc) if curr_sc in scope_opts else 0
                        d_item["scope"] = st.selectbox(f"Scope #{idx+1}:", scope_opts, index=sc_idx, key=f"cust_scope_in_{idx}")

                    target_codes = None
                    breakout_name = None
                    curr_scope = d_item.get("scope", "🌐 All")
                    
                    if has_breakouts:
                        b_items = []
                        if curr_scope == "☎️ Fixed Only":
                            b_items = breakouts.get("fixed", [])
                        elif curr_scope == "📱 Mobile Only":
                            b_items = breakouts.get("mobile", [])
                        else: # 🌐 All
                            all_c = []
                            total_rows_all = 0
                            for b in breakouts.get("fixed", []):
                                if b[0].startswith("⭐"):
                                    all_c.extend(b[1])
                                    total_rows_all += b[2]
                            for b in breakouts.get("mobile", []):
                                if b[0].startswith("⭐"):
                                    all_c.extend(b[1])
                                    total_rows_all += b[2]
                            all_c = list(dict.fromkeys(all_c))
                            if total_rows_all > 0:
                                b_items.append((f"⭐ All {dest_val} ({total_rows_all} rows)", all_c, total_rows_all))
                            for b in breakouts.get("fixed", []):
                                if not b[0].startswith("⭐"):
                                    b_items.append(b)
                            for b in breakouts.get("mobile", []):
                                if not b[0].startswith("⭐"):
                                    b_items.append(b)

                        if b_items:
                            b_labels = [f"{b[0]} ({b[2]} rows)" if not str(b[0]).endswith("rows)") else b[0] for b in b_items]
                            curr_b_name = d_item.get("breakout_name")
                            def_idx = 0
                            for b_i, b_l in enumerate(b_labels):
                                if curr_b_name and curr_b_name in b_l:
                                    def_idx = b_i
                                    break
                            chosen_b = st.selectbox(
                                f"🎯 Select Target Operator / Breakout for #{idx+1}:",
                                b_labels,
                                index=def_idx,
                                key=f"cust_breakout_sel_{idx}",
                                help="Rates and pulses will update strictly for these Dial Codes"
                            )
                            sel_b_idx = b_labels.index(chosen_b)
                            target_codes = b_items[sel_b_idx][1]
                            breakout_name = b_items[sel_b_idx][0]
                            st.caption(f"📌 **Dial Codes Applied ({len(target_codes)}):** `{', '.join(target_codes[:8])}{'...' if len(target_codes) > 8 else ''}`")

                    d_item["target_dial_codes"] = target_codes
                    d_item["breakout_name"] = breakout_name

                    with c_d4:
                        # Instant Sheet Pulse Lookup by target dial codes!
                        cur_pulse, p_rows = lookup_destination_current_pulse(
                            st.session_state.get("cust_raw_df"),
                            d_item.get("dest", ""),
                            d_item.get("scope", "🌐 All"),
                            dial_codes=d_item.get("target_dial_codes")
                        )
                        if cur_pulse:
                            st.markdown(f"<div style='margin-bottom: 2px;'><span style='background: #E0F2FE; color: #0369A1; font-weight: 700; font-size: 0.74rem; padding: 1px 7px; border-radius: 4px; border: 1px solid #BAE6FD;'>📄 In Sheet: <b>{cur_pulse}</b> ({p_rows}r)</span></div>", unsafe_allow_html=True)
                            p_keep_lbl = f"⚙️ Keep Sheet ({cur_pulse})"
                        else:
                            p_keep_lbl = "⚙️ Keep Standard"
                        
                        p_opts = [p_keep_lbl, "⚡ 1/1 (Per Sec)", "⚡ 60/1 (1m/1s)", "⚡ 60/60 (Per Min)", "⚡ 30/6 (30s/6s)", "⚡ 15/15 (15s/15s)"]
                        curr_p = d_item.get("pulse", p_keep_lbl)
                        if curr_p in p_opts:
                            p_idx = p_opts.index(curr_p)
                        elif "keep" in str(curr_p).lower():
                            p_idx = 0
                        else:
                            p_idx = 0
                        d_item["pulse"] = st.selectbox(f"Billing Pulse #{idx+1}:", p_opts, index=p_idx, key=f"cust_pulse_in_{idx}")
                    with c_d5:
                        st.write("")
                        st.write("")
                        if len(st.session_state.cust_dest_items) > 1:
                            if st.button("✖", key=f"cust_del_dest_{idx}", help="Remove this destination"):
                                st.session_state.cust_dest_items.pop(idx)
                                st.rerun()

                # Validation: Can we add more destinations? Only if all previous rows are complete!
                can_add_more = True
                missing_row_num = None
                for c_idx, c_item in enumerate(st.session_state.cust_dest_items):
                    c_dest = c_item.get("dest", "").strip()
                    c_rate = c_item.get("rate", "").strip()
                    if not c_dest or not c_rate:
                        can_add_more = False
                        missing_row_num = c_idx + 1
                        break

                col_add_dest, col_fb, col_date = st.columns([1.5, 1.5, 1.5])
                with col_add_dest:
                    if can_add_more:
                        next_num = len(st.session_state.cust_dest_items) + 1
                        if st.button(f"➕ Add Next Destination (#{next_num})", type="secondary", key="cust_btn_add_dest_row"):
                            st.session_state.cust_dest_items.append({"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"})
                            st.rerun()
                    else:
                        st.button(
                            "➕ Add Next Destination 🔒",
                            type="secondary",
                            key="cust_btn_add_dest_row_locked",
                            disabled=True,
                            help=f"Please complete Destination #{missing_row_num} (Destination and Rate) first."
                        )
                        st.caption(f"<span style='color: #B45309; font-size: 0.76rem; font-weight: 600;'>🔒 Complete Destination #{missing_row_num} (Dest + Rate) first</span>", unsafe_allow_html=True)
                with col_fb:
                    sel_missing_fallback = st.selectbox(
                        "If missing in sheet:",
                        ["❓ Ask me (Show Options)", "📊 Auto-Import from Master CC", "📊 Auto-Import from Master CLI"],
                        index=0,
                        key="cust_missing_fb_sel"
                    )
                with col_date:
                    ist_today_cust = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
                    sel_eff_date = st.date_input("Effective Date (Default Today):", value=ist_today_cust, format="MM/DD/YYYY", key="cust_date_selector")
                    
                st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
                if st.button("⚡ Standardize & Update Customer Rate Deck", type="primary", use_container_width=True, key="cust_btn_process"):
                    missing_rates = []
                    for c_idx, di in enumerate(st.session_state.cust_dest_items):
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
                            
                    with st.spinner("Processing customer rate deck, filtering NANP & rounding rates to 6 digits..."):
                        ok, msg, res = process_customer_rate_deck(
                            uploaded_cust_file.getvalue(),
                            uploaded_cust_file.name,
                            valid_updates,
                            sel_eff_date,
                            curr_u,
                            custom_deck_name=cust_deck_name_in
                        )
                        if ok:
                            st.session_state.cust_processed_result = res
                            st.session_state.cust_just_processed = True
                            st.success("✅ Customer rate deck standardized successfully!")
                            time.sleep(0.3)
                            st.rerun()
                        else:
                            st.error(msg)

            if st.session_state.get("cust_processed_result"):
                res_tab = st.session_state.cust_processed_result
                st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)
                st.markdown(
                    f'<div style="background: #F0FDF4; border: 1.5px solid #86EFAC; border-radius: 8px; padding: 12px 16px; margin: 8px 0;">'
                    f'<div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 8px;">'
                    f'<span style="font-weight: 800; color: #166534; font-size: 0.96rem;">🎉 Rate Deck Ready: <b>{res_tab["filename"]}</b></span>'
                    f'<span style="background: #DCFCE7; color: #15803D; font-weight: 700; font-size: 0.76rem; padding: 2px 8px; border-radius: 10px; border: 1px solid #86EFAC;">Auto-Download Triggered</span>'
                    f'</div>'
                    f'</div>',
                    unsafe_allow_html=True
                )
                c_bt_dl1, c_bt_dl2 = st.columns([3, 2])
                with c_bt_dl1:
                    st.download_button(
                        label=f"📥 Download Excel: {res_tab['filename']}",
                        data=res_tab["xl_bytes"],
                        file_name=res_tab["filename"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="cust_tab1_instant_dl_excel",
                        type="primary",
                        use_container_width=True
                    )
                with c_bt_dl2:
                    st.download_button(
                        label="📄 Download CSV (.csv)",
                        data=res_tab["csv_bytes"],
                        file_name=res_tab["csv_filename"],
                        mime="text/csv",
                        key="cust_tab1_instant_dl_csv",
                        use_container_width=True
                    )

    with cust_tab2:
        with st.container(border=True):
            col_t2_h, col_t2_rst = st.columns([3.5, 1.2])
            with col_t2_h:
                st.markdown("""
                <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 4px;">
                    <span style="font-size: 1.05rem; font-weight: 700; color: #0F172A;">➕ Generate New Customer Deck (From Master A-Z)</span>
                </div>
                """, unsafe_allow_html=True)
                st.caption("Generate a fresh 6-column rate sheet from Master A-Z CC or CLI reference sheets for a new client:")
            with col_t2_rst:
                if st.button("🗑️ Clear / Reset Form", key="btn_reset_new_cust_deck", type="secondary", use_container_width=True):
                    st.session_state.cust_new_dest_items = [{"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"}]
                    st.session_state.cust_processed_result = None
                    st.session_state.new_cust_name_in = ""
                    st.rerun()

            c_n1, c_n2 = st.columns([1.5, 2.5])
            with c_n1:
                sel_service = st.selectbox(
                    "Service Type:",
                    ["CC", "CLI"],
                    format_func=lambda x: "📊 CC Master (Call Center)" if x == "CC" else "📊 CLI Master (Pure Routes)",
                    key="new_cust_service_sel"
                )
            with c_n2:
                sel_trunk_obj = st.selectbox(
                    "🎯 Trunk Reference Profile:",
                    MASTER_TRUNK_ENTITIES,
                    format_func=lambda x: x["name"],
                    key="new_cust_trunk_sel"
                )
                sel_trunk_code = sel_trunk_obj["code"]

            new_c_name = st.text_input("New Customer Name:", placeholder="e.g. Dexatel VoIP or Zadarma", key="new_cust_name_in")

            st.markdown("---")
            st.markdown("##### 🎯 Custom Destination Overrides (Optional)")
            st.caption("If sales negotiated specific target rates (e.g. Italy: 0.01), enter them below or leave empty for base rates:")

            if "cust_new_dest_items" not in st.session_state:
                st.session_state.cust_new_dest_items = [{"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"}]

            with st.expander("🔍 Search & Pick Master Destination (CC & CLI)", expanded=False):
                master_n_d_list = ["-- Select or Type to Search Destination --"] + get_master_destinations_data().get("destinations", [])
                picked_n_d = st.selectbox("Search / Browse Master Destination:", master_n_d_list, key="cust_pick_master_tab2")
                if picked_n_d and picked_n_d != "-- Select or Type to Search Destination --":
                    st.button(
                        f"➕ Use '{picked_n_d}' in Destination Input",
                        key="btn_apply_picked_t2",
                        on_click=on_pick_master_destination,
                        args=(picked_n_d, True)
                    )

            for idx, d_item in enumerate(st.session_state.cust_new_dest_items):
                dest_val = d_item.get("dest", "").strip()
                rate_val = d_item.get("rate", "").strip()

                # DYNAMIC RATE HIGHLIGHT: Pulsing amber border when destination is entered but rate is missing!
                if dest_val and not rate_val:
                    st.markdown(f"""
                    <style>
                    div.st-key-cust_new_rate_in_{idx} input {{
                        border: 2.5px solid #F59E0B !important;
                        background-color: #FFFBEB !important;
                        box-shadow: 0 0 10px rgba(245, 158, 11, 0.45) !important;
                        animation: pulse_amber_new_{idx} 1.8s infinite !important;
                    }}
                    @keyframes pulse_amber_new_{idx} {{
                        0% {{ box-shadow: 0 0 0 0 rgba(245, 158, 11, 0.7); }}
                        70% {{ box-shadow: 0 0 0 7px rgba(245, 158, 11, 0); }}
                        100% {{ box-shadow: 0 0 0 0 rgba(245, 158, 11, 0); }}
                    }}
                    </style>
                    """, unsafe_allow_html=True)
                elif dest_val and rate_val:
                    st.markdown(f"""
                    <style>
                    div.st-key-cust_new_rate_in_{idx} input {{
                        border: 1.5px solid #86EFAC !important;
                        background-color: #F0FDF4 !important;
                    }}
                    </style>
                    """, unsafe_allow_html=True)

                c_d1, c_d2, c_d3, c_d4, c_d5 = st.columns([1.6, 1.1, 1.1, 1.3, 0.4])
                with c_d1:
                    d_item["dest"] = st.text_input(f"Override Destination #{idx+1}:", value=d_item.get("dest", ""), placeholder="e.g. France or 33", key=f"cust_new_dest_in_{idx}")
                    dest_val = d_item.get("dest", "").strip()
                    if dest_val and len(dest_val) >= 2:
                        suggs = smart_spell_check_destination(dest_val, top_n=3)
                        if suggs and dest_val.lower() != suggs[0].lower():
                            c_sg1, c_sg2 = st.columns([2.8, 1.2])
                            with c_sg1:
                                st.markdown(f"<span style='font-size: 0.78rem; color: #0E7490; font-weight: 600;'>💡 Did you mean: <b>{suggs[0]}</b>?</span>", unsafe_allow_html=True)
                            with c_sg2:
                                st.button(
                                    "Apply",
                                    key=f"btn_apply_new_sugg_{idx}",
                                    type="secondary",
                                    use_container_width=True,
                                    on_click=on_apply_destination_suggestion,
                                    args=(idx, suggs[0], True)
                                )
                with c_d2:
                    rate_label = f"👉 Rate #{idx+1} (Required):" if (dest_val and not rate_val) else (f"✅ Rate #{idx+1}:" if (dest_val and rate_val) else f"Target Rate #{idx+1}:")
                    rate_placeholder = "e.g. 0.015" if dest_val else "Enter destination first"
                    d_item["rate"] = st.text_input(rate_label, value=d_item.get("rate", ""), placeholder=rate_placeholder, key=f"cust_new_rate_in_{idx}")
                    rate_val = d_item.get("rate", "").strip()

                with c_d3:
                    scope_opts = ["🌐 All", "☎️ Fixed Only", "📱 Mobile Only"]
                    curr_sc = d_item.get("scope", "🌐 All")
                    sc_idx = scope_opts.index(curr_sc) if curr_sc in scope_opts else 0
                    d_item["scope"] = st.selectbox(f"Scope #{idx+1}:", scope_opts, index=sc_idx, key=f"cust_new_scope_in_{idx}")

                with c_d4:
                    # Instant Master Pulse Lookup!
                    cur_pulse, p_rows = lookup_destination_current_pulse(
                        get_master_reference_df(sel_service),
                        d_item.get("dest", ""),
                        d_item.get("scope", "🌐 All")
                    )
                    if cur_pulse:
                        st.markdown(f"<div style='margin-bottom: 2px;'><span style='background: #FAF5FF; color: #6B21A8; font-weight: 700; font-size: 0.74rem; padding: 1px 7px; border-radius: 4px; border: 1px solid #E9D5FF;'>📊 In Master: <b>{cur_pulse}</b> ({p_rows}r)</span></div>", unsafe_allow_html=True)
                        p_keep_lbl = f"⚙️ Keep Master ({cur_pulse})"
                    else:
                        p_keep_lbl = "⚙️ Keep Standard"
                    
                    p_opts = [p_keep_lbl, "⚡ 1/1 (Per Sec)", "⚡ 60/1 (1m/1s)", "⚡ 60/60 (Per Min)", "⚡ 30/6 (30s/6s)", "⚡ 15/15 (15s/15s)"]
                    curr_p = d_item.get("pulse", p_keep_lbl)
                    if curr_p in p_opts:
                        p_idx = p_opts.index(curr_p)
                    elif "keep" in str(curr_p).lower():
                        p_idx = 0
                    else:
                        p_idx = 0
                    d_item["pulse"] = st.selectbox(f"Billing Pulse #{idx+1}:", p_opts, index=p_idx, key=f"cust_new_pulse_in_{idx}")
                with c_d5:
                    st.write("")
                    st.write("")
                    if len(st.session_state.cust_new_dest_items) > 1:
                        if st.button("✖", key=f"cust_new_del_dest_{idx}", help="Remove this override"):
                            st.session_state.cust_new_dest_items.pop(idx)
                            st.rerun()

            # Validation: Can we add more overrides? Only if all previous rows are complete!
            can_add_n_more = True
            missing_n_num = None
            for c_i, c_it in enumerate(st.session_state.cust_new_dest_items):
                d_v = c_it.get("dest", "").strip()
                r_v = c_it.get("rate", "").strip()
                if not d_v or not r_v:
                    can_add_n_more = False
                    missing_n_num = c_i + 1
                    break

            col_add_n_dest, col_n_date = st.columns([2, 2])
            with col_add_n_dest:
                if can_add_n_more:
                    next_n_num = len(st.session_state.cust_new_dest_items) + 1
                    if st.button(f"➕ Add Next Rate Override (#{next_n_num})", type="secondary", key="cust_new_btn_add_dest_row"):
                        st.session_state.cust_new_dest_items.append({"dest": "", "scope": "🌐 All", "rate": "", "pulse": "⚙️ Keep Standard"})
                        st.rerun()
                else:
                    st.button(
                        "➕ Add Next Rate Override 🔒",
                        type="secondary",
                        key="cust_new_btn_add_dest_row_locked",
                        disabled=True,
                        help=f"Please complete Override #{missing_n_num} (Destination and Rate) first."
                    )
                    st.caption(f"<span style='color: #B45309; font-size: 0.76rem; font-weight: 600;'>🔒 Complete Override #{missing_n_num} (Dest + Rate) first</span>", unsafe_allow_html=True)
            with col_n_date:
                ist_today_new = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()
                sel_n_eff_date = st.date_input("Effective Date (Default Today):", value=ist_today_new, format="MM/DD/YYYY", key="cust_new_date_selector")

            st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
            if st.button("⚡ Generate Customer Rate Deck (From Master)", type="primary", use_container_width=True, key="cust_btn_generate_new"):
                clean_cname = new_c_name.strip()
                if not clean_cname:
                    st.warning("⚠️ Please enter a Customer Name before generating.")
                else:
                    missing_n_rates = []
                    for c_i, di in enumerate(st.session_state.cust_new_dest_items):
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

                    with st.spinner(f"Generating rate deck for {clean_cname} from Master {sel_service} ({sel_trunk_code})..."):
                        ok, msg, res = generate_new_customer_deck_from_master(
                            sel_service,
                            sel_trunk_code,
                            clean_cname,
                            valid_n_updates,
                            sel_n_eff_date,
                            curr_u
                        )
                        if ok:
                            st.session_state.cust_processed_result = res
                            st.session_state.cust_just_processed = True
                            st.success(f"✅ Rate deck for '{clean_cname}' generated successfully!")
                            time.sleep(0.3)
                            st.rerun()
                        else:
                            st.error(msg)

            if st.session_state.get("cust_processed_result"):
                res_tab2 = st.session_state.cust_processed_result
                st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)
                st.markdown(
                    f'<div style="background: #F0FDF4; border: 1.5px solid #86EFAC; border-radius: 8px; padding: 12px 16px; margin: 8px 0;">'
                    f'<div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 8px;">'
                    f'<span style="font-weight: 800; color: #166534; font-size: 0.96rem;">🎉 Rate Deck Ready: <b>{res_tab2["filename"]}</b></span>'
                    f'<span style="background: #DCFCE7; color: #15803D; font-weight: 700; font-size: 0.76rem; padding: 2px 8px; border-radius: 10px; border: 1px solid #86EFAC;">Auto-Download Triggered</span>'
                    f'</div>'
                    f'</div>',
                    unsafe_allow_html=True
                )
                c_bt_dl1_t2, c_bt_dl2_t2 = st.columns([3, 2])
                with c_bt_dl1_t2:
                    st.download_button(
                        label=f"📥 Download Excel: {res_tab2['filename']}",
                        data=res_tab2["xl_bytes"],
                        file_name=res_tab2["filename"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="cust_tab2_instant_dl_excel",
                        type="primary",
                        use_container_width=True
                    )
                with c_bt_dl2_t2:
                    st.download_button(
                        label="📄 Download CSV (.csv)",
                        data=res_tab2["csv_bytes"],
                        file_name=res_tab2["csv_filename"],
                        mime="text/csv",
                        key="cust_tab2_instant_dl_csv",
                        use_container_width=True
                    )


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

    # Compact Date + Upload bar side by side cleanly
    c_u1, c_u2 = st.columns([2.2, 1.3])
    with c_u1:
        uploaded_bp_files = st.file_uploader(
            "Upload Rate Sheet(s) (.xlsx, .xls, .csv)",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key=f"bp_file_uploader_{st.session_state['bp_uploader_key']}"
        )
    with c_u2:
        update_date_flag = st.checkbox(
            "📅 Update Date on Changed Billings",
            value=True,
            key="bp_update_date_flag"
        )
        chosen_date_val = st.date_input(
            "New Eff. Date (Changed Rows Only)",
            value=ist_today,
            disabled=not update_date_flag,
            key="bp_new_eff_date"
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
            ts_tag = int(time.time())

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
                        target_sheet = xl.sheet_names[0]
                        if len(xl.sheet_names) > 1:
                            best_s, best_sc = xl.sheet_names[0], -9999
                            for s_nm in xl.sheet_names:
                                try:
                                    tmp_s = xl.parse(s_nm, header=None, nrows=40)
                                    if len(tmp_s) < 2:
                                        continue
                                    _, cm_s = core_engine.detect_header_row_and_columns(tmp_s)
                                    sc = len(cm_s) + (25 if ('dial_code' in cm_s or 'dial_code_split' in cm_s) and 'rate' in cm_s else 0)
                                    if sc > best_sc:
                                        best_sc = sc
                                        best_s = s_nm
                                except Exception:
                                    pass
                            target_sheet = best_s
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

                df_clean, _, _ = core_engine.fast_process_dataframe(df_raw, qc_codes, fname)
                del df_raw
                if df_clean is None or len(df_clean) == 0:
                    st.warning(f"No valid rate rows extracted from '{fname}'.")
                    continue

                # Audit strictly against Country Billing.xlsx (protected countries auto-skipped)
                has_mm, mm_list, mm_summary, _ = bm.audit_dataframe_billing(df_clean) if hasattr(bm, "audit_dataframe_billing") else (False, [], {}, 0)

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
                csv_filename = core_engine.build_csv_output_filename(out_stem)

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

        auto_expand_one = (len(results_bp) == 1)
        for idx, item in enumerate(results_bp):
            n_changed = item.get("changed_count", 0)
            n_total = item.get("total_rows", 0)
            n_prot = item.get("protected_count", 0)
            rev_n = item.get("rev", 0)
            xl_name = item.get("xl_filename", "Billing change Kaif.xlsx")
            csv_name = item.get("csv_filename", "rate_deck_Billing_change_Kaif.csv")
            sum_badges = " • ".join([f"{lbl} ({cnt:,})" for lbl, cnt in item.get("summary_map", [])])

            badge_bg = "#FEF3C7" if n_changed > 0 else "#DCFCE7"
            badge_col = "#92400E" if n_changed > 0 else "#166534"
            badge_txt = f"⚡ {n_changed:,} Changed" if n_changed > 0 else "✅ 0 Changes"

            st.markdown(f"""
            <div style="background: #FFFFFF; border: 1.5px solid #CBD5E1; border-radius: 8px; padding: 10px 14px; margin-bottom: 6px;">
                <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 6px;">
                    <div style="font-weight: 800; color: #0C4A6E; font-size: 0.92rem;">📁 {xl_name}</div>
                    <div style="display: flex; gap: 6px; align-items: center;">
                        <span style="background: {badge_bg}; color: {badge_col}; font-size: 0.72rem; font-weight: 700; padding: 2px 8px; border-radius: 10px;">{badge_txt}</span>
                        <span style="background: #E0F2FE; color: #075985; font-size: 0.72rem; font-weight: 700; padding: 2px 8px; border-radius: 10px;">{n_total:,} Rows</span>
                        <span style="background: #F1F5F9; color: #475569; font-size: 0.72rem; font-weight: 700; padding: 2px 8px; border-radius: 10px;">🛡️ {n_prot:,} Prot</span>
                    </div>
                </div>
                <div style="font-size: 0.74rem; color: #64748B; margin-top: 2px;">
                    Source: {item.get('source_name', '')} • {item.get('elapsed', 0):.2f}s • Date: <b>{item.get('date_applied_label', 'Kept')}</b>{(' • ' + sum_badges) if sum_badges else ''}
                </div>
            </div>
            """, unsafe_allow_html=True)

            c_dl1, c_dl2 = st.columns(2)
            with c_dl1:
                st.download_button(
                    label="📥 Excel (.xlsx)",
                    data=read_disk_bytes(item.get("xl_disk_p")),
                    file_name=xl_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"bp_dl_xl_{idx}_{rev_n}",
                    type="primary",
                    use_container_width=True
                )
            with c_dl2:
                st.download_button(
                    label="📄 CSV (.csv)",
                    data=read_disk_bytes(item.get("csv_disk_p")),
                    file_name=csv_name,
                    mime="text/csv",
                    key=f"bp_dl_csv_{idx}_{rev_n}",
                    use_container_width=True
                )

            preview_rows = item.get("changed_preview", [])
            country_opts = item.get("country_labels", [])
            if preview_rows or country_opts:
                with st.expander(f"📋 View & Customize Billing Changes ({n_changed:,} rows)", expanded=auto_expand_one):
                    base_dp = item.get("base_disk_p")
                    if country_opts and base_dp and os.path.exists(base_dp):
                        c_bp_sel, c_bp_btn = st.columns([3.2, 1.2])
                        with c_bp_sel:
                            chosen_lbls = st.multiselect(
                                "🎯 Destinations Applied (All Selected by Default — Remove any to keep original):",
                                options=country_opts,
                                default=item.get("selected_labels", country_opts),
                                key=f"bp_sel_cntry_{idx}_{rev_n}"
                            )
                        with c_bp_btn:
                            st.write("")
                            st.write("")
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
                        st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)
                        if n_changed > 200:
                            st.caption(f"Showing first 200 of {n_changed:,} changed rows (all {n_changed:,} saved in Excel & CSV).")


# Sidebar already mounted at top

# ----------------- ROUTER DISPATCH -----------------
if active_portal == "👑 Super Admin (Accounts)":
    render_super_admin_accounts_tabs()
    st.stop()

elif active_portal == "⏱️ Billing Portal":
    render_billing_portal_view()
    st.stop()

elif active_portal == "👥 Customer Portal":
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

elif active_portal == "🏢 Vendor Portal":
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
            components.html(f"""
            <script>
                try {{
                    var a = document.createElement('a');
                    a.href = 'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64_str}';
                    a.download = '{fname_dl}';
                    document.body.appendChild(a);
                    a.click();
                }} catch(e) {{}}
            </script>
            """, height=0, width=0)
        except Exception:
            pass


def render_executive_deck_card(idx, item, is_single=False):
    out_name = re.sub(r'\bupdated\b', 'Updated', str(item["filename"]), flags=re.IGNORECASE)
    cached_p = item.get("cached_path") or os.path.join(OUTPUT_DIR, out_name)
    out_bytes = read_disk_bytes(cached_p)
    stats = item.get("stats", {})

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
        date_pill = f'<span style="background: #FEF2F2; color: #DC2626; border: 1.5px solid #F87171; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap; display: inline-block;">🔴 {date_badge_label}</span>'
    elif date_badge_type == "orange":
        date_pill = f'<span style="background: #FFF7ED; color: #EA580C; border: 1.5px solid #FB923C; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap; display: inline-block;">🟠 {date_badge_label}</span>'
    else:
        date_pill = f'<span style="background: #F0FDF4; color: #16A34A; border: 1.5px solid #4ADE80; font-weight: 700; padding: 4px 12px; border-radius: 20px; font-size: 0.82rem; white-space: nowrap; display: inline-block;">🟢 {date_badge_label}</span>'

    mismatches = item.get("mismatches", [])
    has_mm = len(mismatches) > 0

    dedup_chip = (
        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #FEF2F2; border: 1px solid #FECACA; border-radius: 6px;">'
        f'<span style="color: #991B1B; font-weight: 700;">✂️ DUPLICATES REMOVED</span>'
        f'<span style="color: #DC2626; font-weight: 800; font-size: 0.95rem;">{dedup_ex:,}</span>'
        f'</div>'
    ) if dedup_ex > 0 else ""

    prefix_tag = f'<span style="background: #E2E8F0; color: #475569; font-size: 0.72rem; font-weight: 800; padding: 2px 6px; border-radius: 4px; margin-right: 4px;">#{idx+1}</span>' if not is_single else ""
    orig_name = item.get("original_filename") or item.get("vendor_name") or out_name

    with st.container(border=True):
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
                background-color: #FEF3C7 !important;
                border-color: #F59E0B !important;
                color: #78350F !important;
            }}
            </style>
            """, unsafe_allow_html=True)

            c_name, c_mm, c_fix, c_stats, c_date = st.columns([2.3, 1.2, 1.2, 0.8, 1.1])
            with c_name:
                st.markdown(
                    f'<div style="display: flex; align-items: center; gap: 6px; min-height: 38px; font-weight: 700; color: #0C4A6E; font-size: 0.88rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">'
                    f'{prefix_tag}📁 {orig_name}'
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
                    st.markdown(
                        f'<div style="min-width: 250px; font-family: -apple-system, BlinkMacSystemFont, sans-serif;">'
                        f'<div style="font-weight: 700; color: #0C4A6E; font-size: 0.88rem; margin-bottom: 8px; border-bottom: 1.5px solid #E2E8F0; padding-bottom: 6px;">'
                        f'📊 Row Breakdown & QC Stats'
                        f'</div>'
                        f'<div style="display: flex; flex-direction: column; gap: 6px; font-size: 0.82rem;">'
                        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0F9FF; border: 1px solid #BAE6FD; border-radius: 6px;">'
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
                        f'<span style="color: #475569; font-weight: 700;">🚫 NANP (+1)</span>'
                        f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{nanp_ex:,}</span>'
                        f'</div>'
                        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px;">'
                        f'<span style="color: #475569; font-weight: 700;">🚫 RATES TO -1</span>'
                        f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{minus1_ex:,}</span>'
                        f'</div>'
                        f'{dedup_chip}'
                        f'</div>'
                        f'</div>',
                        unsafe_allow_html=True
                    )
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
                    f'{prefix_tag}📁 {orig_name}'
                    f'</div>',
                    unsafe_allow_html=True
                )
            with c_stats:
                with st.popover("📊 Stats ▾", use_container_width=True, key=f"popover_stats_{idx}_{is_single}"):
                    st.markdown(
                        f'<div style="min-width: 250px; font-family: -apple-system, BlinkMacSystemFont, sans-serif;">'
                        f'<div style="font-weight: 700; color: #0C4A6E; font-size: 0.88rem; margin-bottom: 8px; border-bottom: 1.5px solid #E2E8F0; padding-bottom: 6px;">'
                        f'📊 Row Breakdown & QC Stats'
                        f'</div>'
                        f'<div style="display: flex; flex-direction: column; gap: 6px; font-size: 0.82rem;">'
                        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F0F9FF; border: 1px solid #BAE6FD; border-radius: 6px;">'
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
                        f'<span style="color: #475569; font-weight: 700;">🚫 NANP (+1)</span>'
                        f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{nanp_ex:,}</span>'
                        f'</div>'
                        f'<div style="display: flex; justify-content: space-between; align-items: center; padding: 6px 10px; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px;">'
                        f'<span style="color: #475569; font-weight: 700;">🚫 RATES TO -1</span>'
                        f'<span style="color: #0F172A; font-weight: 800; font-size: 0.95rem;">{minus1_ex:,}</span>'
                        f'</div>'
                        f'{dedup_chip}'
                        f'</div>'
                        f'</div>',
                        unsafe_allow_html=True
                    )
            with c_date:
                st.markdown(
                    f'<div style="display: flex; align-items: center; justify-content: flex-end; min-height: 38px;">'
                    f'{date_pill}'
                    f'</div>',
                    unsafe_allow_html=True
                )

        # Download Buttons: Excel (Standardized A to Z) + CSV + Partial
        c_dl1, c_dl2, c_dl3 = st.columns([2.6, 1.2, 1.2])
        with c_dl1:
            st.download_button(
                label=f"📊 Download: {out_name}",
                data=out_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"exec_dl_excel_{idx}_{is_single}",
                type="primary",
                use_container_width=True
            )
        with c_dl2:
            csv_name = item.get("csv_filename") or core_engine.build_csv_output_filename(item.get("vendor_name", out_name))
            cached_csv_p = item.get("cached_csv_path") or os.path.join(OUTPUT_DIR, csv_name)
            csv_data = read_disk_bytes(cached_csv_p)
            st.download_button(
                label="📄 Download CSV",
                data=csv_data,
                file_name=csv_name,
                mime="text/csv",
                key=f"exec_dl_csv_{idx}_{is_single}",
                type="secondary",
                use_container_width=True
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
                use_container_width=True
            )

# Display persistent results AT THE TOP (Never hidden below the fold!)
if st.session_state.processed_results:
    results = st.session_state.processed_results
    elapsed_sec = st.session_state.get("elapsed_time")
    
    st.markdown("---")
    col_hdr, col_clr = st.columns([3.8, 1.2])
    with col_hdr:
        elapsed_badge = f'<span style="background: #DCFCE7; color: #166534; font-weight: 700; font-size: 0.78rem; padding: 2px 10px; border-radius: 12px; border: 1px solid #86EFAC;">⏱️ {elapsed_sec:.2f}s</span>' if elapsed_sec is not None else ""
        st.markdown(
            f'<div style="display: inline-flex; align-items: center; gap: 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 20px; padding: 4px 14px; margin: 2px 0;">'
            f'<span style="font-weight: 700; color: #166534; font-size: 0.88rem;">🎉 {len(results)} Sheet(s) Standardized Successfully</span>'
            f'{elapsed_badge}'
            f'</div>',
            unsafe_allow_html=True
        )
    with col_clr:
        if st.button("🗑️ Clear / Reset", type="secondary", use_container_width=True, key="top_clear_results_btn"):
            curr_u = current_user.get("username", "kaif") if ("current_user" in locals() and isinstance(current_user, dict)) else "kaif"
            clear_user_processed_cache(curr_u)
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
        st.markdown(f"""
        <div style="background: linear-gradient(135deg, #F0F9FF 0%, #E0F2FE 100%); border: 1.5px solid #0E7490; border-radius: 10px; padding: 12px 18px; margin: 10px 0 14px 0;">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
                <span style="font-weight: 800; color: #0C4A6E; font-size: 1.02rem;">
                    📦 Batch Package: All {len(results)} Sheets Standardized ({elapsed_sec:.2f}s)
                </span>
                <span style="background: #0E7490; color: #FFFFFF; font-size: 0.74rem; font-weight: 700; padding: 3px 10px; border-radius: 12px;">
                    BATCH READY
                </span>
            </div>
            <div style="font-size: 0.80rem; color: #475569;">
                Inspect and download individual standardized files below:
            </div>
        </div>
        """, unsafe_allow_html=True)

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

        st.markdown("#### 📁 Standardized Rate Decks & Downloads:")
        for idx, item in enumerate(results):
            render_executive_deck_card(idx, item, is_single=False)
    else:
        item = results[0]
        render_executive_deck_card(0, item, is_single=True)
    st.markdown("---")

if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

# File Uploader in dedicated card
with st.container(border=True):
    st.markdown("""
    <div style="margin-bottom: 6px;">
        <span style="font-size: 1.05rem; font-weight: 700; color: #0F172A;">📁 Upload Vendor Rate Sheet(s)</span>
        <div style="font-size: 0.82rem; color: #64748B;">Supports up to 10 files (.xlsx, .xls, .csv) or ZIP archive (max 500MB)</div>
    </div>
    """, unsafe_allow_html=True)

    uploaded_files = st.file_uploader(
        "Upload Vendor Rate Sheet(s) (Max 10 files or ZIP Archive)",
        type=["xlsx", "xls", "csv", "zip"],
        accept_multiple_files=True,
        key=f"vendor_file_uploader_{st.session_state.uploader_key}",
        label_visibility="collapsed",
        help="Supports .xlsx, .xls, .csv, or .zip archives with multiple sheets."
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
        st.markdown(f"""
        <div style="background: #FFFFFF; border: 1.5px solid #BAE6FD; border-radius: 10px; padding: 12px 16px; margin: 12px 0 14px 0; display: flex; align-items: center; justify-content: space-between; box-shadow: 0 1px 3px rgba(14, 116, 144, 0.05);">
            <div>
                <span style="font-weight: 700; color: #0C4A6E; font-size: 0.96rem;">📁 Batch Configuration ({len(raw_files)} Sheets Loaded)</span>
                <div style="font-size: 0.76rem; color: #64748B;">Enter or confirm Vendor / Trunk Names below. Output filenames update in real-time:</div>
            </div>
            <span style="background: #E0F2FE; color: #0284C7; font-weight: 700; font-size: 0.78rem; padding: 4px 12px; border-radius: 14px; border: 1px solid #BAE6FD;">
                ⚡ {len(raw_files)} Files in Batch
            </span>
        </div>
        """, unsafe_allow_html=True)
    else:
        st.markdown("### 📝 Enter Vendor / Trunk Name")
        st.caption("Customize Vendor / Trunk name for each file. Live final filename preview is shown below:")

    vendor_names = {}
    for idx, (fname, f_content) in enumerate(raw_files):
        clean_stem = os.path.splitext(fname)[0]
        clean_stem = re.sub(r'_\d{8,}.*$', '', clean_stem).strip()
        default_vendor_name = f"Name - {clean_stem}"

        short_fname = fname if len(fname) <= 35 else (fname[:32] + "...")
        c1, c2 = st.columns([1.8, 2.2])
        v_name = c1.text_input(
            f"#{idx+1}: {short_fname}",
            value=default_vendor_name,
            key=f"v_name_input_{st.session_state.uploader_key}_{idx}",
            help=f"Original File: {fname}"
        )
        vendor_names[idx] = v_name
        
        clean_v_name = v_name.strip() if v_name else f"File {idx+1}"
        
        if 'a to z' in clean_v_name.lower():
            preview_filename = f"{clean_v_name} Updated {active_member}.xlsx"
        else:
            preview_filename = f"{clean_v_name} A to Z Updated {active_member}.xlsx"
            
        preview_csv_name = core_engine.build_csv_output_filename(clean_v_name)
        c2.markdown(f"""
        <div style="margin-top: 26px; padding: 6px 12px; background: #F0F9FF; border: 1px solid #BAE6FD; border-radius: 6px; font-family: monospace; font-size: 0.78rem; color: #0C4A6E; line-height: 1.35;">
            <div style="overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">📊 <b>XLSX:</b> <span style="color: #0E7490; font-weight: 600;">{preview_filename}</span></div>
            <div style="overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">📄 <b>CSV:</b> <span style="color: #059669; font-weight: 600;">{preview_csv_name}</span></div>
        </div>
        """, unsafe_allow_html=True)

    st.write("")
    
    # User's explicit requested button name: Proceed for Download
    btn_label = f"⚡ Proceed for Download ({len(raw_files)} Sheets)" if len(raw_files) > 1 else "⚡ Proceed for Download"
    if st.button(btn_label, type="primary", use_container_width=True, key=f"proceed_btn_{st.session_state.uploader_key}"):
        with st.spinner(f"⚡ Processing {len(raw_files)} sheet(s)... Standardizing rows, please wait..."):
            t_start = time.time()
            processed_list = []
            progress_bar = st.progress(0)

            user_dl_dir = os.path.join(os.path.expanduser('~'), 'Downloads')
            kaif_dir = r"C:\Kaif\Standardized_Sheets"
            os.makedirs(kaif_dir, exist_ok=True)

            for f_idx, (fname, f_content) in enumerate(raw_files):
                f_content.seek(0)
                df_raw = None
                xl = None
                try:
                    if fname.lower().endswith(('.xlsx', '.xlsm', '.xls', '.xlsb')):
                        xl = load_excel_safely(f_content, fname)
                        if len(xl.sheet_names) == 1:
                            target_sheet = xl.sheet_names[0]
                        else:
                            best_sheet = None
                            best_score = -9999
                            for s_name in xl.sheet_names:
                                try:
                                    temp_sample = xl.parse(s_name, header=None, nrows=40)
                                    if len(temp_sample) < 2:
                                        continue
                                    _, col_map = core_engine.detect_header_row_and_columns(temp_sample)
                                    score = len(col_map)
                                    if ('dial_code' in col_map or 'dial_code_split' in col_map) and 'rate' in col_map:
                                        score += 25
                                    if 'destination' in col_map:
                                        score += 5
                                    if 'effective_date' in col_map:
                                        score += 5
                                    s_clean = str(s_name).strip().lower()
                                    if any(bad in s_clean for bad in ['a num', 'a-num', 'a_num', 'a number', 'orig', 'cover', 'disclaimer', 'note', 'terms', 'instruction', 'faq', 'log']):
                                        score -= 40
                                    if any(good in s_clean for good in ['pricing', 'rate', 'rates', 'standard', 'prm', 'premium', 'wholesale', 'amendment', 'a to z', 'tariff', 'deck']):
                                        score += 15
                                    if score > best_score:
                                        best_score = score
                                        best_sheet = s_name
                                except Exception:
                                    pass
                            target_sheet = best_sheet if best_sheet is not None else 0
                        df_raw = xl.parse(target_sheet, header=None)
                    elif fname.lower().endswith('.csv'):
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

                df_clean, df_excluded, stats = core_engine.fast_process_dataframe(df_raw, qc_codes, fname)
                del df_raw, df_excluded
                gc.collect()

                user_base = vendor_names.get(f_idx, f"Name - {fname}")
                final_filename = core_engine.build_output_filename(user_base, stats['comments_tag'], active_member)
                final_csv_filename = core_engine.build_csv_output_filename(user_base)

                # Audit billing against master standard & Auto-learn new dial codes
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
                    # Match DD-MM-YYYY, DD.MM.YYYY, DD_MM_YYYY
                    m_dmy = re.search(r'\b([0-3]?\d)[-_.\/]([0-1]?\d)[-_.\/](202\d)\b', filename)
                    if m_dmy:
                        d1, m1, y1 = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
                        if 1 <= m1 <= 12 and 1 <= d1 <= 31:
                            return datetime.date(y1, m1, d1)
                    # Match YYYYMMDD
                    m_ymd = re.search(r'\b(202\d)(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\b', filename)
                    if m_ymd:
                        return datetime.date(int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)))
                    # Match MMDDYYYY (e.g. 11262026) or DDMMYYYY (e.g. 26112026)
                    m_mdy8 = re.search(r'\b(\d{2})(\d{2})(202\d)\b', filename)
                    if m_mdy8:
                        p1, p2, yr = int(m_mdy8.group(1)), int(m_mdy8.group(2)), int(m_mdy8.group(3))
                        if 1 <= p1 <= 12 and 1 <= p2 <= 31:
                            return datetime.date(yr, p1, p2)
                        elif 1 <= p2 <= 12 and 1 <= p1 <= 31:
                            return datetime.date(yr, p2, p1)
                    return None

                eff_date_obj = None
                if '_dt_obj' in df_clean.columns:
                    v_dates = [d.date() if isinstance(d, datetime.datetime) else d for d in df_clean['_dt_obj'] if d is not None and isinstance(d, (datetime.date, datetime.datetime))]
                    if v_dates:
                        future_v_dates = [d for d in v_dates if d > today_dt]
                        if future_v_dates:
                            # 1. Priority to FUTURE dates: Always take latest future effective date
                            eff_date_obj = max(future_v_dates)
                        elif any(d == today_dt for d in v_dates):
                            # 2. Priority to TODAY / Live dates
                            eff_date_obj = today_dt
                        else:
                            # 3. Check filename date: If vendor named file with today's or recent date
                            fn_d = extract_fn_date(fname)
                            if fn_d and fn_d >= max(v_dates):
                                eff_date_obj = fn_d
                            else:
                                # Pick latest date in the sheet (NEVER Counter most_common which picks ancient dates!)
                                eff_date_obj = max(v_dates)

                if not eff_date_obj:
                    fn_d = extract_fn_date(fname)
                    if fn_d:
                        eff_date_obj = fn_d

                date_badge_type = "green"
                date_badge_label = "Live"
                if eff_date_obj:
                    date_display_str = eff_date_obj.strftime("%d-%b-%Y")
                    if eff_date_obj > today_dt:
                        date_badge_type = "red"
                        date_badge_label = f"Future: {date_display_str}"
                    elif eff_date_obj < today_dt:
                        date_badge_type = "orange"
                        date_badge_label = f"Past: {date_display_str}"
                    else:
                        date_badge_type = "green"
                        date_badge_label = f"Live: {date_display_str}"
                else:
                    raw_dates = df_clean['Eff. Date'].dropna().tolist() if 'Eff. Date' in df_clean.columns else []
                    if raw_dates:
                        date_badge_label = f"Date: {raw_dates[0]}"

                excel_bytes = core_engine.generate_target_excel_bytes(df_clean)
                csv_bytes = core_engine.generate_target_csv_bytes(df_clean)
                clean_rows_count = len(df_clean)

                # Guaranteed Instant Auto-Save directly to user's Windows Downloads folder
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

                # Guaranteed Save to OUTPUT_DIR
                cached_path = os.path.join(OUTPUT_DIR, final_filename)
                cached_csv_path = os.path.join(OUTPUT_DIR, final_csv_filename)
                try:
                    with open(cached_path, "wb") as f_out:
                        f_out.write(excel_bytes)
                except Exception:
                    pass
                try:
                    with open(cached_csv_path, "wb") as f_out:
                        f_out.write(csv_bytes)
                except Exception:
                    pass

                # Free byte arrays from memory immediately after saving to disk!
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
                    "has_mismatch": has_mm,
                    "mismatches": mm_list,
                    "mismatch_summary": mm_summary
                })

                progress_bar.progress((f_idx + 1) / len(raw_files))

            t_end = time.time()
            elapsed_sec = round(t_end - t_start, 2)

            st.session_state.batch_zip_xl_path = None
            st.session_state.batch_zip_csv_path = None

            # Log audit trail for Admin view
            now_log_dt = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
            end_time_log = now_log_dt.strftime("%H:%M:%S")
            start_time_log = (now_log_dt - datetime.timedelta(seconds=float(elapsed_sec))).strftime("%H:%M:%S")
            time_range_log = f"{start_time_log} - {end_time_log} ({round(float(elapsed_sec), 1)}s)"

            for p_item in processed_list:
                am.log_processing_activity(
                    username=current_user.get("username", "unknown"),
                    user_name=current_user.get("name", "Unknown"),
                    output_filename=p_item["filename"],
                    vendor_name=p_item.get("vendor_name", ""),
                    clean_rows=p_item["stats"].get("final_clean_rows", p_item.get("rows_count", 0)),
                    qc_excluded=p_item["stats"].get("qc_excluded", 0),
                    elapsed_sec=elapsed_sec,
                    start_time=start_time_log,
                    end_time=end_time_log,
                    time_range=time_range_log
                )

            # Store in session state for this user's browser & disk cache
            st.session_state.pop("cache_cleared", None)
            st.session_state.processed_results = processed_list
            st.session_state.elapsed_time = elapsed_sec
            st.session_state.just_processed = True
            save_user_processed_cache(current_user.get("username", "kaif"), processed_list, elapsed_sec)
            
            # Reset file uploader so next batch starts with a fresh, clean uploader!
            st.session_state.uploader_key += 1
            gc.collect()
            st.rerun()
