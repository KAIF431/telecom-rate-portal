import os
import json
import time
import hmac
import struct
import base64
import random
import secrets
import smtplib
import hashlib
import datetime
from email.mime.text import MIMEText

DB_FILE = os.path.join(os.path.dirname(__file__), "users_db.json")
OTP_CACHE_FILE = os.path.join(os.path.dirname(__file__), "email_otp_cache.json")
SMTP_CONFIG_FILE = os.path.join(os.path.dirname(__file__), "smtp_config.json")
HISTORY_FILE = os.path.join(os.path.dirname(__file__), "processing_history.json")
TOKEN_STORE_FILE = os.path.join(os.path.dirname(__file__), "session_tokens.json")
REVOKED_TOKENS_FILE = os.path.join(os.path.dirname(__file__), "revoked_tokens.json")
SERVER_SESSION_FILE = os.path.join(os.path.dirname(__file__), "server_sessions.json")
USED_TOTP_FILE = os.path.join(os.path.dirname(__file__), "used_totp.json")

def hash_token(token):
    return hashlib.sha256(str(token).strip().encode("utf-8")).hexdigest()

def _ua_fingerprint(user_agent: str) -> str:
    ua = str(user_agent or "").strip().lower()
    return hashlib.sha256(ua.encode("utf-8")).hexdigest()[:16] if ua else ""


def save_server_session(token, user_info, ttl_seconds=8*3600, user_agent=""):
    if not token or not user_info:
        return
    th = hash_token(token)
    exp = time.time() + ttl_seconds
    ua_fp = _ua_fingerprint(user_agent)
    try:
        data = {}
        if os.path.exists(SERVER_SESSION_FILE):
            with open(SERVER_SESSION_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
        now = time.time()
        # Clean expired sessions
        data = {k: v for k, v in data.items() if v.get("exp", 0) > now}
        data[th] = {"user": user_info, "exp": exp, "ua_fp": ua_fp}
        with open(SERVER_SESSION_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass

def get_server_session_user(token, user_agent=""):
    return None  # [auth-stability-patch v1] legacy file-based sessions disabled
    if not token:
        return None
    if is_token_revoked(token):
        return None
    th = hash_token(token)
    req_ua_fp = _ua_fingerprint(user_agent)
    try:
        if os.path.exists(SERVER_SESSION_FILE):
            with open(SERVER_SESSION_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            entry = data.get(th)
            if entry:
                if time.time() < entry.get("exp", 0):
                    stored_ua = entry.get("ua_fp", "")
                    if stored_ua and req_ua_fp and stored_ua != req_ua_fp:
                        return None
                    return entry.get("user")
                else:
                    del data[th]
                    with open(SERVER_SESSION_FILE, "w", encoding="utf-8") as f:
                        json.dump(data, f, indent=2)
    except Exception:
        pass
    # Fallback to stateless HMAC verification if legacy token
    return verify_session_token(token, user_agent=user_agent)


def revoke_all_sessions():
    """Revokes all active server & file-based sessions across all users immediately."""
    for p in (SERVER_SESSION_FILE, TOKEN_STORE_FILE):
        try:
            with open(p, "w", encoding="utf-8") as f:
                json.dump({}, f)
        except Exception:
            pass
    return True

def delete_server_session(token):
    if not token:
        return
    th = hash_token(token)
    try:
        if os.path.exists(SERVER_SESSION_FILE):
            with open(SERVER_SESSION_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if th in data:
                del data[th]
                with open(SERVER_SESSION_FILE, "w", encoding="utf-8") as f:
                    json.dump(data, f, indent=2)
    except Exception:
        pass

def is_totp_replayed(username, code):
    try:
        if os.path.exists(USED_TOTP_FILE):
            with open(USED_TOTP_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            key = f"{str(username).lower()}:{str(code).strip()}"
            ts = data.get(key, 0)
            if time.time() - ts < 35:
                return True
    except Exception:
        pass
    return False

def mark_totp_used(username, code):
    try:
        data = {}
        if os.path.exists(USED_TOTP_FILE):
            with open(USED_TOTP_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
        now = time.time()
        # Clean older than 5 minutes
        data = {k: v for k, v in data.items() if now - v < 300}
        data[f"{str(username).lower()}:{str(code).strip()}"] = now
        with open(USED_TOTP_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2)
    except Exception:
        pass

def is_token_revoked(token):
    if not token:
        return False
    try:
        if os.path.exists(REVOKED_TOKENS_FILE):
            with open(REVOKED_TOKENS_FILE, "r", encoding="utf-8") as f:
                revoked = json.load(f)
            return str(token).strip() in revoked
    except Exception:
        pass
    return False

ADMIN_EMAIL = "kaifofficial4@gmail.com"
MASTER_ADMIN_USERNAME = "kaif"
MASTER_TOTP_SECRET = "XCASLSAZCIRXLXFV"

HMAC_SESSION_SECRET = os.environ.get("SESSION_HMAC_SECRET") or secrets.token_hex(32)  # [auth-stability-patch v1] no hard-coded secret in repo

def get_device_fingerprint(user_agent=""):
    ua_part = str(user_agent).strip()[:80]
    return hashlib.sha256(ua_part.encode()).hexdigest()[:16]

def create_session_token(username, user_agent="", client_ip="", days_valid=30):
    """Generates a clean, URL-safe alphanumeric HEX token cryptographically locked to browser User-Agent."""
    exp_timestamp = int(time.time()) + (days_valid * 86400)
    fp_hash = get_device_fingerprint(user_agent)
    payload = f"{username.strip().lower()}:{exp_timestamp}:{fp_hash}"
    sig = hmac.new(HMAC_SESSION_SECRET.encode(), payload.encode(), hashlib.sha256).hexdigest()
    raw = f"{payload}:{sig}"
    return raw.encode("utf-8").hex()

def verify_session_token(token_str, user_agent="", client_ip=""):
    """Stateless verification with strict browser platform validation (blocks access from other devices)."""
    if not token_str:
        return None
    if is_token_revoked(token_str):
        return None
    try:
        if isinstance(token_str, (list, tuple)):
            token_str = token_str[0]
        token_str = str(token_str).strip()
        raw = None
        # 1. Try Hex first
        try:
            raw = bytes.fromhex(token_str).decode("utf-8")
        except Exception:
            pass
        # 2. Try Base64 fallback
        if not raw:
            try:
                padded = token_str + "=" * (-len(token_str) % 4)
                raw = base64.urlsafe_b64decode(padded.encode()).decode("utf-8")
            except Exception:
                pass
        if not raw or ":" not in raw:
            return None
        parts = raw.split(":")
        
        # 4-part device-locked token
        if len(parts) == 4:
            username, exp_str, fp_hash, sig = parts
            exp_timestamp = int(exp_str)
            if time.time() > exp_timestamp:
                return None
            payload = f"{username}:{exp_str}:{fp_hash}"
            expected_sig = hmac.new(HMAC_SESSION_SECRET.encode(), payload.encode(), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(sig, expected_sig):
                return None
            # Validate device fingerprint if user_agent is present
            if user_agent:
                cur_fp = get_device_fingerprint(user_agent)
                if not hmac.compare_digest(fp_hash, cur_fp):
                    return None
        # Legacy 3-part token
        elif len(parts) == 3:
            username, exp_str, sig = parts
            exp_timestamp = int(exp_str)
            if time.time() > exp_timestamp:
                return None
            payload = f"{username}:{exp_str}"
            expected_sig = hmac.new(HMAC_SESSION_SECRET.encode(), payload.encode(), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(sig, expected_sig):
                return None
        else:
            return None
        
        db = load_db()
        users = db.get("users", {})
        u = username.lower()
        if u in users:
            u_info = users[u]
            if u_info.get("status") == "active":
                return {
                    "username": u_info["username"],
                    "name": u_info.get("name", u_info["username"].capitalize()),
                    "role": u_info.get("role", "user"),
                    "email": u_info.get("email", ""),
                    "avatar": u_info.get("avatar") or get_user_avatar(u_info["username"]),
                    "session_expiry": datetime.datetime.fromtimestamp(exp_timestamp).isoformat()
                }
    except Exception:
        pass
    return None

# --- Isolated Per-Browser Session Management ---
def register_session(token, user_info):
    try:
        store = {}
        if os.path.exists(TOKEN_STORE_FILE):
            with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
                store = json.load(f)
        store[token] = user_info
        with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
            json.dump(store, f, indent=2)
    except Exception:
        pass

def get_session_user(token, user_agent="", client_ip=""):
    if not token:
        return None
    # 1. Stateless cryptographic token verification with platform binding
    stateless_user = verify_session_token(token, user_agent=user_agent, client_ip=client_ip)
    if stateless_user:
        return stateless_user

    # 2. Fallback to file-based store
    try:
        if os.path.exists(TOKEN_STORE_FILE):
            with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
                store = json.load(f)
            user_info = store.get(token)
            if user_info and not is_session_expired(user_info.get("session_expiry")):
                if not user_info.get("avatar"):
                    user_info["avatar"] = get_user_avatar(user_info.get("username"))
                return user_info
            elif user_info:
                del store[token]
                with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
                    json.dump(store, f, indent=2)
    except Exception:
        pass
    return None

def destroy_session(token):
    if not token:
        return
    try:
        revoked = {}
        if os.path.exists(REVOKED_TOKENS_FILE):
            with open(REVOKED_TOKENS_FILE, "r", encoding="utf-8") as f:
                revoked = json.load(f)
        revoked[str(token).strip()] = int(time.time())
        now = int(time.time())
        revoked = {k: v for k, v in revoked.items() if now - v < 35 * 86400}
        with open(REVOKED_TOKENS_FILE, "w", encoding="utf-8") as f:
            json.dump(revoked, f)
    except Exception:
        pass
    try:
        if os.path.exists(TOKEN_STORE_FILE):
            with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
                store = json.load(f)
            if token in store:
                del store[token]
                with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
                    json.dump(store, f, indent=2)
    except Exception:
        pass

# --- TOTP (Authy / Google Authenticator RFC 6238) ---
def gen_totp_secret():
    b32_chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567'
    return ''.join(random.choice(b32_chars) for _ in range(16))

def hash_password(password: str, salt: str = None) -> str:
    """Salted PBKDF2-SHA256 password hash (120,000 iterations)."""
    s = salt or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", str(password).encode("utf-8"), s.encode("utf-8"), 120000).hex()
    return f"pbkdf2_sha256${s}${dk}"


def verify_password(password: str, user_info: dict) -> bool:
    """Constant-time password verification supporting pbkdf2_sha256, legacy salt:sha256, or legacy plaintext."""
    if not isinstance(user_info, dict) or not password:
        return False
    ph = str(user_info.get("password_hash") or "").strip()
    if ph.startswith("pbkdf2_sha256$"):
        parts = ph.split("$", 2)
        if len(parts) == 3:
            _, salt, expected_hex = parts
            actual = hashlib.pbkdf2_hmac("sha256", str(password).encode("utf-8"), salt.encode("utf-8"), 120000).hex()
            return hmac.compare_digest(actual, expected_hex)
    elif ":" in ph:
        salt, expected_hex = ph.split(":", 1)
        actual = hashlib.sha256((salt + str(password)).encode("utf-8")).hexdigest()
        return hmac.compare_digest(actual, expected_hex)
    legacy_pw = user_info.get("password")
    if legacy_pw:
        return hmac.compare_digest(str(password), str(legacy_pw))
    return False


def get_master_totp_secret():
    """Reads Master Authy TOTP secret from environment/st.secrets FIRST; never relies on users_db.json plaintext."""
    env_val = os.environ.get("MASTER_TOTP_SECRET", "").strip()
    if env_val:
        return env_val
    try:
        import streamlit as st
        sec_val = str(st.secrets.get("MASTER_TOTP_SECRET", "")).strip()
        if sec_val:
            return sec_val
    except Exception:
        pass
    return MASTER_TOTP_SECRET

def get_totp_token(secret, intervals_no=None):
    if intervals_no is None:
        intervals_no = int(time.time()) // 30
    try:
        key = base64.b32decode(secret, True)
        msg = struct.pack('>Q', intervals_no)
        h = hmac.new(key, msg, hashlib.sha1).digest()
        o = h[19] & 15
        h = (struct.unpack('>I', h[o:o+4])[0] & 0x7fffffff) % 1000000
        return f"{h:06d}"
    except Exception:
        return "000000"

def verify_totp(secret, token, window=1):
    if not token or len(str(token).strip()) != 6:
        return False
    current = int(time.time()) // 30
    for i in range(-window, window + 1):
        if get_totp_token(secret, current + i) == str(token).strip():
            return True
    return False

def get_totp_uri(username, secret, issuer="RateStandardizer"):
    return f"otpauth://totp/{issuer}:{username}?secret={secret}&issuer={issuer}"

# --- Weekly Monday Session Management ---
def get_next_monday_expiry():
    now = datetime.datetime.now()
    days_until_monday = (7 - now.weekday()) % 7
    if days_until_monday == 0:
        days_until_monday = 7
    next_monday = (now + datetime.timedelta(days=days_until_monday)).replace(hour=0, minute=0, second=0, microsecond=0)
    return next_monday.isoformat()

def is_session_expired(expiry_iso):
    if not expiry_iso:
        return True
    try:
        exp = datetime.datetime.fromisoformat(expiry_iso)
        return datetime.datetime.now() >= exp
    except Exception:
        return True

# --- Database Initialization & Management ---
def init_db():
    if not os.path.exists(DB_FILE):
        default_db = {
            "users": {
                "kaif": {
                    "username": "kaif",
                    "name": "Kaif",
                    "password_hash": hash_password("ratesadmin@431"),
                    "role": "super_admin",
                    "email": ADMIN_EMAIL,
                    "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "status": "active"
                }
            },
            "reset_requests": []
        }
        with open(DB_FILE, "w", encoding="utf-8") as f:
            json.dump(default_db, f, indent=2)
    else:
        try:
            with open(DB_FILE, "r", encoding="utf-8") as f:
                db = json.load(f)
            updated = False
            for u, data in db.get("users", {}).items():
                if not isinstance(data, dict):
                    continue
                # Migrate legacy plaintext passwords -> salted PBKDF2-SHA256 & strip plaintext secrets
                if "password" in data:
                    if data["password"] and not str(data.get("password_hash") or "").startswith("pbkdf2_sha256$"):
                        data["password_hash"] = hash_password(data["password"])
                    del data["password"]
                    updated = True
                if "totp_secret" in data:
                    del data["totp_secret"]
                    updated = True
                if not data.get("password_hash"):
                    data["password_hash"] = hash_password("admin123")
                    updated = True
                if u == "kaif":
                    if data.get("email") != ADMIN_EMAIL or data.get("role") != "super_admin":
                        data["email"] = ADMIN_EMAIL
                        data["role"] = "super_admin"
                        updated = True
            if updated:
                with open(DB_FILE, "w", encoding="utf-8") as f:
                    json.dump(db, f, indent=2)
        except Exception:
            pass

def load_db():
    init_db()
    try:
        with open(DB_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        init_db()
        with open(DB_FILE, "r", encoding="utf-8") as f:
            return json.load(f)

def save_db(data):
    clean = dict(data) if isinstance(data, dict) else {"users": {}, "reset_requests": []}
    for _, rec in (clean.get("users") or {}).items():
        if isinstance(rec, dict):
            rec.pop("password", None)
            rec.pop("totp_secret", None)
    _tmp_db = DB_FILE + ".tmp." + str(os.getpid())  # [auth-stability-patch v1] atomic write
    with open(_tmp_db, "w", encoding="utf-8") as f:
        json.dump(clean, f, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(_tmp_db, DB_FILE)

# --- 2-Step Login Workflow ---
def verify_credentials(username, password):
    db = load_db()
    u = username.strip().lower()
    users = db.get("users", {})
    
    # Flexible username matching (supports "arhama", "v_arhama", "aliba", "v_aliba", "kaif")
    matched_key = None
    if u in users:
        matched_key = u
    elif u.startswith("v_") and u[2:] in users:
        matched_key = u[2:]
    elif f"v_{u}" in users:
        matched_key = f"v_{u}"
    else:
        clean_u = u.replace("v_", "")
        for k, v in users.items():
            clean_k = k.lower().replace("v_", "")
            if clean_k == clean_u or v.get("name", "").strip().lower() == clean_u or v.get("name", "").strip().lower() == u:
                matched_key = k
                break

    if not matched_key:
        return False, "Username not found. Please verify spelling."
    
    user_info = users[matched_key]
    if user_info.get("status") != "active":
        return False, "This account is inactive. Please contact Administrator."
    
    if verify_password(password, user_info):
        return True, {
            "username": user_info.get("username", matched_key),
            "name": user_info.get("name", matched_key.capitalize()),
            "role": user_info.get("role", "user"),
            "email": user_info.get("email", ""),
            "avatar": user_info.get("avatar") or get_user_avatar(matched_key),
        }
    else:
        return False, "Incorrect password. Please try again."

def complete_totp_login(user_info, totp_code, client_ip="", user_agent=""):
    username = user_info["username"].lower()
    clean_code = str(totp_code).strip()
    
    # 1. Reject replayed TOTP codes
    if is_totp_replayed(username, clean_code):
        return False, "This 2FA code was already used. Please wait for the next 30-second code on Authy."

    master_secret = get_master_totp_secret()
    
    # Verify strictly against Master Authy secret (from st.secrets / env)
    if verify_totp(master_secret, clean_code):
        mark_totp_used(username, clean_code)
        token = secrets.token_urlsafe(32)
        expiry = (datetime.datetime.now() + datetime.timedelta(hours=8)).isoformat()
        session_data = {
            "token": token,
            "username": user_info["username"],
            "name": user_info["name"],
            "role": user_info["role"],
            "email": user_info.get("email", ""),
            "avatar": user_info.get("avatar", ""),
            "session_expiry": expiry
        }
        # Store in server store: sha256(token) -> {user, exp, ua_fp} TTL 8h
        pass  # [auth-stability-patch v1] file-based server session disabled; auth_gate owns sessions
        return True, session_data
    else:
        return False, "Invalid 6-digit Authy code. Please check Admin's Authy app."

# --- User Management (Admin Power) ---
def create_user(username, name, password, role="user", email=""):
    db = load_db()
    u = username.strip().lower()
    if not u or not password:
        return False, "Both Username and Password are required."
    if u in db.get("users", {}):
        return False, f"User '{u}' already exists."
    
    db["users"][u] = {
        "username": u,
        "name": name.strip() if name else u.capitalize(),
        "password_hash": hash_password(password.strip()),
        "role": role if role in ["super_admin", "admin", "user"] else "user",
        "email": email.strip(),
        "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "status": "active"
    }
    save_db(db)
    return True, f"User '{u}' created successfully with Admin's shared Authy 2FA."

def update_user_role(username, new_role):
    """Allows Super Admin to update the role of any user."""
    db = load_db()
    u = username.strip().lower()
    if u not in db.get("users", {}):
        return False, "User not found."
    if new_role not in ["super_admin", "admin", "user"]:
        return False, "Invalid role. Must be 'super_admin', 'admin', or 'user'."
    db["users"][u]["role"] = new_role
    save_db(db)
    try:
        if os.path.exists(TOKEN_STORE_FILE):
            with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
                store = json.load(f)
            for tok, uinfo in store.items():
                if uinfo.get("username") == u:
                    uinfo["role"] = new_role
            with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
                json.dump(store, f, indent=2)
    except Exception:
        pass
    return True, f"Role updated to '{new_role}' for '{u}'."

def update_password(username, new_password):
    db = load_db()
    u = username.strip().lower()
    if u not in db.get("users", {}):
        return False, "User not found."
    if not new_password or len(new_password.strip()) < 3:
        return False, "Password must be at least 3 characters."
    
    db["users"][u]["password_hash"] = hash_password(new_password.strip())
    db["users"][u].pop("password", None)
    db["users"][u].pop("totp_secret", None)
    # Resolve any pending reset request
    db["reset_requests"] = [r for r in db.get("reset_requests", []) if r.get("username") != u]
    save_db(db)
    return True, f"Password updated successfully for '{u}'."

def update_user_name(username, new_name):
    """Allows Admin to edit the display / full name of any user or Admin themselves."""
    db = load_db()
    u = username.strip().lower()
    if u not in db.get("users", {}):
        return False, "User not found."
    if not new_name or not new_name.strip():
        return False, "Name cannot be empty."
    
    clean_name = new_name.strip()
    db["users"][u]["name"] = clean_name
    save_db(db)
    
    # Also update any active session token matching this user
    try:
        if os.path.exists(TOKEN_STORE_FILE):
            with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
                store = json.load(f)
            for tok, uinfo in store.items():
                if uinfo.get("username") == u:
                    uinfo["name"] = clean_name
            with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
                json.dump(store, f, indent=2)
    except Exception:
        pass
        
    return True, f"Name updated to '{clean_name}' for user '{u}'."

def delete_user(username):
    db = load_db()
    u = username.strip().lower()
    if u == "kaif":
        return False, "Master Admin account ('kaif') is protected and cannot be deleted."
    if u in db.get("users", {}):
        del db["users"][u]
        save_db(db)
        
        # Invalidate active session tokens for deleted user
        try:
            if os.path.exists(TOKEN_STORE_FILE):
                with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
                    store = json.load(f)
                store = {k: v for k, v in store.items() if (v.get("username") or "").strip().lower() != u}
                with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
                    json.dump(store, f, indent=2)
        except Exception:
            pass
        return True, f"User account '{u}' has been permanently deleted."
    return False, "User not found."

def get_all_users():
    db = load_db()
    return db.get("users", {})

# --- Profile Avatar Management ---
AVAILABLE_AVATARS = [
    # 🧕 15 Female, Hijab & Niqab Avatars (Arhama, Aliba & Girls)
    {"id": "avatar_niqab_classic.png", "title": "1. Classic Black Niqab", "category": "Female & Hijab", "badge": "Arhama Default"},
    {"id": "avatar_hijab_niqab_dark.png", "title": "2. Dark Niqab Veil", "category": "Female & Hijab", "badge": "Aliba Default"},
    {"id": "avatar_hijab_bw_art.png", "title": "3. Floral Art Silhouette", "category": "Female & Hijab", "badge": "Art Style"},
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
    {"id": "avatar_man_glasses.png", "title": "16. Bearded Specs (Kaif)", "category": "Male & Executive", "badge": "Kaif Default"},
    {"id": "avatar_cartoon_beard_suit.png", "title": "17. Suit & Beard", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_bearded_specs.png", "title": "18. Executive Specs", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_young_man.png", "title": "19. Young Casual", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_blonde_glasses.png", "title": "20. Blonde Specs", "category": "Male & Executive", "badge": ""},
    {"id": "avatar_cartoon_teen_brown_hair.png", "title": "21. Brown Hair Casual", "category": "Male & Executive", "badge": ""}
]

def get_user_avatar(username):
    """Returns the avatar filename for username with intelligent fallback defaults."""
    try:
        db = load_db()
        u = (str(username) if username else "").strip().lower()
        user = db.get("users", {}).get(u, {})
        av = user.get("avatar")
        if av:
            return av
        if "kaif" in u:
            return "avatar_man_glasses.png"
        elif "arhama" in u:
            return "avatar_niqab_classic.png"
        elif "aliba" in u:
            return "avatar_hijab_niqab_dark.png"
        return "avatar_man_glasses.png"
    except Exception:
        return "avatar_man_glasses.png"

def update_user_avatar(username, avatar_filename):
    """Updates user avatar in database and updates any active session store entries."""
    db = load_db()
    u = (str(username) if username else "").strip().lower()
    if u not in db.get("users", {}):
        return False, "User not found."
    db["users"][u]["avatar"] = avatar_filename
    save_db(db)
    
    for store_file in (TOKEN_STORE_FILE, SERVER_SESSION_FILE):
        try:
            if os.path.exists(store_file):
                with open(store_file, "r", encoding="utf-8") as f:
                    store = json.load(f)
                changed = False
                for tok, entry in store.items():
                    if isinstance(entry, dict) and "user" in entry and isinstance(entry["user"], dict):
                        if str(entry["user"].get("username", "")).strip().lower() == u:
                            entry["user"]["avatar"] = avatar_filename
                            changed = True
                    elif isinstance(entry, dict) and str(entry.get("username", "")).strip().lower() == u:
                        entry["avatar"] = avatar_filename
                        changed = True
                if changed:
                    with open(store_file, "w", encoding="utf-8") as f:
                        json.dump(store, f, indent=2)
        except Exception:
            pass
    return True, f"Avatar updated successfully for '{u}'."

# --- Password Reset Option 1: Request to Admin ---
def request_password_reset(username, note=""):
    db = load_db()
    u = username.strip().lower()
    if u not in db.get("users", {}):
        return False, "This username is not registered."
    
    reqs = db.get("reset_requests", [])
    for r in reqs:
        if r.get("username") == u and r.get("status") == "pending":
            return True, "A password reset request for this user is already pending with Admin."
            
    reqs.append({
        "username": u,
        "name": db["users"][u].get("name", u),
        "current_password": db["users"][u].get("password", ""),
        "requested_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "note": note.strip(),
        "status": "pending"
    })
    db["reset_requests"] = reqs
    save_db(db)
    return True, "Password reset request submitted to Admin successfully."

def get_pending_reset_requests():
    db = load_db()
    return [r for r in db.get("reset_requests", []) if r.get("status") == "pending"]

def dismiss_reset_request(username):
    db = load_db()
    u = username.strip().lower()
    db["reset_requests"] = [r for r in db.get("reset_requests", []) if r.get("username") != u]
    save_db(db)
    return True

# --- Password Reset Option 2: Email OTP to kaifofficial4@gmail.com ---
def send_email_via_smtp(to_email, subject, body):
    """Sends email if SMTP config exists, otherwise returns False."""
    if os.path.exists(SMTP_CONFIG_FILE):
        try:
            with open(SMTP_CONFIG_FILE, "r") as f:
                cfg = json.load(f)
            sender = cfg.get("sender_email")
            pw = cfg.get("app_password")
            if sender and pw:
                msg = MIMEText(body)
                msg["Subject"] = subject
                msg["From"] = sender
                msg["To"] = to_email
                with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
                    server.login(sender, pw)
                    server.send_message(msg)
                return True
        except Exception:
            pass
    return False

def generate_email_otp(username):
    db = load_db()
    u = username.strip().lower()
    if u not in db.get("users", {}):
        return False, "This username is not registered.", None
    
    otp = f"{random.randint(100000, 999999)}"
    expiry = (datetime.datetime.now() + datetime.timedelta(minutes=15)).isoformat()
    
    cache = {
        "username": u,
        "otp": otp,
        "expiry": expiry,
        "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "target_email": ADMIN_EMAIL
    }
    with open(OTP_CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2)
    
    # Try sending via SMTP to kaifofficial4@gmail.com
    subject = f"Password Reset OTP for User: {u}"
    body = f"Hello Kaif,\n\nUser '{u}' has requested a password reset on Rate Standardizer Portal.\n\nOTP Code: {otp}\nValid for: 15 minutes.\n\nIf this was not requested, please ignore."
    send_email_via_smtp(ADMIN_EMAIL, subject, body)
    
    return True, f"OTP has been dispatched to {ADMIN_EMAIL}. Enter the code below to reset password.", otp

def verify_email_otp(username, entered_otp):
    if not os.path.exists(OTP_CACHE_FILE):
        return False, "No active OTP found. Please click 'Send OTP' first."
    try:
        with open(OTP_CACHE_FILE, "r", encoding="utf-8") as f:
            cache = json.load(f)
        
        u = username.strip().lower()
        if cache.get("username") != u:
            return False, "OTP mismatch. This OTP was generated for another user."
        
        exp = datetime.datetime.fromisoformat(cache.get("expiry"))
        if datetime.datetime.now() > exp:
            return False, "OTP has expired. Please request a new OTP."
        
        if str(cache.get("otp")).strip() == str(entered_otp).strip():
            return True, "OTP verified successfully!"
        else:
            return False, "Invalid OTP. Please check and try again."
    except Exception as e:
        return False, f"OTP verification error: {e}"

def get_last_active_otp():
    """Helper for Admin to view current active OTP in dashboard."""
    if os.path.exists(OTP_CACHE_FILE):
        try:
            with open(OTP_CACHE_FILE, "r", encoding="utf-8") as f:
                cache = json.load(f)
            exp = datetime.datetime.fromisoformat(cache.get("expiry"))
            if datetime.datetime.now() <= exp:
                return cache
        except Exception:
            pass
    return None

OUTPUT_DIR = os.path.join(os.path.dirname(__file__), "generated_output")

# --- Strict 7-Day Auto-Retention Policy ---
def prune_history_older_than_days(days=7):
    """
    Strict 7-Day Retention Policy:
    Automatically deletes rate sheet records and their physical files from disk
    once they are older than 7 days (168 hours).
    Example: Sheet uploaded on the 11th stays until the 18th, and is deleted on the 18th/19th.
    """
    try:
        if not os.path.exists(HISTORY_FILE):
            return []
        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
            history = json.load(f)
        if not history:
            return []

        now_ist = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
        cutoff_dt = now_ist - datetime.timedelta(days=days)

        kept_history = []
        expired_files = []

        for entry in history:
            ts_str = entry.get("timestamp", "")
            entry_dt = None
            if ts_str:
                try:
                    entry_dt = datetime.datetime.strptime(str(ts_str).strip()[:19], "%Y-%m-%d %H:%M:%S")
                except Exception:
                    try:
                        entry_dt = datetime.datetime.strptime(str(ts_str).strip()[:10], "%Y-%m-%d")
                    except Exception:
                        pass
            
            if entry_dt is not None:
                if entry_dt >= cutoff_dt:
                    kept_history.append(entry)
                else:
                    # Older than 7 days: expired!
                    out_f = entry.get("output_filename")
                    if out_f:
                        expired_files.append(out_f)
            else:
                kept_history.append(entry)

        # Delete expired physical files from OUTPUT_DIR
        for fn in expired_files:
            try:
                p_xl = os.path.join(OUTPUT_DIR, fn)
                if os.path.exists(p_xl):
                    os.remove(p_xl)
            except Exception:
                pass
            try:
                csv_fn = fn.rsplit(".", 1)[0] + ".csv"
                p_csv = os.path.join(OUTPUT_DIR, csv_fn)
                if os.path.exists(p_csv):
                    os.remove(p_csv)
            except Exception:
                pass

        if len(kept_history) != len(history):
            with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                json.dump(kept_history, f, indent=2)

        return kept_history
    except Exception:
        return []

# --- User Activity & Processing Audit Trail ---
def log_processing_activity(username, user_name, output_filename, vendor_name, clean_rows, qc_excluded, elapsed_sec, start_time=None, end_time=None, time_range=None):
    """Logs each rate sheet standardization event for Admin audit with start and end times."""
    try:
        history = []
        if os.path.exists(HISTORY_FILE):
            try:
                with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                    history = json.load(f)
            except Exception:
                history = []
        
        now_ist = datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)
        end_str = end_time or now_ist.strftime("%H:%M:%S")
        start_str = start_time or (now_ist - datetime.timedelta(seconds=float(elapsed_sec))).strftime("%H:%M:%S")
        range_str = time_range or f"{start_str} - {end_str} ({round(float(elapsed_sec), 1)}s)"

        entry = {
            "timestamp": now_ist.strftime("%Y-%m-%d %H:%M:%S"),
            "start_time": start_str,
            "end_time": end_str,
            "time_range": range_str,
            "username": username,
            "user_name": user_name,
            "vendor_name": vendor_name,
            "output_filename": output_filename,
            "clean_rows": clean_rows,
            "qc_excluded": qc_excluded,
            "elapsed_sec": round(float(elapsed_sec), 2)
        }
        history.insert(0, entry)
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(history, f, indent=2)
    except Exception:
        pass

def enforce_seven_day_retention(days=7):
    return prune_history_older_than_days(days)

def get_processing_history(days=None):
    """Returns all logged processing events, newest first. Automatically purges entries > 7 days."""
    try:
        prune_history_older_than_days(7)
        if not os.path.exists(HISTORY_FILE):
            return []
        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
            history = json.load(f)
        return history if isinstance(history, list) else []
    except Exception as e:
        return []

def clear_processing_history():
    """Allows Admin to reset or clear the audit log."""
    try:
        if os.path.exists(HISTORY_FILE):
            os.remove(HISTORY_FILE)
            return True
    except Exception:
        pass
    return False
