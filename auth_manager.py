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
import logging
from email.mime.text import MIMEText

_log = logging.getLogger(__name__)

DB_FILE = os.path.join(os.path.dirname(__file__), "users_db.json")
OTP_CACHE_FILE = os.path.join(os.path.dirname(__file__), "email_otp_cache.json")
SMTP_CONFIG_FILE = os.path.join(os.path.dirname(__file__), "smtp_config.json")
TOKEN_STORE_FILE = os.path.join(os.path.dirname(__file__), "session_tokens.json")
SERVER_SESSION_FILE = os.path.join(os.path.dirname(__file__), "server_sessions.json")
USED_TOTP_FILE = os.path.join(os.path.dirname(__file__), "used_totp.json")


def _atomic_write_json(path, data, indent=2):
    """Writes JSON to a temp file then os.replace()s it, so readers never see a half-written file."""
    tmp = path + ".tmp." + str(os.getpid())
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=indent)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, path)
    except Exception:
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
        raise


def get_server_session_user(token, user_agent=""):
    return None  # [auth-stability-patch v1] legacy file-based sessions disabled


def revoke_all_sessions():
    """Revokes all active server & file-based sessions across all users immediately."""
    for p in (SERVER_SESSION_FILE, TOKEN_STORE_FILE):
        if os.path.exists(p):
            try:
                _atomic_write_json(p, {}, indent=None)
            except Exception:
                _log.warning("Could not clear session store %s", p, exc_info=True)
    return True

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
        _atomic_write_json(USED_TOTP_FILE, data)
    except Exception:
        _log.warning("Could not record used TOTP code", exc_info=True)

ADMIN_EMAIL = "kaifofficial4@gmail.com"
MASTER_TOTP_SECRET = "XCASLSAZCIRXLXFV"

# --- TOTP (Authy / Google Authenticator RFC 6238) ---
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
        _atomic_write_json(DB_FILE, default_db)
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
                _atomic_write_json(DB_FILE, db)
        except Exception:
            _log.warning("Could not migrate users database", exc_info=True)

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
            _atomic_write_json(TOKEN_STORE_FILE, store)
    except Exception:
        _log.warning("Could not update role in session token store", exc_info=True)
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
            _atomic_write_json(TOKEN_STORE_FILE, store)
    except Exception:
        _log.warning("Could not update name in session token store", exc_info=True)
        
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
                _atomic_write_json(TOKEN_STORE_FILE, store)
        except Exception:
            _log.warning("Could not remove deleted user from session token store", exc_info=True)
        return True, f"User account '{u}' has been permanently deleted."
    return False, "User not found."

def get_all_users():
    db = load_db()
    return db.get("users", {})

def get_user_avatar(username):
    """Returns optional user profile attribute if present."""
    try:
        db = load_db()
        u = (str(username) if username else "").strip().lower()
        return str(db.get("users", {}).get(u, {}).get("avatar") or "")
    except Exception:
        return ""

def update_user_avatar(username, avatar_filename):
    """Updates optional cosmetic attribute in database."""
    db = load_db()
    u = (str(username) if username else "").strip().lower()
    if u not in db.get("users", {}):
        return False, "User not found."
    db["users"][u]["avatar"] = avatar_filename
    save_db(db)
    return True, f"Profile updated successfully for '{u}'."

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
            _log.warning("Password reset OTP email could not be sent", exc_info=True)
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
    _atomic_write_json(OTP_CACHE_FILE, cache)
    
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
