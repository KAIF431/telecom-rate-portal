"""
Strict 3-state authentication gate (PENDING -> RESTORE/AUTHED -> ANON), durable edition.

Security model (unchanged guarantees)
- The session token lives ONLY in per-tab browser sessionStorage (via streamlit_js_eval).
  Incognito / new tab / other device => empty sessionStorage => full Password + Authy 2FA.
- No cookies, no JSON session file, no IP / "last user" fallback of any kind.
- A token is only ever minted by create_session(), which web_app calls AFTER Password + 2FA pass.

What changed (stability)
- Token is an HMAC-SHA256 signed, self-describing value (v1.<payload>.<sig>). It survives
  container sleep / restart / redeploy (Streamlit Cloud redeploys on every push to main) as long
  as SESSION_HMAC_SECRET (>= 32 chars) is set in Streamlit Secrets.
  Without that secret it falls back to a random per-process key (old behaviour: restart => login).
- Idle timeout 4h (SESSION_IDLE_SECONDS), absolute 12h (SESSION_ABS_SECONDS).
- User-Agent binding only rejects a REAL mismatch. An empty/unavailable UA header on a rerun no
  longer wipes the session.
- Logout revokes the token instantly; Force Logout All Devices moves a "not_before" epoch that is
  also written (best effort) to templates/session_policy.json on the GitHub `data` branch, so a
  later restart/redeploy cannot revive old tokens.
- After a restart the user record is re-read through set_user_loader(); disabled/deleted users
  are rejected at that moment (and on every rerun by web_app.refresh_current_user_role).
"""

import base64
import hashlib
import hmac
import json
import os
import secrets
import sys
import time
import urllib.error
import urllib.request

import streamlit as st
from streamlit_js_eval import streamlit_js_eval


def _cfg(name: str, default: str = "") -> str:
    v = os.environ.get(name, "")
    if not v:
        try:
            v = str(st.secrets.get(name, "") or "")
        except Exception:
            v = ""
    v = str(v).strip()
    return v if v else default


def _int_cfg(name: str, default: int) -> int:
    try:
        return max(60, int(float(_cfg(name, str(default)))))
    except Exception:
        return default


IDLE_TTL = _int_cfg("SESSION_IDLE_SECONDS", 4 * 3600)
ABS_TTL = _int_cfg("SESSION_ABS_SECONDS", 12 * 3600)
SS_KEY = "tp_tok"
TOKEN_PREFIX = "v1"
POLICY_PATH = "templates/session_policy.json"
POLICY_BRANCH = "data"

_USER_LOADER = None


def set_user_loader(fn) -> None:
    """fn(username) -> user dict (active user) or None (missing / disabled). Needed for restore after restart."""
    global _USER_LOADER
    _USER_LOADER = fn


# --------------------------------------------------------------------------------------
# Server-side state (RAM). Keyed by token id (jti). Never written to disk.
# --------------------------------------------------------------------------------------
@st.cache_resource
def _state() -> dict:
    return {"sessions": {}, "revoked": {}, "not_before": _load_not_before()}


def _store() -> dict:
    return _state()["sessions"]


@st.cache_resource
def _ephemeral_secret() -> bytes:
    return secrets.token_bytes(32)


def durable_sessions_enabled() -> bool:
    return len(_cfg("SESSION_HMAC_SECRET")) >= 32


def _secret() -> bytes:
    s = _cfg("SESSION_HMAC_SECRET")
    if len(s) >= 32:
        return s.encode("utf-8")
    return _ephemeral_secret()


def _h(s) -> str:
    return hashlib.sha256(str(s or "").encode("utf-8")).hexdigest()


def _b64e(b: bytes) -> str:
    return base64.urlsafe_b64encode(b).decode("ascii").rstrip("=")


def _b64d(s: str) -> bytes:
    return base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))


def _ua(explicit_ua=None) -> str:
    """16-hex fingerprint of the User-Agent, or '' when the header is not available."""
    raw = None
    if explicit_ua is not None:
        raw = explicit_ua
    else:
        try:
            if hasattr(st, "context") and hasattr(st.context, "headers") and st.context.headers:
                raw = st.context.headers.get("User-Agent")
        except Exception:
            raw = None
    raw = str(raw or "").strip().lower()
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:16] if raw else ""


def _sign(payload_b64: str) -> str:
    mac = hmac.new(_secret(), f"{TOKEN_PREFIX}.{payload_b64}".encode("ascii"), hashlib.sha256).digest()
    return _b64e(mac)


def _parse(tok) -> "dict | None":
    """Returns the verified payload or None. Signature is checked in constant time."""
    try:
        if not tok or not isinstance(tok, str):
            return None
        parts = tok.strip().split(".")
        if len(parts) != 3 or parts[0] != TOKEN_PREFIX:
            return None
        if not hmac.compare_digest(_sign(parts[1]), parts[2]):
            return None
        p = json.loads(_b64d(parts[1]))
        if not isinstance(p, dict) or not p.get("u") or not p.get("j"):
            return None
        return p
    except Exception:
        return None


def _purge(now: float) -> None:
    stt = _state()
    for jti in [k for k, v in stt["sessions"].items() if now >= v.get("exp", 0)]:
        stt["sessions"].pop(jti, None)
    for jti in [k for k, e in stt["revoked"].items() if now >= e]:
        stt["revoked"].pop(jti, None)


# --------------------------------------------------------------------------------------
# Public API (same names web_app already uses)
# --------------------------------------------------------------------------------------
def create_session(user_info: dict, portal_slug: str = "vendor", user_agent=None) -> str:
    """Call ONLY after Password + Authy 2FA succeed."""
    if not isinstance(user_info, dict) or not user_info.get("username"):
        raise ValueError("Valid user_info required to create session.")
    now = time.time()
    payload = {
        "u": str(user_info["username"]).strip().lower(),
        "i": now,
        "e": int(now + ABS_TTL),
        "j": secrets.token_hex(12),
        "a": _ua(user_agent),
    }
    p_b64 = _b64e(json.dumps(payload, separators=(",", ":")).encode("utf-8"))
    tok = f"{TOKEN_PREFIX}.{p_b64}.{_sign(p_b64)}"
    rec_user = dict(user_info)
    rec_user["token"] = tok
    _state()["sessions"][payload["j"]] = {
        "user": rec_user,
        "last": now,
        "exp": payload["e"],
        "portal": str(portal_slug or "vendor"),
    }
    return tok


def validate(tok: str, user_agent=None, now_ts=None):
    """Returns a user dict for a live token, else None."""
    p = _parse(tok)
    if p is None:
        return None
    tok = tok.strip()
    now = float(now_ts) if now_ts is not None else time.time()
    stt = _state()
    _purge(now)
    jti = p["j"]

    if now >= float(p.get("e", 0)):
        return None
    if float(p.get("i", 0)) < float(stt["not_before"]):
        return None
    if jti in stt["revoked"]:
        return None

    tok_ua = str(p.get("a") or "")
    cur_ua = _ua(user_agent)
    if tok_ua and cur_ua and not hmac.compare_digest(tok_ua, cur_ua):
        return None  # a REAL UA change only; an unavailable header never kills a session

    rec = stt["sessions"].get(jti)
    if rec is not None:
        if now - rec["last"] > IDLE_TTL:
            stt["sessions"].pop(jti, None)
            stt["revoked"][jti] = float(p.get("e", now))
            return None
        rec["last"] = now
        user = rec["user"]
    else:
        # Token is genuine but this process has no record (restart / redeploy): re-load the user.
        if _USER_LOADER is None:
            return None
        try:
            user = _USER_LOADER(p["u"])
        except Exception:
            user = None
        if not isinstance(user, dict) or not user.get("username"):
            return None
        user = dict(user)
        stt["sessions"][jti] = {"user": user, "last": now, "exp": int(p.get("e", now)), "portal": "vendor"}

    out = dict(user)
    out["token"] = tok
    return out


def set_portal(tok: str, portal_slug: str) -> None:
    p = _parse(tok)
    rec = _state()["sessions"].get(p["j"]) if p else None
    if rec:
        rec["portal"] = str(portal_slug or "vendor")


def get_portal(tok: str, default: str = "vendor") -> str:
    p = _parse(tok)
    rec = _state()["sessions"].get(p["j"]) if p else None
    return str(rec.get("portal") or default) if rec else default


def update_user_in_store(username: str, updates: dict) -> None:
    """Propagates role/name/avatar updates immediately across all active sessions for username."""
    u_low = str(username or "").strip().lower()
    if not u_low or not isinstance(updates, dict):
        return
    for rec in _state()["sessions"].values():
        u_obj = rec.get("user")
        if isinstance(u_obj, dict) and str(u_obj.get("username", "")).strip().lower() == u_low:
            u_obj.update(updates)


def revoke(tok: str) -> None:
    p = _parse(tok)
    if not p:
        return
    stt = _state()
    stt["sessions"].pop(p["j"], None)
    stt["revoked"][p["j"]] = float(p.get("e", time.time() + ABS_TTL))


def revoke_all() -> bool:
    """Invalidates every token issued up to now (all browsers/tabs). Returns True if also persisted."""
    stt = _state()
    now = time.time()
    stt["not_before"] = now
    stt["sessions"].clear()
    stt["revoked"].clear()
    return _save_not_before(now)


# --------------------------------------------------------------------------------------
# Persisted "force logout" epoch (GitHub data branch, best effort, never blocks the app)
# --------------------------------------------------------------------------------------
def _gh_call(method: str, url: str, token: str, body=None, timeout: int = 8) -> dict:
    data = json.dumps(body).encode("utf-8") if body is not None else None
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "Kaif-Telecom-Portal-auth",
    }
    if data is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read().decode("utf-8")
        return json.loads(raw) if raw else {}


def _load_not_before() -> float:
    token = _cfg("GITHUB_TOKEN")
    if not token:
        return 0.0
    repo = _cfg("GITHUB_REPO", "KAIF431/telecom-rate-portal")
    try:
        res = _gh_call(
            "GET",
            f"https://api.github.com/repos/{repo}/contents/{POLICY_PATH}?ref={POLICY_BRANCH}",
            token,
            timeout=5,
        )
        data = json.loads(base64.b64decode(res.get("content", "")).decode("utf-8"))
        return float(data.get("not_before", 0.0))
    except Exception:
        return 0.0


def _save_not_before(ts: float) -> bool:
    token = _cfg("GITHUB_TOKEN")
    if not token:
        print("[auth_gate] GITHUB_TOKEN missing: force-logout epoch kept in RAM only.", file=sys.stderr)
        return False
    repo = _cfg("GITHUB_REPO", "KAIF431/telecom-rate-portal")
    main_branch = _cfg("GITHUB_BRANCH", "main")
    base = f"https://api.github.com/repos/{repo}"
    try:
        try:
            _gh_call("GET", f"{base}/git/ref/heads/{POLICY_BRANCH}", token)
        except urllib.error.HTTPError as he:
            if he.code != 404:
                raise
            head = _gh_call("GET", f"{base}/git/ref/heads/{main_branch}", token)["object"]["sha"]
            _gh_call("POST", f"{base}/git/refs", token, {"ref": f"refs/heads/{POLICY_BRANCH}", "sha": head})
        existing_sha = None
        try:
            existing_sha = _gh_call("GET", f"{base}/contents/{POLICY_PATH}?ref={POLICY_BRANCH}", token).get("sha")
        except urllib.error.HTTPError as he:
            if he.code != 404:
                raise
        body = {
            "message": "Session policy: force-logout epoch",
            "content": base64.b64encode(json.dumps({"not_before": ts}).encode("utf-8")).decode("ascii"),
            "branch": POLICY_BRANCH,
        }
        if existing_sha:
            body["sha"] = existing_sha
        _gh_call("PUT", f"{base}/contents/{POLICY_PATH}", token, body)
        return True
    except Exception as e:  # never break the UI because of GitHub
        print(f"[auth_gate] could not persist session policy: {e}", file=sys.stderr)
        return False


# --------------------------------------------------------------------------------------
# Browser sessionStorage bridge
# --------------------------------------------------------------------------------------
def _js_read_token():
    expr = (
        f"(function(){{ if(typeof setFrameHeight==='function') setFrameHeight(0);"
        f" try{{ return parent.sessionStorage.getItem('{SS_KEY}') || ''; }}"
        f" catch(e){{ try{{ return sessionStorage.getItem('{SS_KEY}') || ''; }} catch(e2){{ return ''; }} }} }})()"
    )
    return streamlit_js_eval(js_expressions=expr, want_output=True, key="tp_ss_read")


def _js_write_token(tok: str):
    lit = json.dumps(str(tok or ""))
    expr = (
        f"(function(){{ if(typeof setFrameHeight==='function') setFrameHeight(0);"
        f" try{{ parent.sessionStorage.setItem('{SS_KEY}', {lit}); }}catch(e){{}}"
        f" try{{ sessionStorage.setItem('{SS_KEY}', {lit}); }}catch(e){{}} return true; }})()"
    )
    streamlit_js_eval(js_expressions=expr, want_output=False, key=f"tp_ss_write_{_h(tok)[:10]}")


def _js_clear_token(nonce: str):
    expr = (
        f"(function(){{ if(typeof setFrameHeight==='function') setFrameHeight(0);"
        f" try{{ parent.sessionStorage.removeItem('{SS_KEY}'); }}catch(e){{}}"
        f" try{{ sessionStorage.removeItem('{SS_KEY}'); }}catch(e){{}} return true; }})()"
    )
    streamlit_js_eval(js_expressions=expr, want_output=False, key=f"tp_ss_clear_{nonce}")


def auth_gate(render_login):
    """
    - AUTHED : validates the active session and keeps the token in this tab's sessionStorage.
    - PENDING: sessionStorage has not answered yet (tok is None) -> render NOTHING and stop
               (this is what removes the Login-box flash on F5).
    - RESTORE: sessionStorage returned a valid token (F5 / websocket reconnect / restart) -> restore.
    - ANON   : confirmed no session -> render_login() (Password + Authy 2FA) returning (user, token).
    """
    ss = st.session_state

    if ss.get("tp_user") and ss.get("tp_tok"):
        tok = ss["tp_tok"]
        fresh_u = validate(tok)
        if fresh_u is None:
            for k in ("tp_user", "tp_tok", "user", "active_token", "current_portal_choice"):
                ss.pop(k, None)
            ss["tp_clear_nonce"] = str(int(time.time() * 1000))
            st.rerun()
        _js_write_token(tok)
        ss["user"] = fresh_u
        ss["active_token"] = tok
        return fresh_u

    clear_nonce = ss.pop("tp_clear_nonce", None)
    if clear_nonce:
        _js_clear_token(clear_nonce)

    tok = _js_read_token()
    if tok is None:
        st.empty()
        st.stop()

    if isinstance(tok, str) and tok.strip():
        restored_u = validate(tok)
        if restored_u is not None:
            ss["tp_user"] = restored_u
            ss["tp_tok"] = tok.strip()
            ss["user"] = restored_u
            ss["active_token"] = tok.strip()
            st.rerun()
        else:
            _js_clear_token("stale")

    result = render_login()
    if isinstance(result, tuple) and len(result) == 2:
        user_info, new_tok = result
        if user_info and new_tok:
            ss["tp_user"] = user_info
            ss["tp_tok"] = new_tok
            ss["user"] = user_info
            ss["active_token"] = new_tok
            st.rerun()
    st.stop()


def logout() -> None:
    ss = st.session_state
    tok = ss.get("tp_tok") or ss.get("active_token") or ""
    revoke(tok)
    for k in (
        "tp_user", "tp_tok", "user", "active_token", "current_portal_choice",
        "pending_totp_user", "processed_results", "elapsed_time", "billing_portal_results",
        "cust_processed_result", "cookie_synced", "cookie_id",
    ):
        ss.pop(k, None)
    ss["tp_clear_nonce"] = str(int(time.time() * 1000))
    st.rerun()
