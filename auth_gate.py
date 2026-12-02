"""
Strict 3-state authentication gate (PENDING -> RESTORE/AUTHED -> ANON):
- Token stored ONLY in per-tab browser sessionStorage via streamlit_js_eval.
  * Survives F5 Refresh cleanly inside the SAME tab with ZERO Login Box flash (PENDING state).
  * Strictly isolated per tab: copying URL to Incognito or any new tab yields empty sessionStorage -> full Login + 2FA required.
- Server-side session map in @st.cache_resource keyed strictly by sha256(token).
  * NO JSON session file fallback, NO IP-only fallback, NO shared cookies.
  * Enforces User-Agent hash check, 30-min idle timeout, 8-hour absolute TTL, and instant logout/global revoke.
"""

import hashlib
import hmac
import secrets
import time
import streamlit as st
from streamlit_js_eval import streamlit_js_eval

IDLE_TTL = 30 * 60
ABS_TTL = 8 * 3600
SS_KEY = "tp_tok"


@st.cache_resource
def _store() -> dict:
    """In-memory session store keyed strictly by sha256(token). Never reads/writes disk JSON."""
    return {}


def _h(s: str) -> str:
    return hashlib.sha256(str(s or "").encode("utf-8")).hexdigest()


def _ua(explicit_ua=None) -> str:
    if explicit_ua is not None:
        return _h(str(explicit_ua).strip().lower())
    try:
        if hasattr(st, "context") and hasattr(st.context, "headers") and st.context.headers:
            return _h(str(st.context.headers.get("User-Agent") or "").strip().lower())
    except Exception:
        pass
    return _h("")


def _purge(now: float) -> None:
    s = _store()
    expired = [k for k, v in s.items() if now > v["abs_exp"] or (now - v["last"]) > IDLE_TTL]
    for k in expired:
        s.pop(k, None)


def create_session(user_info: dict, portal_slug: str = "vendor", user_agent=None) -> str:
    """Call ONLY after Password + Authy 2FA succeed."""
    if not isinstance(user_info, dict) or not user_info.get("username"):
        raise ValueError("Valid user_info required to create session.")
    tok = secrets.token_urlsafe(32)
    now = time.time()
    rec_user = dict(user_info)
    rec_user["token"] = tok
    _store()[_h(tok)] = {
        "user": rec_user,
        "ua": _ua(user_agent),
        "abs_exp": now + ABS_TTL,
        "last": now,
        "portal": str(portal_slug or "vendor"),
    }
    return tok


def validate(tok: str, user_agent=None, now_ts=None):
    """Validates random token strictly against _store() + User-Agent + idle/absolute TTL."""
    if not tok or not isinstance(tok, str):
        return None
    tok = tok.strip()
    if not tok:
        return None
    now = float(now_ts) if now_ts is not None else time.time()
    _purge(now)
    rec = _store().get(_h(tok))
    if not rec:
        return None
    if not hmac.compare_digest(rec["ua"], _ua(user_agent)):
        return None
    rec["last"] = now
    return dict(rec["user"])


def set_portal(tok: str, portal_slug: str) -> None:
    if not tok:
        return
    rec = _store().get(_h(str(tok).strip()))
    if rec:
        rec["portal"] = str(portal_slug or "vendor")


def get_portal(tok: str, default: str = "vendor") -> str:
    if not tok:
        return default
    rec = _store().get(_h(str(tok).strip()))
    return str(rec.get("portal") or default) if rec else default


def update_user_in_store(username: str, updates: dict) -> None:
    """Propagates role/name/avatar updates immediately across all active sessions for username."""
    u_low = str(username or "").strip().lower()
    if not u_low or not isinstance(updates, dict):
        return
    for rec in _store().values():
        u_obj = rec.get("user")
        if isinstance(u_obj, dict) and str(u_obj.get("username", "")).strip().lower() == u_low:
            u_obj.update(updates)


def revoke(tok: str) -> None:
    if tok:
        _store().pop(_h(str(tok).strip()), None)


def revoke_all() -> None:
    """Immediately invalidates every active session across all browsers/tabs."""
    _store().clear()


def _js_read_token():
    expr = (
        f"(function(){{ if(typeof setFrameHeight==='function') setFrameHeight(0);"
        f" try{{ return parent.sessionStorage.getItem('{SS_KEY}') || ''; }}"
        f" catch(e){{ try{{ return sessionStorage.getItem('{SS_KEY}') || ''; }} catch(e2){{ return ''; }} }} }})()"
    )
    return streamlit_js_eval(js_expressions=expr, want_output=True, key="tp_ss_read")


def _js_write_token(tok: str):
    safe_tok = str(tok or "").replace("'", "")
    expr = (
        f"(function(){{ if(typeof setFrameHeight==='function') setFrameHeight(0);"
        f" try{{ parent.sessionStorage.setItem('{SS_KEY}', '{safe_tok}'); }}catch(e){{}}"
        f" try{{ sessionStorage.setItem('{SS_KEY}', '{safe_tok}'); }}catch(e){{}} return true; }})()"
    )
    streamlit_js_eval(js_expressions=expr, want_output=False, key=f"tp_ss_write_{safe_tok[:10]}")


def _js_clear_token(nonce: str):
    expr = (
        f"(function(){{ if(typeof setFrameHeight==='function') setFrameHeight(0);"
        f" try{{ parent.sessionStorage.removeItem('{SS_KEY}'); }}catch(e){{}}"
        f" try{{ sessionStorage.removeItem('{SS_KEY}'); }}catch(e){{}} return true; }})()"
    )
    streamlit_js_eval(js_expressions=expr, want_output=False, key=f"tp_ss_clear_{nonce}")


def auth_gate(render_login):
    """
    3-State Authentication Gate:
    - AUTHED: validates active session & persists token in current tab sessionStorage.
    - PENDING: while sessionStorage hasn't replied yet (tok is None), renders blank/empty (ZERO Login flash) & stops.
    - RESTORE: if sessionStorage returned valid token (F5 Refresh), restores user + saved portal & reruns cleanly.
    - ANON: renders Login+2FA UI via render_login() which returns (user_info, new_token) upon passing 2FA.
    """
    ss = st.session_state

    # 1. AUTHED state (already verified in this WebSocket session)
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

    # If user just logged out, flush sessionStorage removal cleanly without flashing old session
    clear_nonce = ss.pop("tp_clear_nonce", None)
    if clear_nonce:
        _js_clear_token(clear_nonce)

    # 2. PENDING state (browser JS evaluating per-tab sessionStorage)
    tok = _js_read_token()
    if tok is None:
        st.empty()
        st.stop()

    # 3. RESTORE state (valid F5 refresh in same tab)
    if isinstance(tok, str) and tok.strip():
        restored_u = validate(tok)
        if restored_u is not None:
            ss["tp_user"] = restored_u
            ss["tp_tok"] = tok.strip()
            ss["user"] = restored_u
            ss["active_token"] = tok.strip()
            st.rerun()
        else:
            # Stale/expired/wrong-UA token left in sessionStorage -> clear silently before showing Login
            _js_clear_token("stale")

    # 4. ANON state (confirmed unauthenticated -> render existing Login + Authy 2FA UI)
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
