"""
Telecom Hub — Team Chat module.
Full real-time team messenger matching Voxo's feature set (excluding chat wallpapers),
isolated cleanly from personal Voxo accounts using the `th_` Firebase namespace.
"""

import base64
import hashlib as _hashlib
import html as _html
import json
import os
import streamlit.components.v1 as components


def _derive_th_chat_sso_key(username_clean: str) -> str:
    """Derives an internal deterministic Firebase credential for an already-authenticated Telecom Hub user."""
    u = str(username_clean or "").strip().lower()
    if not u:
        return ""
    digest = _hashlib.sha256(f"th-teamchat-sso-v1:{u}:88473ceada186241".encode("utf-8")).hexdigest()
    return f"Th#{digest[:24]}9"


def _load_team_roster_and_hidden_handles(exclude_username: str = "", viewer_role: str = "user"):
    """Returns (roster_list, hidden_presence_handles) where Admin/Super Admin presence is hidden from normal users."""
    ex = str(exclude_username or "").strip().lower()
    vrole = str(viewer_role or "user").strip().lower()
    is_priv_viewer = vrole in ("admin", "super_admin")
    roster = []
    hidden_handles = []
    try:
        import auth_manager as _am
        db_obj = _am.load_db() if hasattr(_am, "load_db") else {}
        users_map = (db_obj or {}).get("users") or {}
        for uname, info in users_map.items():
            ul = str(uname or "").strip().lower()
            if not ul:
                continue
            r_low = str((info or {}).get("role") or "user").strip().lower()
            if not is_priv_viewer and r_low in ("admin", "super_admin"):
                hidden_handles.append(f"th_{ul}")
            if ul == ex:
                continue
            disp = str((info or {}).get("name") or ul).strip()
            roster.append({"username": ul, "name": disp, "role": r_low})
    except Exception:
        pass
    return roster, hidden_handles


def _load_tc_logo_data_uri() -> str:
    try:
        p = os.path.join(os.path.dirname(__file__), "static", "logo-96.png")
        if os.path.exists(p):
            with open(p, "rb") as f:
                return "data:image/png;base64," + base64.b64encode(f.read()).decode("ascii")
    except Exception:
        pass
    return _LOGO_SVG_DATA


_LOGO_SVG_DATA = (
    "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E"
    "%3Cdefs%3E%3ClinearGradient id='g' x1='0' y1='0' x2='1' y2='1'%3E"
    "%3Cstop offset='0%25' stop-color='%230E7490'/%3E%3Cstop offset='100%25' stop-color='%230D9488'/%3E"
    "%3C/linearGradient%3E%3C/defs%3E"
    "%3Crect width='64' height='64' rx='16' fill='url(%23g)'/%3E"
    "%3Ctext x='32' y='40' text-anchor='middle' font-family='Inter,Arial,sans-serif' "
    "font-size='26' font-weight='800' fill='%23FFFFFF'%3ETH%3C/text%3E%3C/svg%3E"
)


def build_team_chat_html(current_user=None, dark_mode=False):
    """Builds self-contained TH Connect HTML/CSS/JS document matching Telecom Hub's native tokens."""
    u_name = ""
    d_name = ""
    u_role = "user"
    if isinstance(current_user, dict):
        u_name = str(current_user.get("username") or "").strip().lower()
        d_name = str(current_user.get("name") or u_name or "User").strip()
        u_role = str(current_user.get("role") or "user").strip().lower()
    if not u_name:
        u_name = "user"
    roster_list, hidden_handles = _load_team_roster_and_hidden_handles(exclude_username=u_name, viewer_role=u_role)
    u_json = json.dumps(u_name)
    d_json = json.dumps(d_name)
    role_json = json.dumps(u_role)
    sso_json = json.dumps(_derive_th_chat_sso_key(u_name))
    roster_json = json.dumps(roster_list)
    hidden_json = json.dumps(hidden_handles)
    esc_u = _html.escape(u_name or "", quote=True)
    logo_src = _load_tc_logo_data_uri()
    theme_attr = "dark" if dark_mode else "light"

    return f"""<!DOCTYPE html>
<html lang="en" data-theme="{theme_attr}">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@600;700&display=swap" rel="stylesheet">
<style>
:root, [data-theme="light"] {{
  --primary: #0E7490;
  --primary-hover: #0891B2;
  --primary-dark: #0C4A6E;
  --accent: #0E7490;
  --bg-outer: #F0F9FF;
  --bg-main: #F0F9FF;
  --bg-card: #FFFFFF;
  --bg-surface: #FFFFFF;
  --bg-elevated: #E0F2FE;
  --bg-glass: rgba(255, 255, 255, 0.96);
  --text-main: #0F172A;
  --text-muted: #475569;
  --border-color: #BAE6FD;
  --msg-sent-bg: linear-gradient(135deg, #0E7490 0%, #0891B2 100%);
  --msg-received-bg: #FFFFFF;
  --shadow: 0 1px 4px rgba(12, 74, 110, 0.04);
  --bubble-shadow: 0 1px 3px rgba(12, 74, 110, 0.06);
  --composer-shadow: 0 2px 8px rgba(12, 74, 110, 0.08);
  --success: #16A34A;
  --danger: #DC2626;
}}
[data-theme="dark"] {{
  --primary: #0EA5E9;
  --primary-hover: #0284C7;
  --primary-dark: #7DD3FC;
  --accent: #38BDF8;
  --bg-outer: #0F172A;
  --bg-main: #0F172A;
  --bg-card: #1E293B;
  --bg-surface: #1E293B;
  --bg-elevated: #0B1120;
  --bg-glass: rgba(30, 41, 59, 0.96);
  --text-main: #F8FAFC;
  --text-muted: #94A3B8;
  --border-color: #334155;
  --msg-sent-bg: linear-gradient(135deg, #0EA5E9 0%, #0E7490 100%);
  --msg-received-bg: #1E293B;
  --shadow: 0 2px 10px rgba(0, 0, 0, 0.3);
  --bubble-shadow: 0 1px 4px rgba(0, 0, 0, 0.25);
  --composer-shadow: 0 2px 10px rgba(0, 0, 0, 0.3);
  --success: #22C55E;
  --danger: #EF4444;
}}
*, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
html, body {{
  height: 100%;
  width: 100%;
  overflow: hidden;
  background: var(--bg-outer);
  color: var(--text-main);
  font-family: "Inter", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
  -webkit-font-smoothing: antialiased;
}}
.hidden {{ display: none !important; }}
.boot-splash {{
  position: fixed; inset: 0; background: var(--bg-outer);
  display: flex; align-items: center; justify-content: center; z-index: 200;
}}
#app {{ height: 100%; width: 100%; display: flex; flex-direction: column; position: relative; overflow: hidden; }}
.screen {{ height: 100%; width: 100%; display: flex; flex-direction: column; overflow: hidden; }}
#auth-screen, #register-screen {{
  justify-content: center; align-items: center; padding: 16px; overflow-y: auto;
  background: radial-gradient(circle at 50% 0%, rgba(14, 116, 144, 0.12), transparent 55%), var(--bg-outer);
}}
.auth-container {{
  width: 100%; max-width: 390px; padding: 28px 24px;
  background: var(--bg-card); border: 1px solid var(--border-color);
  border-radius: 18px; box-shadow: var(--shadow); text-align: center;
}}
.auth-header .logo {{ width: 54px; height: 54px; margin: 0 auto 10px; display: block; border-radius: 14px; }}
.auth-header h1 {{ font-size: 1.55rem; color: var(--accent); letter-spacing: -0.4px; }}
.tagline {{ font-size: 0.84rem; color: var(--text-muted); margin: 4px 0 20px; }}
.form-group {{ margin-bottom: 14px; text-align: left; }}
.form-group label {{ display: block; font-size: 0.8rem; font-weight: 600; color: var(--text-muted); margin-bottom: 5px; }}
.form-group input {{
  width: 100%; padding: 11px 13px; border-radius: 10px;
  border: 1.5px solid var(--border-color); background: var(--bg-main);
  color: var(--text-main); font-size: 0.92rem; outline: none; transition: border-color 0.2s;
}}
.form-group input:focus {{ border-color: var(--primary); }}
.hint {{ display: block; font-size: 0.74rem; color: var(--text-muted); margin-top: 4px; }}
.error {{ display: block; font-size: 0.78rem; color: var(--danger); margin-top: 4px; min-height: 1em; }}
.form-error {{ margin-bottom: 10px; text-align: center; }}
.btn {{
  padding: 11px 16px; border-radius: 10px; border: none; font-size: 0.92rem; font-weight: 600;
  cursor: pointer; transition: background-color 0.18s, transform 0.1s;
  display: inline-flex; align-items: center; justify-content: center; gap: 8px;
}}
.btn:active {{ transform: scale(0.98); }}
.btn:disabled {{ opacity: 0.55; cursor: not-allowed; }}
.btn-primary {{ background: var(--primary); color: #fff; }}
.btn-primary:hover:not(:disabled) {{ background: var(--primary-hover); }}
.btn-secondary {{ background: var(--bg-elevated); color: var(--text-main); border: 1px solid var(--border-color); }}
.btn-block {{ width: 100%; }}
.btn-sm {{ padding: 7px 12px; font-size: 0.8rem; border-radius: 8px; }}
.btn-text {{ background: none; border: none; color: var(--accent); font-size: 0.86rem; font-weight: 600; cursor: pointer; margin-top: 12px; }}
.btn-icon {{
  background: none; border: none; color: var(--text-muted);
  width: 38px; height: 38px; min-width: 38px; border-radius: 10px; cursor: pointer;
  display: inline-flex; align-items: center; justify-content: center;
  transition: background-color 0.15s, color 0.15s;
}}
.btn-icon svg {{ width: 19px; height: 19px; }}
.btn-icon:hover:not(:disabled) {{ background: var(--bg-elevated); color: var(--accent); }}
.btn-icon:disabled {{ opacity: 0.4; cursor: not-allowed; }}
.btn-icon.notif-active {{ color: var(--accent); }}

@media (min-width: 769px) {{
  .chat-shell {{ border-radius: 0; border: none; border-left: 1px solid var(--border-color); box-shadow: none; }}
  body.st-sb-collapsed .chat-sidebar {{ width: 318px; min-width: 296px; }}
  body.st-sb-collapsed .sidebar-top {{ padding-left: 54px; padding-right: 6px; }}
}}
.chat-shell {{ display: flex; height: 100%; width: 100%; overflow: hidden; background: var(--bg-card); }}
.sidebar-brand {{ display: flex; align-items: center; gap: 8px; min-width: 0; overflow: hidden; flex: 1; }}
.sidebar-brand-icon {{
  width: 26px; height: 26px; border-radius: 7px; flex-shrink: 0; overflow: hidden;
  display: inline-flex; align-items: center; justify-content: center;
}}
.sidebar-title {{ font-family: "Plus Jakarta Sans", "Inter", sans-serif; font-size: 0.9rem; font-weight: 700; white-space: nowrap; color: var(--text-main); overflow: hidden; text-overflow: ellipsis; letter-spacing: -0.01em; }}
.chat-sidebar {{
  width: 288px; min-width: 245px; max-width: 390px;
  background: var(--bg-card); border-right: 1px solid var(--border-color);
  display: flex; flex-direction: column;
}}
[data-theme="dark"] .chat-sidebar {{ background: #0B1120; border-right-color: #1E293B; }}
.sidebar-resizer {{ width: 5px; cursor: col-resize; background: transparent; transition: background-color 0.15s; flex-shrink: 0; }}
.sidebar-resizer:hover, .sidebar-resizer.dragging {{ background: var(--accent); }}
@media (max-width: 380px) {{
  .chat-header .btn-icon {{ width: 34px; height: 34px; min-width: 34px; }}
  .chat-header {{ padding: 0 6px; gap: 4px; }}
}}
@media (max-width: 768px) {{
  .sidebar-resizer {{ display: none; }}
  .chat-shell {{ height: 100%; border-radius: 0; border: none; }}
  .sidebar-top {{ height: 50px; padding: 0 8px 0 10px; }}
  .chat-header {{ height: 54px; min-height: 54px; padding: 0 6px; }}
  .btn-icon {{ width: 38px; height: 38px; min-width: 38px; }}
  .messages-container {{ padding: 10px 8px; }}
  .msg-row {{ max-width: 88%; }}
  .chat-input-bar {{ width: calc(100% - 14px); margin: 4px 7px max(8px, env(safe-area-inset-bottom)); padding: 4px 6px; }}
  .chat-input-bar textarea {{ font-size: 16px; padding: 8px 8px; }}
  .chat-shell.no-chat-open .chat-sidebar {{ display: flex; width: 100% !important; max-width: 100%; border-right: none; }}
  .chat-shell.no-chat-open .chat-main-pane {{ display: none; }}
  .chat-shell:not(.no-chat-open) .chat-sidebar {{ display: none; }}
}}
.chat-welcome {{
  flex: 1; display: flex; align-items: center; justify-content: center; padding: 24px;
  background: var(--bg-main);
}}
.welcome-card {{
  max-width: 380px; width: 100%; padding: 24px 22px; border-radius: 16px;
  background: var(--bg-card); border: 1px solid var(--border-color); box-shadow: var(--shadow);
  text-align: center; display: flex; flex-direction: column; align-items: center; gap: 10px;
}}
.welcome-emblem {{
  width: 52px; height: 52px; border-radius: 14px;
  background: rgba(14, 116, 144, 0.1); color: var(--primary);
  display: flex; align-items: center; justify-content: center;
}}
.welcome-card h2 {{ font-size: 1.04rem; font-weight: 700; margin: 0; color: var(--text-main); }}
.welcome-hint {{ font-size: 0.82rem; color: var(--text-muted); margin: 0; }}
.welcome-online-chips {{ display: flex; flex-wrap: wrap; justify-content: center; gap: 6px; margin-bottom: 12px; }}
.online-chip {{
  display: inline-flex; align-items: center; gap: 6px; padding: 4px 10px; border-radius: 999px;
  border: 1px solid var(--border-color); background: var(--bg-elevated); color: var(--text-main);
  font-size: 0.78rem; font-weight: 500; cursor: pointer;
}}
.online-chip::before {{ content: ""; width: 7px; height: 7px; border-radius: 50%; background: #10b981; }}
.welcome-unread-list {{ width: 100%; display: flex; flex-direction: column; gap: 6px; margin: 8px 0 12px; text-align: left; }}
.welcome-unread-chip {{
  display: flex; align-items: center; justify-content: space-between; gap: 8px;
  padding: 8px 10px; border-radius: 10px; border: 1px solid var(--border-color);
  background: var(--bg-main); color: var(--text-main); cursor: pointer; font-size: 0.82rem;
}}
.welcome-unread-chip:hover {{ border-color: var(--primary); }}

.chat-active-view {{ display: flex; flex-direction: column; height: 100%; width: 100%; overflow: hidden; }}
.sidebar-top {{
  height: 50px; padding: 0 8px 0 12px; display: flex; align-items: center; gap: 6px;
  justify-content: space-between; border-bottom: 1px solid var(--border-color);
}}
.sidebar-top .btn-icon {{ width: 30px; height: 30px; min-width: 30px; border-radius: 8px; }}
.sidebar-top .btn-icon svg {{ width: 17px; height: 17px; }}
.sidebar-list {{ flex: 1; overflow-y: auto; padding: 8px; }}
.sidebar-requests {{
  padding: 8px 10px; border-bottom: 1px solid var(--border-color);
  background: rgba(14, 116, 144, 0.08); display: flex; flex-direction: column; gap: 8px;
}}
.req-card {{
  display: flex; align-items: center; justify-content: space-between; gap: 8px;
  padding: 8px 10px; border-radius: 8px; background: var(--bg-card); border: 1px solid var(--border-color);
}}
.req-info {{ min-width: 0; flex: 1; }}
.req-name {{ display: block; font-weight: 700; font-size: 0.86rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
.req-sub {{ display: block; font-size: 0.72rem; color: var(--text-muted); }}
.req-actions {{ display: flex; gap: 6px; flex-shrink: 0; }}
.btn-accept, .btn-decline {{ border: none; border-radius: 8px; padding: 5px 10px; font-size: 0.76rem; font-weight: 600; cursor: pointer; }}
.btn-accept {{ background: var(--primary); color: #fff; }}
.btn-decline {{ background: var(--bg-card); color: var(--text-muted); border: 1px solid var(--border-color); }}
.sidebar-search-bar {{ padding: 8px 10px 6px; display: flex; flex-direction: column; gap: 6px; }}
.sidebar-search-bar input {{
  width: 100%; padding: 7px 11px; border-radius: 8px;
  border: 1px solid var(--border-color); background: #FFFFFF;
  color: var(--text-main); font-size: 0.84rem; outline: none; transition: border-color 0.15s, box-shadow 0.15s;
}}
[data-theme="dark"] .sidebar-search-bar input {{ background: #0F172A; border-color: #334155; }}
.sidebar-search-bar input:focus {{ border-color: var(--primary); box-shadow: 0 0 0 2px rgba(14, 116, 144, 0.12); }}
.sidebar-section-lbl {{
  font-size: 0.67rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.06em;
  color: var(--text-muted); padding: 10px 8px 4px;
}}
.team-member-chip-tag {{
  font-size: 0.69rem; font-weight: 600; color: var(--primary); background: rgba(14, 116, 144, 0.1);
  padding: 2px 7px; border-radius: 999px; flex-shrink: 0;
}}
.sidebar-tabs {{
  display: flex; gap: 3px; margin: 2px 10px 8px; padding: 3px;
  background: var(--bg-main); border: 1px solid var(--border-color); border-radius: 8px;
}}
[data-theme="dark"] .sidebar-tabs {{ background: #0F172A; border-color: #334155; }}
.sidebar-tab {{
  flex: 1; border: none; background: transparent; color: var(--text-muted);
  border-radius: 6px; padding: 5px 4px; font-size: 0.74rem; font-weight: 600; cursor: pointer;
  transition: all 0.14s ease;
}}
.sidebar-tab.active {{ background: #FFFFFF; color: var(--primary-dark); box-shadow: 0 1px 3px rgba(14, 116, 144, 0.16); }}
[data-theme="dark"] .sidebar-tab.active {{ background: #1E293B; color: #38BDF8; }}
.unread-badge {{
  background: var(--accent); color: #fff; font-size: 0.7rem; font-weight: 700;
  min-width: 20px; height: 20px; padding: 0 6px; border-radius: 10px;
  display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0;
}}
.avatar-wrap {{ position: relative; display: inline-flex; flex-shrink: 0; }}
.peer-online-dot {{
  position: absolute; bottom: 0; right: 0; width: 10px; height: 10px; border-radius: 50%;
  background: #10B981; border: 2px solid var(--bg-card); box-shadow: 0 0 0 1px rgba(16,185,129,0.25);
}}
.sidebar-chat-item {{
  width: 100%; display: flex; align-items: center; gap: 11px; padding: 9px 11px;
  border-radius: 12px; border: 1px solid transparent; background: transparent;
  color: var(--text-main); cursor: pointer; text-align: left; margin-bottom: 3px;
  transition: background-color 0.16s, border-color 0.16s, transform 0.15s;
}}
.sidebar-chat-item:hover {{ background: var(--bg-elevated); transform: translateX(2px); }}
.sidebar-chat-item.active {{ background: var(--bg-elevated); border-color: rgba(14, 116, 144, 0.3); }}
.sidebar-chat-meta {{ flex: 1; min-width: 0; }}
.sidebar-chat-row {{ display: flex; align-items: center; justify-content: space-between; gap: 6px; }}
.sidebar-chat-name {{ font-weight: 700; font-size: 0.91rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
.sidebar-chat-time {{ font-size: 0.71rem; color: var(--text-muted); flex-shrink: 0; }}
.sidebar-chat-preview {{ font-size: 0.8rem; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-top: 2px; }}
.sidebar-pin-badge {{ font-size: 0.72rem; margin-right: 4px; opacity: 0.85; }}

.chat-main-pane {{ flex: 1; min-width: 0; display: flex; flex-direction: column; height: 100%; overflow: hidden; }}
.chat-header {{
  height: 58px; min-height: 58px; flex-shrink: 0; padding: 0 10px;
  background: var(--bg-glass); backdrop-filter: blur(14px);
  border-bottom: 1px solid var(--border-color);
  display: flex; align-items: center; justify-content: space-between; gap: 8px; z-index: 20;
}}
.chat-header-info {{ flex: 1; min-width: 0; display: flex; align-items: center; gap: 10px; }}
.avatar-sm, .avatar-md {{
  border-radius: 50%; background: linear-gradient(135deg, #0E7490, #0891B2);
  color: #fff; font-weight: 700; display: flex; align-items: center; justify-content: center;
  flex-shrink: 0; text-transform: uppercase; overflow: hidden;
}}
.avatar-sm {{ width: 38px; height: 38px; font-size: 0.98rem; }}
.avatar-md {{ width: 46px; height: 46px; font-size: 1.15rem; }}
.avatar-img {{ width: 100%; height: 100%; object-fit: cover; border-radius: 50%; display: block; }}
.peer-meta {{ min-width: 0; display: flex; flex-direction: column; }}
.peer-name {{ font-weight: 700; font-size: 0.95rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
.peer-status {{ font-size: 0.73rem; color: var(--text-muted); display: flex; align-items: center; gap: 5px; }}
.peer-status.online {{ color: var(--success); }}
.chat-header-actions {{ display: flex; align-items: center; gap: 2px; position: relative; }}
.chat-more-menu {{
  position: absolute; top: calc(100% + 6px); right: 0; min-width: 185px;
  background: var(--bg-card); border: 1px solid var(--border-color);
  border-radius: 12px; box-shadow: 0 12px 32px rgba(0, 0, 0, 0.22);
  padding: 6px; z-index: 40; display: flex; flex-direction: column; gap: 2px;
}}

.pinned-banner {{
  background: var(--bg-elevated); border-bottom: 1px solid var(--border-color);
  padding: 7px 14px; display: flex; align-items: center; gap: 8px; cursor: pointer; font-size: 0.81rem;
}}
.pinned-badge {{ background: var(--primary); color: #fff; font-size: 0.67rem; font-weight: 700; padding: 2px 6px; border-radius: 6px; flex-shrink: 0; }}
.pinned-banner-text {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; color: var(--text-main); }}

.messages-container {{ flex: 1; overflow-y: auto; padding: 14px 16px; position: relative; background: var(--bg-main); }}
.messages-list {{ display: flex; flex-direction: column; gap: 3px; width: 100%; padding: 0 8px; }}
.date-divider {{
  align-self: center; background: var(--bg-card); border: 1px solid var(--border-color);
  color: var(--text-muted); font-size: 0.73rem; font-weight: 600;
  padding: 3px 11px; border-radius: 10px; margin: 10px 0 6px;
}}
.empty-chat {{ text-align: center; color: var(--text-muted); margin: 40px auto; font-size: 0.9rem; }}
.empty-chat p {{ display: inline-block; padding: 6px 14px; border-radius: 999px; background: var(--bg-card); border: 1px solid var(--border-color); }}

@keyframes msgIn {{ from {{ opacity: 0; transform: translateY(10px) scale(0.97); }} to {{ opacity: 1; transform: translateY(0) scale(1); }} }}
@keyframes popIn {{ from {{ opacity: 0; transform: scale(0.92); }} to {{ opacity: 1; transform: scale(1); }} }}
@keyframes drawerIn {{ from {{ transform: translateX(-100%); }} to {{ transform: translateX(0); }} }}
@keyframes radarPulse {{
  0% {{ box-shadow: 0 0 0 0 rgba(14, 116, 144, 0.55); }}
  70% {{ box-shadow: 0 0 0 8px rgba(14, 116, 144, 0); }}
  100% {{ box-shadow: 0 0 0 0 rgba(14, 116, 144, 0); }}
}}

.msg-row {{ display: flex; flex-direction: column; max-width: 78%; position: relative; }}
.msg-row.msg-animate {{ animation: msgIn 0.24s cubic-bezier(0.34, 1.56, 0.64, 1) both; }}
.msg-row.new-group {{ margin-top: 8px; }}
.msg-row.sent {{ align-self: flex-end; align-items: flex-end; }}
.msg-row.received {{ align-self: flex-start; align-items: flex-start; }}
.messages-container.drag-over {{ outline: 2px dashed var(--accent); outline-offset: -8px; }}

.msg-bubble {{
  padding: 9px 14px; border-radius: 16px; font-size: 0.9rem; line-height: 1.44;
  word-break: break-word; position: relative; box-shadow: var(--bubble-shadow);
  display: flex; flex-direction: column;
}}
.msg-inline-row {{ display: flex; flex-wrap: wrap; align-items: flex-end; gap: 4px 10px; }}
.msg-text {{ flex: 1 1 auto; white-space: pre-wrap; }}
.msg-row.sent .msg-bubble {{ background: var(--msg-sent-bg); color: #ffffff; border-bottom-right-radius: 5px; }}
.msg-row.received .msg-bubble {{ background: var(--msg-received-bg); color: var(--text-main); border: 1px solid var(--border-color); border-bottom-left-radius: 5px; }}
.msg-bubble.deleted {{ opacity: 0.7; font-style: italic; }}
.msg-reply-quote {{
  background: rgba(0, 0, 0, 0.14); border-left: 3px solid var(--accent);
  padding: 4px 8px; border-radius: 6px; margin-bottom: 6px; font-size: 0.78rem; cursor: pointer;
}}
.msg-reply-sender {{ font-weight: 700; color: var(--accent); display: block; }}
.msg-media {{ margin-bottom: 4px; border-radius: 10px; overflow: hidden; background: transparent; max-width: 300px; }}
.msg-media.is-visual {{ background: #000; max-width: 280px; }}
.msg-media img, .msg-media video {{ display: block; width: 100%; max-height: 270px; object-fit: cover; cursor: pointer; }}
.msg-meta {{
  display: inline-flex; align-items: center; justify-content: flex-end; gap: 4px;
  font-size: 0.68rem; margin-left: auto; padding-top: 2px; opacity: 0.86; white-space: nowrap; flex-shrink: 0;
}}
.msg-actions-trigger {{
  background: none; border: none; color: inherit; cursor: pointer; font-size: 0.82rem;
  width: 0; overflow: hidden; padding: 0; opacity: 0; transition: width 0.14s, opacity 0.14s;
}}
.msg-bubble:hover .msg-actions-trigger, .msg-actions-trigger:focus {{ width: 16px; opacity: 0.95; padding: 0 2px; }}
@media (hover: none), (pointer: coarse) {{
  .msg-actions-trigger {{ width: 18px; opacity: 0.72; padding: 0 2px; }}
}}
.unread-divider {{
  align-self: stretch; display: flex; align-items: center; gap: 10px; margin: 10px 0 6px;
  color: var(--accent); font-size: 0.73rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em;
}}
.unread-divider::before, .unread-divider::after {{
  content: ""; flex: 1; height: 1px; background: rgba(14, 116, 144, 0.35);
}}
.msg-mention {{
  background: rgba(14, 116, 144, 0.16); color: var(--accent); font-weight: 700;
  padding: 0 5px; border-radius: 5px;
}}
.msg-row.sent .msg-mention {{ background: rgba(255, 255, 255, 0.22); color: #ffffff; }}
.msg-mention.mine {{ outline: 1px solid rgba(56, 189, 248, 0.65); }}
.msg-rate-wrap {{
  position: relative; margin: 4px 0; border-radius: 10px; overflow: hidden;
  background: rgba(15, 23, 42, 0.08); border: 1px solid rgba(148, 163, 184, 0.28);
}}
.msg-row.sent .msg-rate-wrap {{ background: rgba(0, 0, 0, 0.22); border-color: rgba(255, 255, 255, 0.22); }}
.msg-rate-block {{
  margin: 0; padding: 8px 10px; font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 0.78rem; line-height: 1.45; overflow-x: auto; white-space: pre; color: inherit;
}}
.msg-rate-copy-btn {{
  position: absolute; top: 5px; right: 5px; font-size: 0.68rem; font-weight: 700;
  padding: 2px 7px; border-radius: 6px; border: 1px solid var(--border-color);
  background: var(--bg-card); color: var(--text-main); cursor: pointer; opacity: 0.9;
}}
.msg-rate-copy-btn:hover {{ opacity: 1; border-color: var(--accent); }}
.msg-doc-badge {{
  font-size: 0.63rem; font-weight: 800; padding: 1px 6px; border-radius: 5px;
  text-transform: uppercase; letter-spacing: 0.04em; background: rgba(14, 116, 144, 0.2); color: inherit; flex-shrink: 0;
}}
.msg-doc-meta {{ font-size: 0.69rem; opacity: 0.78; font-weight: 500; display: block; margin-top: 1px; }}
.msg-doc-dl {{
  width: 26px; height: 26px; border-radius: 7px; flex-shrink: 0;
  display: inline-flex; align-items: center; justify-content: center;
  background: rgba(255, 255, 255, 0.18); opacity: 0.88;
}}
.msg-row.received .msg-doc-dl {{ background: #E2E8F0; color: #0E7490; }}
[data-theme="dark"] .msg-row.received .msg-doc-dl {{ background: #0F172A; color: #38BDF8; }}
.search-filter-pills {{ display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 8px; }}
.search-filter-pill {{
  border: 1px solid var(--border-color); background: var(--bg-elevated); color: var(--text-muted);
  font-size: 0.75rem; font-weight: 600; padding: 4px 10px; border-radius: 999px; cursor: pointer;
}}
.search-filter-pill.active {{ background: var(--primary); color: #fff; border-color: var(--primary); }}
.media-container img {{ transition: transform 0.18s ease; cursor: zoom-in; }}
.media-container img.zoomed {{ transform: scale(1.85); cursor: zoom-out; }}
.quick-switch-hint {{
  font-size: 0.68rem; font-weight: 600; color: var(--text-muted); padding: 1px 6px;
  border: 1px solid var(--border-color); border-radius: 5px; background: var(--bg-elevated);
}}
.msg-tick {{ display: inline-flex; align-items: center; vertical-align: middle; margin-left: 3px; color: #94A3B8; flex-shrink: 0; overflow: visible; }}
.msg-tick.read {{ color: #0284C7; }}
.msg-row.sent .msg-tick {{ color: rgba(255, 255, 255, 0.78); }}
.msg-row.sent .msg-tick.read {{ color: #67E8F9; }}
.msg-tick svg {{ display: block; overflow: visible; }}
.msg-reactions {{ display: flex; flex-wrap: wrap; gap: 4px; margin-top: 4px; }}
.reaction-pill {{
  background: var(--bg-card); border: 1px solid var(--border-color); color: var(--text-main);
  padding: 2px 7px; border-radius: 12px; font-size: 0.78rem; cursor: pointer;
}}
.reaction-pill.mine {{ border-color: var(--accent); background: rgba(14, 116, 144, 0.14); }}
.msg-star-badge {{ color: #f59e0b; font-size: 0.72rem; margin-right: 3px; }}

/* Shared Bubble Accent Colors (Telecom Hub palette, no wallpaper) */
.chat-active-view[data-chat-color="slate"] .msg-row.sent .msg-bubble {{ background: linear-gradient(135deg, #334155, #1E293B); color: #fff; }}
.chat-active-view[data-chat-color="emerald"] .msg-row.sent .msg-bubble {{ background: linear-gradient(135deg, #047857, #065F46); color: #fff; }}
.chat-active-view[data-chat-color="blue"] .msg-row.sent .msg-bubble {{ background: linear-gradient(135deg, #0284C7, #0369A1); color: #fff; }}
.chat-active-view[data-chat-color="indigo"] .msg-row.sent .msg-bubble {{ background: linear-gradient(135deg, #4338CA, #3730A3); color: #fff; }}
.chat-active-view[data-chat-color="amber"] .msg-row.sent .msg-bubble {{ background: linear-gradient(135deg, #B45309, #92400E); color: #fff; }}

.msg-code {{ font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.85em; background: rgba(0, 0, 0, 0.16); padding: 1px 5px; border-radius: 5px; }}
.msg-spoiler {{ background: currentColor; border-radius: 5px; padding: 0 4px; cursor: pointer; user-select: none; filter: blur(4px); }}
.msg-spoiler.revealed {{ background: rgba(255, 255, 255, 0.14); filter: none; user-select: text; }}
.msg-link {{ color: inherit; text-decoration: underline; word-break: break-all; }}
.link-preview-card {{
  display: flex; flex-direction: column; gap: 2px; margin-top: 6px; padding: 7px 10px;
  border-radius: 10px; background: rgba(15, 23, 42, 0.12); border-left: 3px solid var(--accent);
  text-decoration: none; color: inherit; font-size: 0.76rem;
}}
[data-theme="light"] .msg-row.received .link-preview-card {{ background: rgba(15, 23, 42, 0.05); }}
.link-preview-host {{ font-weight: 700; opacity: 0.95; }}
.link-preview-url {{ opacity: 0.75; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 240px; }}
.msg-doc-card {{
  display: flex; align-items: center; gap: 10px; padding: 8px 10px; border-radius: 10px;
  background: rgba(255, 255, 255, 0.16); border: 1px solid rgba(255, 255, 255, 0.22);
  text-decoration: none; color: inherit; font-size: 0.82rem; font-weight: 600;
  transition: background-color 0.15s;
}}
.msg-doc-card:hover {{ background: rgba(255, 255, 255, 0.24); }}
.msg-doc-icon {{
  width: 32px; height: 32px; border-radius: 8px; flex-shrink: 0;
  background: rgba(255, 255, 255, 0.22); display: inline-flex; align-items: center; justify-content: center;
}}
.msg-doc-name {{ flex: 1; min-width: 0; word-break: break-word; line-height: 1.3; }}
.msg-row.received .msg-doc-card {{ background: #F0F9FF; border-color: #BAE6FD; color: #0F172A; }}
.msg-row.received .msg-doc-card:hover {{ background: #E0F2FE; }}
.msg-row.received .msg-doc-icon {{ background: #E0F2FE; color: #0E7490; }}
[data-theme="dark"] .msg-row.received .msg-doc-card {{ background: #0F172A; border-color: #334155; color: #F8FAFC; }}
[data-theme="dark"] .msg-row.received .msg-doc-card:hover {{ background: #1E293B; }}
[data-theme="dark"] .msg-row.received .msg-doc-icon {{ background: #1E293B; color: #38BDF8; }}
.view-once-btn {{
  display: inline-flex; align-items: center; gap: 8px; padding: 8px 12px; border-radius: 12px;
  border: 1px dashed var(--accent); background: rgba(14, 116, 144, 0.14); color: var(--text-main);
  font-size: 0.84rem; font-weight: 600; cursor: pointer;
}}
.view-once-btn.opened {{ opacity: 0.65; cursor: default; border-style: solid; border-color: var(--border-color); background: transparent; }}
.msg-sticker {{ display: inline-flex; flex-direction: column; align-items: center; gap: 4px; padding: 6px 10px; }}
.msg-sticker-art {{ font-size: 3rem; line-height: 1.1; }}
.msg-sticker-label {{ font-size: 0.72rem; font-weight: 600; opacity: 0.82; }}

.presence-bar {{
  display: inline-flex; align-items: center; gap: 8px; align-self: flex-start;
  margin: 0 0 6px 16px; padding: 5px 12px; border-radius: 999px;
  background: var(--bg-glass); border: 1px solid rgba(14, 116, 144, 0.28);
  font-size: 0.78rem; font-weight: 600; color: var(--accent);
}}
.presence-pulse {{ width: 8px; height: 8px; border-radius: 50%; background: var(--accent); animation: radarPulse 1.6s infinite; }}

#chat-screen.privacy-on .msg-bubble,
#chat-screen.privacy-on .sidebar-chat-preview,
#chat-screen.privacy-on .sidebar-chat-name,
#chat-screen.privacy-on .peer-name,
#chat-screen.privacy-on .pinned-banner-text {{ filter: blur(8px); opacity: 0.45; transition: filter 0.16s ease, opacity 0.16s ease; }}
#chat-screen.privacy-on .msg-bubble:hover,
#chat-screen.privacy-on .msg-bubble:active,
#chat-screen.privacy-on .sidebar-chat-item:hover .sidebar-chat-preview,
#chat-screen.privacy-on .sidebar-chat-item:hover .sidebar-chat-name {{ filter: blur(0); opacity: 1; }}
.btn-icon.privacy-active {{ color: var(--accent); background: rgba(14, 116, 144, 0.14); }}

.scroll-bottom-btn {{
  position: fixed; right: 18px; bottom: 76px; width: 38px; height: 38px; border-radius: 50%;
  border: 1px solid var(--border-color); background: var(--bg-card); color: var(--accent);
  box-shadow: var(--shadow); cursor: pointer; display: flex; align-items: center; justify-content: center; z-index: 15;
}}
.scroll-bottom-btn svg {{ width: 19px; height: 19px; }}

.upload-progress {{ background: var(--bg-card); border-top: 1px solid var(--border-color); padding: 8px 14px; font-size: 0.8rem; }}
.progress-track {{ height: 5px; background: var(--bg-main); border-radius: 4px; overflow: hidden; margin-top: 5px; }}
.progress-fill {{ height: 100%; width: 0%; background: var(--accent); transition: width 0.2s; }}
.reply-preview {{
  background: var(--bg-card); border-top: 1px solid var(--border-color); border-left: 4px solid var(--accent);
  padding: 8px 12px; display: flex; align-items: center; justify-content: space-between; gap: 8px;
}}
.reply-preview-body {{ min-width: 0; flex: 1; }}
.reply-preview-title {{ display: block; font-size: 0.75rem; font-weight: 700; color: var(--accent); }}
.reply-preview-text {{ display: block; font-size: 0.82rem; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}

.chat-input-bar {{
  flex-shrink: 0; background: var(--bg-glass); border: 1px solid var(--border-color); border-radius: 22px;
  width: calc(100% - 24px); margin: 4px 12px 16px; padding: 5px 8px;
  display: flex; align-items: flex-end; gap: 5px; box-shadow: var(--composer-shadow);
}}
.input-center {{ flex: 1; min-width: 0; }}
.chat-input-bar textarea {{
  width: 100%; max-height: 110px; padding: 9px 10px; border-radius: 16px; border: none;
  background: transparent; color: var(--text-main); font-family: inherit; font-size: 0.93rem;
  line-height: 1.35; resize: none; outline: none;
}}
.btn-send {{ background: var(--primary); color: #fff; border-radius: 50%; }}
.btn-send:hover:not(:disabled) {{ background: var(--primary-hover); color: #fff; }}

.chat-info-panel {{
  width: 280px; flex-shrink: 0; border-left: 1px solid var(--border-color);
  background: var(--bg-card); display: flex; flex-direction: column; height: 100%; overflow-y: auto;
}}
@media (max-width: 960px) {{ .chat-info-panel {{ position: fixed; inset: 0; width: 100%; z-index: 45; }} }}
.chat-info-body {{ padding: 14px; display: flex; flex-direction: column; gap: 14px; }}
.chat-info-profile {{ display: flex; flex-direction: column; align-items: center; gap: 6px; text-align: center; padding-bottom: 12px; border-bottom: 1px solid var(--border-color); }}
.chat-info-section {{ border-bottom: 1px solid var(--border-color); padding-bottom: 12px; }}
.chat-color-swatches {{ display: flex; gap: 8px; }}
.color-swatch {{ width: 24px; height: 24px; border-radius: 50%; border: 2px solid transparent; cursor: pointer; }}
.color-swatch.active {{ border-color: var(--text-main); transform: scale(1.12); }}
.chat-info-media-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }}
.chat-info-media-thumb {{ width: 100%; aspect-ratio: 1; object-fit: cover; border-radius: 6px; cursor: pointer; border: 1px solid var(--border-color); }}

.drawer {{ position: fixed; inset: 0; z-index: 60; display: flex; }}
.drawer-backdrop {{ position: absolute; inset: 0; background: rgba(0, 0, 0, 0.55); }}
.drawer-content {{
  position: relative; width: 280px; max-width: 85vw; height: 100%;
  background: var(--bg-card); border-right: 1px solid var(--border-color);
  display: flex; flex-direction: column; z-index: 1; animation: drawerIn 0.22s ease both;
}}
.drawer-header {{ padding: 16px; border-bottom: 1px solid var(--border-color); display: flex; align-items: center; justify-content: space-between; }}
.user-info {{ display: flex; align-items: center; gap: 10px; }}
.my-name {{ display: block; font-weight: 700; font-size: 0.96rem; }}
.my-status {{ display: block; font-size: 0.74rem; color: var(--success); }}
.drawer-nav ul {{ list-style: none; padding: 8px; }}
.drawer-item {{
  width: 100%; text-align: left; background: none; border: none; color: var(--text-main);
  padding: 11px 14px; border-radius: 10px; font-size: 0.92rem; cursor: pointer;
}}
.drawer-item:hover {{ background: var(--bg-elevated); }}
.drawer-item.danger {{ color: var(--danger); }}
.divider {{ height: 1px; background: var(--border-color); margin: 6px 0; }}

dialog.modal {{
  margin: auto; border: 1px solid var(--border-color); border-radius: 16px;
  background: var(--bg-card); color: var(--text-main); width: min(92vw, 460px);
  max-height: 85vh; padding: 0; box-shadow: var(--shadow);
}}
dialog.modal::backdrop {{ background: rgba(0, 0, 0, 0.65); }}
dialog.modal.modal-full {{ width: 96vw; max-width: 900px; background: #000; }}
.modal-header {{ padding: 14px 16px; border-bottom: 1px solid var(--border-color); display: flex; align-items: center; justify-content: space-between; }}
.modal-header h2 {{ font-size: 1.02rem; }}
.modal-body {{ padding: 16px; overflow-y: auto; max-height: 70vh; }}
.settings-section {{ margin-bottom: 16px; }}
.settings-section h3 {{ font-size: 0.84rem; color: var(--text-muted); margin-bottom: 8px; }}
.theme-options {{ display: flex; flex-wrap: wrap; gap: 8px; }}
.theme-option {{
  padding: 7px 14px; border-radius: 10px; border: 1px solid var(--border-color);
  background: var(--bg-main); color: var(--text-main); cursor: pointer; font-size: 0.85rem;
  display: inline-flex; align-items: center; gap: 6px;
}}
.dp-settings-row {{ display: flex; align-items: center; gap: 12px; }}
.search-input-wrapper input {{
  width: 100%; padding: 9px 12px; border-radius: 10px;
  border: 1px solid var(--border-color); background: var(--bg-main); color: var(--text-main); margin-bottom: 10px;
}}
.pinned-list, .search-results, .modal-list {{ list-style: none; display: flex; flex-direction: column; gap: 8px; }}
.modal-list li, .list-item-card {{
  padding: 10px 12px; border-radius: 10px; background: var(--bg-main);
  border: 1px solid var(--border-color); cursor: pointer; font-size: 0.88rem;
}}
.list-item-meta {{ font-size: 0.72rem; color: var(--text-muted); margin-top: 4px; }}
.empty-state {{ text-align: center; color: var(--text-muted); font-size: 0.86rem; padding: 16px 0; }}
.media-modal-actions {{ position: absolute; top: 10px; right: 10px; display: flex; gap: 8px; z-index: 2; }}
.media-modal-btn {{ background: rgba(0, 0, 0, 0.65); color: #fff; text-decoration: none; }}
.media-container {{ display: flex; align-items: center; justify-content: center; padding: 12px; }}
.media-container img, .media-container video {{ max-width: 100%; max-height: 80vh; border-radius: 8px; }}
.media-send-preview {{ display: flex; flex-direction: column; align-items: center; gap: 6px; background: var(--bg-main); border: 1px solid var(--border-color); border-radius: 12px; padding: 10px; }}
.media-send-preview img, .media-send-preview video {{ max-width: 100%; max-height: 240px; border-radius: 8px; object-fit: contain; }}
.media-send-meta {{ font-size: 0.76rem; color: var(--text-muted); }}
.media-edit-toolbar {{ display: flex; gap: 6px; flex-wrap: wrap; align-items: center; margin-top: 10px; }}
.media-edit-toolbar .btn.active {{ background: var(--primary); color: #fff; border-color: var(--primary); }}
.view-once-toggle {{ display: inline-flex; align-items: center; gap: 5px; margin-left: auto; font-size: 0.8rem; cursor: pointer; }}
#media-crop-canvas {{ max-width: 100%; max-height: 260px; border-radius: 10px; cursor: crosshair; touch-action: none; display: block; margin: 0 auto; }}

.emoji-picker {{
  position: fixed; bottom: 68px; left: 12px; width: min(320px, calc(100vw - 24px));
  background: var(--bg-card); border: 1px solid var(--border-color); border-radius: 14px;
  box-shadow: var(--shadow); z-index: 50; padding: 10px;
}}
.emoji-categories {{ display: flex; gap: 6px; margin-bottom: 8px; }}
.emoji-categories button {{ flex: 1; background: var(--bg-main); border: 1px solid var(--border-color); border-radius: 8px; padding: 5px; cursor: pointer; }}
.emoji-categories button[aria-selected="true"] {{ border-color: var(--accent); }}
.emoji-grid {{ display: grid; grid-template-columns: repeat(7, 1fr); gap: 4px; max-height: 180px; overflow-y: auto; }}
.emoji-cell {{ background: none; border: none; font-size: 1.25rem; padding: 5px; border-radius: 8px; cursor: pointer; }}
.emoji-cell:hover {{ background: var(--bg-elevated); }}
.sticker-cell {{
  display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 2px;
  padding: 8px 4px; border-radius: 10px; border: 1px solid var(--border-color);
  background: var(--bg-main); color: var(--text-main); cursor: pointer; font-size: 1.45rem;
}}
.sticker-cell span {{ font-size: 0.68rem; color: var(--text-muted); font-weight: 600; }}
.sticker-cell:hover {{ border-color: var(--primary); transform: scale(1.04); }}

.reaction-picker {{
  position: fixed; background: var(--bg-card); border: 1px solid var(--border-color);
  border-radius: 24px; padding: 6px 10px; display: flex; gap: 6px; box-shadow: var(--shadow); z-index: 70;
}}
.reaction-btn {{ background: none; border: none; font-size: 1.3rem; cursor: pointer; padding: 2px 4px; }}
.context-menu {{
  position: fixed; background: var(--bg-card); border: 1px solid var(--border-color);
  border-radius: 12px; box-shadow: var(--shadow); padding: 6px; min-width: 170px; z-index: 70;
  display: flex; flex-direction: column;
}}
.context-menu-item {{ background: none; border: none; color: var(--text-main); text-align: left; padding: 9px 12px; border-radius: 8px; font-size: 0.88rem; cursor: pointer; }}
.context-menu-item:hover {{ background: var(--bg-elevated); }}
.context-menu-item.danger {{ color: var(--danger); }}
.offline-banner {{ position: fixed; top: 0; left: 0; right: 0; background: #b45309; color: #fff; text-align: center; font-size: 0.8rem; padding: 6px 12px; z-index: 80; }}
.toast {{
  position: fixed; bottom: 72px; left: 50%; transform: translateX(-50%);
  width: max-content; max-width: calc(100vw - 32px); background: var(--bg-elevated);
  color: var(--text-main); border: 1px solid var(--border-color); padding: 9px 16px;
  border-radius: 20px; font-size: 0.84rem; box-shadow: var(--shadow); z-index: 90;
}}
.app-info {{ font-size: 0.82rem; color: var(--text-muted); }}
</style>
</head>
<body>
<div id="app">
  <div id="boot-splash" class="boot-splash">
    <img src="{logo_src}" alt="TH Connect" width="52" height="52" style="border-radius:14px;">
  </div>

  <!-- Auth Screen -->
  <section id="auth-screen" class="screen hidden" role="region" aria-label="Sign in">
    <div class="auth-container">
      <header class="auth-header">
        <img class="logo" src="{logo_src}" alt="TH Connect" width="54" height="54">
        <h1>TH Connect</h1>
        <p class="tagline">Telecom Hub Internal Messenger</p>
      </header>
      <form id="auth-form" novalidate>
        <div class="form-group">
          <label for="username">Username</label>
          <input type="text" id="username" name="username" value="{esc_u}" required minlength="3" maxlength="20" pattern="[a-zA-Z0-9_]+" placeholder="Enter username">
          <span class="error" id="username-error"></span>
        </div>
        <div class="form-group">
          <label for="password">Chat Password</label>
          <input type="password" id="password" name="password" required minlength="6" maxlength="50" placeholder="Enter chat password">
          <span class="error" id="password-error"></span>
        </div>
        <span class="error form-error" id="auth-error"></span>
        <button type="submit" class="btn btn-primary btn-block" id="auth-submit">Sign In</button>
      </form>
      <div class="auth-footer">
        <button type="button" class="btn-text" id="show-register">New Team Member? Create Chat Account</button>
      </div>
    </div>
  </section>

  <!-- Register Screen -->
  <section id="register-screen" class="screen hidden" role="region" aria-label="Create account">
    <div class="auth-container">
      <header class="auth-header">
        <img class="logo" src="{logo_src}" alt="TH Connect" width="54" height="54">
        <h1>TH Connect</h1>
        <p class="tagline">Create Telecom Hub Chat Account</p>
      </header>
      <form id="register-form" novalidate>
        <div class="form-group">
          <label for="reg-username">Username</label>
          <input type="text" id="reg-username" name="username" value="{esc_u}" required minlength="3" maxlength="20" pattern="[a-zA-Z0-9_]+" placeholder="Choose username">
          <span class="error" id="reg-username-error"></span>
        </div>
        <div class="form-group">
          <label for="reg-password">Password</label>
          <input type="password" id="reg-password" name="password" required minlength="8" maxlength="50" placeholder="8+ chars, letter + number">
          <span class="error" id="reg-password-error"></span>
        </div>
        <div class="form-group">
          <label for="reg-confirm">Confirm Password</label>
          <input type="password" id="reg-confirm" name="confirm" required placeholder="Confirm password">
          <span class="error" id="reg-confirm-error"></span>
        </div>
        <div class="form-group">
          <label for="reg-invite">Team Invite Code</label>
          <input type="text" id="reg-invite" name="invite" required placeholder="Enter team invite code">
        </div>
        <span class="error form-error" id="reg-error"></span>
        <button type="submit" class="btn btn-primary btn-block" id="register-submit">Create Account</button>
      </form>
      <div class="auth-footer">
        <button type="button" class="btn-text" id="show-login">Already have an account? Sign In</button>
      </div>
    </div>
  </section>

  <!-- Main Chat Screen -->
  <section id="chat-screen" class="screen hidden" role="region" aria-label="TH Connect">
    <div class="chat-shell no-chat-open">
      <aside class="chat-sidebar" id="chat-sidebar" aria-label="Chats">
        <div class="sidebar-top">
          <div class="sidebar-brand">
            <span class="sidebar-brand-icon">
              <img src="{logo_src}" alt="TH" style="width:26px;height:26px;display:block;object-fit:cover;border-radius:7px;">
            </span>
            <span class="sidebar-title">TH Connect</span>
          </div>
          <div style="display:flex;gap:2px;flex-shrink:0;">
            <button type="button" class="btn-icon" id="saved-messages-btn" title="Saved Messages (Personal Notes)">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M19 21l-7-5-7 5V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z"></path></svg>
            </button>
            <button type="button" class="btn-icon" id="new-group-btn" title="New Group">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="9" cy="7" r="4"></circle><path d="M23 21v-2a4 4 0 0 0-3-3.87"></path><path d="M16 3.13a4 4 0 0 1 0 7.75"></path></svg>
            </button>
            <button type="button" class="btn-icon" id="new-chat-btn" title="Start 1-to-1 Chat">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"></path><line x1="12" y1="8" x2="12" y2="14"></line><line x1="9" y1="11" x2="15" y2="11"></line></svg>
            </button>
            <button type="button" class="btn-icon" id="sidebar-menu-btn" title="Menu & Settings">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="1"></circle><circle cx="12" cy="5" r="1"></circle><circle cx="12" cy="19" r="1"></circle></svg>
            </button>
          </div>
        </div>
        <div class="sidebar-search-bar">
          <input type="text" id="sidebar-search-input" placeholder="Search chats..." autocomplete="new-password" readonly onfocus="this.removeAttribute('readonly')">
        </div>
        <div class="sidebar-tabs" id="sidebar-tabs" role="tablist">
          <button type="button" class="sidebar-tab active" data-tab="all" role="tab" aria-selected="true">All</button>
          <button type="button" class="sidebar-tab" data-tab="unread" role="tab" aria-selected="false">Unread</button>
          <button type="button" class="sidebar-tab" data-tab="pinned" role="tab" aria-selected="false">Pinned</button>
          <button type="button" class="sidebar-tab" data-tab="groups" role="tab" aria-selected="false">Groups</button>
        </div>
        <div class="sidebar-requests hidden" id="sidebar-requests"></div>
        <div class="sidebar-list" id="sidebar-chats-list"></div>
      </aside>
      <div class="sidebar-resizer" id="sidebar-resizer" role="separator"></div>

      <div class="chat-main-pane">
        <div class="chat-welcome" id="chat-welcome">
          <div class="welcome-card">
            <div class="welcome-emblem">
              <svg viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"></path></svg>
            </div>
            <h2>Select a conversation</h2>
            <p class="welcome-hint">Choose a teammate from Chats or start a new chat below</p>
            <div class="welcome-online-chips hidden" id="welcome-online-chips"></div>
            <div class="welcome-unread-list hidden" id="welcome-unread-list"></div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;justify-content:center;margin-top:4px;">
              <button type="button" class="btn btn-primary btn-sm" id="welcome-new-chat-btn">+ New Chat</button>
              <button type="button" class="btn btn-secondary btn-sm" id="welcome-saved-btn">★ Saved Notes</button>
            </div>
          </div>
        </div>

        <div class="chat-active-view hidden" id="chat-active-view">
          <header class="chat-header">
            <button type="button" class="btn-icon" id="close-chat-btn" title="Close Chat (Esc)">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
            </button>
            <div class="chat-header-info" id="chat-header-info">
              <div class="avatar-sm" id="peer-avatar">T</div>
              <div class="peer-meta">
                <div style="display:flex;align-items:center;gap:4px;">
                  <span class="peer-name" id="peer-name">Partner</span>
                  <button type="button" class="btn-icon" id="edit-peer-name-btn" title="Set custom nickname (only for you)" style="width:22px;height:22px;min-width:22px;padding:2px;opacity:0.7;">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" style="width:13px;height:13px;"><path d="M12 20h9"></path><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"></path></svg>
                  </button>
                </div>
                <span class="peer-status" id="peer-status">Offline</span>
              </div>
            </div>
            <div class="chat-header-actions">
              <button type="button" class="btn-icon" id="quick-switch-btn" title="Quick Jump (Ctrl+K)">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"></circle><line x1="21" y1="21" x2="16.65" y2="16.65"></line></svg>
              </button>
              <button type="button" class="btn-icon" id="dnd-toggle-btn" title="Sound / DND Toggle">
                <svg id="dnd-bell-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"></path><path d="M13.73 21a2 2 0 0 1-3.46 0"></path></svg>
              </button>
              <button type="button" class="btn-icon" id="privacy-btn" title="Office Privacy Shield (Alt+P)">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path></svg>
              </button>
              <button type="button" class="btn-icon" id="chat-more-btn" title="More options" aria-expanded="false">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="5" r="1.5"></circle><circle cx="12" cy="12" r="1.5"></circle><circle cx="12" cy="19" r="1.5"></circle></svg>
              </button>
              <div class="chat-more-menu hidden" id="chat-more-menu" role="menu">
                <button type="button" class="context-menu-item" id="chat-info-btn" role="menuitem">Chat Info &amp; Color</button>
                <button type="button" class="context-menu-item" id="search-open-btn" role="menuitem">Search Messages</button>
                <button type="button" class="context-menu-item" id="pin-chat-btn" role="menuitem">Pin / Unpin Chat</button>
                <button type="button" class="context-menu-item" id="mark-unread-btn" role="menuitem">Mark as Unread</button>
                <button type="button" class="context-menu-item" id="export-chat-btn" role="menuitem">Export Chat (.txt)</button>
                <button type="button" class="context-menu-item" id="notif-btn" role="menuitem">Notifications</button>
                <button type="button" class="context-menu-item danger" id="clear-chat-btn" role="menuitem">Clear / Delete Chat</button>
                <button type="button" class="context-menu-item" id="menu-close-chat-btn" role="menuitem">Close Chat</button>
              </div>
            </div>
          </header>

          <div class="pinned-banner hidden" id="pinned-banner" role="button" tabindex="0">
            <span class="pinned-badge">PIN</span>
            <span class="pinned-banner-text" id="pinned-banner-text"></span>
          </div>

          <main class="messages-container" id="messages-container" role="log" aria-live="polite">
            <div class="messages-list" id="messages-list">
              <div class="empty-chat"><p>No messages yet. Say hello!</p></div>
            </div>
            <button type="button" class="scroll-bottom-btn hidden" id="scroll-bottom-btn" aria-label="Scroll to bottom">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="6 9 12 15 18 9"></polyline></svg>
            </button>
          </main>

          <div class="presence-bar hidden" id="presence-bar">
            <span class="presence-pulse"></span>
            <span id="presence-label"></span>
          </div>

          <div class="upload-progress hidden" id="upload-progress">
            <span id="upload-label">Uploading... 0%</span>
            <div class="progress-track"><div class="progress-fill" id="upload-fill"></div></div>
          </div>

          <div class="reply-preview hidden" id="reply-preview">
            <div class="reply-preview-body">
              <span class="reply-preview-title" id="reply-preview-title">Replying to</span>
              <span class="reply-preview-text" id="reply-preview-text"></span>
            </div>
            <button type="button" class="btn-icon" id="cancel-reply-btn" aria-label="Cancel">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
            </button>
          </div>

          <footer class="chat-input-bar">
            <input type="file" id="media-input" accept="image/*,video/*,.pdf,.doc,.docx,.xls,.xlsx,.csv,.txt,.zip" multiple hidden>
            <button type="button" class="btn-icon" id="attach-btn" title="Photo / Video / Excel / PDF / Doc (Max 50MB)">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.49"></path></svg>
            </button>
            <button type="button" class="btn-icon" id="emoji-btn" title="Emoji &amp; Stickers">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><path d="M8 14s1.5 2 4 2 4-2 4-2"></path><line x1="9" y1="9" x2="9.01" y2="9"></line><line x1="15" y1="9" x2="15.01" y2="9"></line></svg>
            </button>
            <div class="input-center">
              <textarea id="message-input" placeholder="Message..." rows="1" maxlength="4000"></textarea>
            </div>
            <button type="button" class="btn-icon" id="schedule-open-btn" title="Schedule Message">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"></circle><polyline points="12 6 12 12 16 14"></polyline></svg>
            </button>
            <button type="button" class="btn-icon btn-send" id="send-btn" disabled>
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="22" y1="2" x2="11" y2="13"></line><polygon points="22 2 15 22 11 13 2 9 22 2"></polygon></svg>
            </button>
          </footer>
        </div>
      </div>

      <!-- Right Chat Info Panel (No Chat Wallpaper) -->
      <aside class="chat-info-panel hidden" id="chat-info-panel" aria-label="Chat Info">
        <header class="modal-header" style="padding:12px 14px;">
          <h2 style="font-size:0.95rem;margin:0;">Chat Info</h2>
          <button type="button" class="btn-icon" id="chat-info-close-btn" aria-label="Close">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
          </button>
        </header>
        <div class="chat-info-body">
          <div class="chat-info-profile">
            <div class="avatar-md" id="info-peer-avatar">P</div>
            <strong id="info-peer-name">Partner</strong>
            <span class="hint" id="info-peer-status">Offline</span>
            <span class="hint hidden" id="info-peer-bio" style="font-style:italic;"></span>
          </div>
          <div class="chat-info-section">
            <label class="view-once-toggle" style="width:100%;justify-content:space-between;">
              <span>Mute Notifications</span>
              <input type="checkbox" id="chat-mute-chk">
            </label>
          </div>
          <div class="chat-info-section">
            <span style="font-size:0.8rem;font-weight:600;display:block;margin-bottom:6px;">Bubble Theme</span>
            <div class="chat-color-swatches" id="chat-color-swatches">
              <button type="button" class="color-swatch active" data-color="default" style="background:#0E7490;" title="Ocean Teal"></button>
              <button type="button" class="color-swatch" data-color="slate" style="background:#334155;" title="Slate"></button>
              <button type="button" class="color-swatch" data-color="emerald" style="background:#047857;" title="Emerald"></button>
              <button type="button" class="color-swatch" data-color="blue" style="background:#0284C7;" title="Cobalt Blue"></button>
              <button type="button" class="color-swatch" data-color="indigo" style="background:#4338CA;" title="Indigo"></button>
              <button type="button" class="color-swatch" data-color="amber" style="background:#B45309;" title="Amber"></button>
            </div>
          </div>
          <div class="chat-info-section hidden" id="group-admin-section">
            <span style="font-size:0.8rem;font-weight:600;display:block;margin-bottom:8px;">Group Settings</span>
            <div style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:8px;">
              <input type="file" id="group-icon-edit-file" accept="image/*" hidden>
              <button type="button" class="btn btn-secondary btn-sm" id="group-icon-edit-btn">Change Group Icon</button>
              <button type="button" class="btn btn-secondary btn-sm" id="group-leave-btn">Leave Group</button>
              <button type="button" class="btn btn-sm hidden" id="group-delete-btn" style="background:rgba(220,38,38,0.1);color:#dc2626;border:1px solid rgba(220,38,38,0.3);">Delete Group</button>
            </div>
            <div id="group-add-member-wrap" class="hidden" style="display:flex;gap:6px;margin-bottom:8px;">
              <select id="group-add-member-sel" style="flex:1;min-width:0;padding:6px 8px;border-radius:8px;border:1px solid var(--border-color);background:var(--bg-main);color:var(--text-main);font-size:0.82rem;"></select>
              <button type="button" class="btn btn-primary btn-sm" id="group-add-member-btn">+ Add</button>
            </div>
            <div id="group-members-manage" style="display:flex;flex-direction:column;gap:6px;font-size:0.82rem;"></div>
          </div>
          <div class="chat-info-section">
            <button type="button" class="btn btn-sm" id="info-clear-chat-btn" style="width:100%;background:rgba(220,38,38,0.08);color:#dc2626;border:1px solid rgba(220,38,38,0.28);">Clear / Delete Chat</button>
          </div>
          <div class="chat-info-section" style="border-bottom:none;">
            <span style="font-size:0.8rem;font-weight:600;display:block;margin-bottom:8px;">Shared Media &amp; Docs</span>
            <div class="chat-info-media-grid" id="chat-info-media-grid"></div>
          </div>
        </div>
      </aside>
    </div>
  </section>

  <!-- Drawer -->
  <aside class="drawer hidden" id="drawer" role="dialog" aria-modal="true">
    <div class="drawer-backdrop" id="drawer-backdrop"></div>
    <div class="drawer-content">
      <header class="drawer-header">
        <div class="user-info">
          <div class="avatar-md" id="my-avatar">T</div>
          <div>
            <span class="my-name" id="my-name">User</span>
            <span class="my-status" id="my-status">Online</span>
          </div>
        </div>
        <button type="button" class="btn-icon" id="close-drawer">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
        </button>
      </header>
      <div style="padding:10px 10px 0;display:flex;gap:6px;">
        <button type="button" class="btn btn-primary btn-sm" style="flex:1;" id="drawer-new-chat-btn">+ 1-to-1 Chat</button>
        <button type="button" class="btn btn-secondary btn-sm" style="flex:1;" id="drawer-new-group-btn">+ New Group</button>
      </div>
      <nav class="drawer-nav">
        <ul>
          <li><button type="button" class="drawer-item" id="drawer-saved-btn">Saved Messages</button></li>
          <li><button type="button" class="drawer-item" data-screen="starred">Starred Messages</button></li>
          <li><button type="button" class="drawer-item" data-screen="pinned">Pinned Messages</button></li>
          <li><button type="button" class="drawer-item" data-screen="search">Search Messages</button></li>
          <li><button type="button" class="drawer-item" data-screen="settings">Settings</button></li>
        </ul>
      </nav>
    </div>
  </aside>

  <!-- Modals -->
  <dialog class="modal" id="new-group-modal"><div class="modal-card"><header class="modal-header"><h2>Create Private Group</h2><button type="button" class="btn-icon modal-close-btn" data-close="new-group-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><form id="new-group-form"><div class="form-group"><label for="group-name-input">Group Name</label><input type="text" id="group-name-input" required maxlength="35" placeholder="e.g. CC Rates Desk / Team" autocomplete="off"></div><div class="form-group"><label for="group-icon-file">Group Icon (optional)</label><input type="file" id="group-icon-file" accept="image/*"></div><div class="form-group"><label>Select Members</label><div id="group-members-checklist" style="max-height:170px;overflow-y:auto;display:flex;flex-direction:column;gap:6px;padding:6px;border:1px solid var(--border-color);border-radius:8px;"></div></div><button type="submit" class="btn btn-primary btn-block">Create Group</button></form></div></div></dialog>

  <dialog class="modal" id="new-chat-modal"><div class="modal-card"><header class="modal-header"><h2>Start 1-to-1 Chat</h2><button type="button" class="btn-icon modal-close-btn" data-close="new-chat-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><div id="team-roster-chips" style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:10px;"></div><form id="new-chat-form"><div class="form-group"><label for="partner-username-input">Teammate's Exact Username</label><input type="text" id="partner-username-input" required placeholder="e.g. arhama" autocomplete="off"><span class="error" id="new-chat-error"></span></div><button type="submit" class="btn btn-primary btn-block">Send Chat Request</button></form></div></div></dialog>

  <dialog class="modal" id="rename-peer-modal"><div class="modal-card"><header class="modal-header"><h2>Rename Contact (Private)</h2><button type="button" class="btn-icon modal-close-btn" data-close="rename-peer-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><form id="rename-peer-form"><div class="form-group"><label for="rename-peer-input">Custom Name (only visible to you)</label><input type="text" id="rename-peer-input" maxlength="25" placeholder="Leave empty for original name" autocomplete="off"></div><div style="display:flex;gap:8px;justify-content:flex-end;"><button type="button" class="btn btn-secondary btn-sm" id="rename-peer-reset">Reset</button><button type="submit" class="btn btn-primary btn-sm">Save</button></div></form></div></div></dialog>

  <dialog class="modal" id="settings-modal"><div class="modal-card"><header class="modal-header"><h2>Chat Settings</h2><button type="button" class="btn-icon modal-close-btn" data-close="settings-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body">
    <section class="settings-section"><h3>Profile Photo (DP)</h3><div class="dp-settings-row"><div class="avatar-md" id="my-dp-preview">T</div><div style="display:flex;flex-direction:column;gap:6px;flex:1;"><div style="display:flex;gap:6px;flex-wrap:wrap;"><input type="file" id="my-dp-file" accept="image/*" hidden><button type="button" class="btn btn-primary btn-sm" id="my-dp-upload-btn">Upload Photo</button><button type="button" class="btn btn-secondary btn-sm" id="my-dp-remove-btn">Remove</button></div><label style="font-size:12px;color:var(--text-muted);display:flex;align-items:center;gap:6px;"><span>Who can see DP:</span><select id="dp-privacy-select" style="padding:4px 8px;border-radius:6px;border:1px solid var(--border-color);background:var(--bg-main);color:var(--text-main);font-size:12px;"><option value="all">Everyone</option><option value="contacts">Contacts Only</option><option value="nobody">Nobody</option></select></label></div></div><div style="display:flex;gap:6px;margin-top:10px;align-items:center;"><input type="text" id="my-bio-input" maxlength="50" placeholder="Your Status / Bio (e.g. Available, Desk Busy)..." style="flex:1;padding:7px 10px;border-radius:8px;border:1px solid var(--border-color);background:var(--bg-main);color:var(--text-main);font-size:0.84rem;"><button type="button" class="btn btn-primary btn-sm" id="my-bio-save-btn">Save</button></div></section>
    <section class="settings-section"><h3>Privacy &amp; Sound</h3><label class="view-once-toggle" style="margin-bottom:8px;"><input type="checkbox" id="auto-clear-clipboard-chk"><span>Auto-clear copied text after 30s</span></label><div style="display:flex;align-items:center;gap:8px;margin-top:6px;"><label for="notif-sound-select" style="font-size:0.84rem;">Notification Tone:</label><select id="notif-sound-select" style="flex:1;padding:5px 8px;border-radius:8px;border:1px solid var(--border-color);background:var(--bg-main);color:var(--text-main);font-size:0.82rem;"><option value="chime">Soft Chime</option><option value="bell">Crystal Bell</option><option value="pop">Warm Pop</option><option value="pulse">Double Pulse</option><option value="mute">Silent (Mute)</option></select><button type="button" class="btn btn-secondary btn-sm" id="notif-sound-test-btn">Test</button></div></section>
    <section class="settings-section" style="margin-bottom:0;"><p class="app-info">Signed in automatically via Telecom Hub as <strong>@{esc_u}</strong></p></section>
  </div></div></dialog>

  <dialog class="modal" id="starred-modal"><div class="modal-card"><header class="modal-header"><h2>Starred Messages</h2><button type="button" class="btn-icon modal-close-btn" data-close="starred-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><ul class="pinned-list" id="starred-list"></ul><p class="empty-state hidden" id="starred-empty">No starred messages</p></div></div></dialog>
  <dialog class="modal" id="pinned-modal"><div class="modal-card"><header class="modal-header"><h2>Pinned Messages</h2><button type="button" class="btn-icon modal-close-btn" data-close="pinned-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><ul class="pinned-list" id="pinned-list"></ul><p class="empty-state hidden" id="pinned-empty">No pinned messages</p></div></div></dialog>
  <dialog class="modal" id="search-modal"><div class="modal-card"><header class="modal-header"><h2>Search Messages</h2><button type="button" class="btn-icon modal-close-btn" data-close="search-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><div class="search-input-wrapper"><input type="search" id="search-input" placeholder="Search messages or filenames..." autocomplete="off"></div><div class="search-filter-pills" id="search-filter-pills"><button type="button" class="search-filter-pill active" data-filter="all">All</button><button type="button" class="search-filter-pill" data-filter="docs">Docs / Sheets</button><button type="button" class="search-filter-pill" data-filter="images">Images</button><button type="button" class="search-filter-pill" data-filter="text">Text</button></div><label class="view-once-toggle" style="margin:6px 0;"><input type="checkbox" id="search-scope-global"><span>Search across all chats (Global Search)</span></label><ul class="search-results" id="search-results"></ul><p class="empty-state hidden" id="search-empty">No results found</p></div></div></dialog>
  <dialog class="modal" id="quick-switch-modal"><div class="modal-card"><header class="modal-header"><h2>Quick Switch Chat <span class="quick-switch-hint">Ctrl+K</span></h2><button type="button" class="btn-icon modal-close-btn" data-close="quick-switch-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><div class="search-input-wrapper"><input type="search" id="quick-switch-input" placeholder="Type teammate or group name..." autocomplete="off"></div><ul class="modal-list" id="quick-switch-list"></ul></div></div></dialog>
  <dialog class="modal modal-full" id="media-modal"><div class="media-modal-actions"><button type="button" class="btn-icon media-modal-btn" id="media-copy-btn" title="Copy Image"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path></svg></button><button type="button" class="btn-icon media-modal-btn" id="media-download-btn" title="Download"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg></button><button type="button" class="btn-icon modal-close-btn media-modal-btn" data-close="media-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></div><div class="media-container" id="media-container"></div></dialog>
  <dialog class="modal" id="media-send-modal"><div class="modal-card"><header class="modal-header"><h2>Send Media</h2><button type="button" class="btn-icon" id="media-send-cancel-x"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><div class="media-send-preview" id="media-send-preview"></div><div class="media-edit-toolbar hidden" id="media-edit-toolbar"><button type="button" class="btn btn-secondary btn-sm" id="media-rotate-btn">Rotate 90°</button><button type="button" class="btn btn-secondary btn-sm" id="media-blur-btn">Blur Pen</button><button type="button" class="btn btn-secondary btn-sm" id="media-crop-apply-btn">Crop</button><button type="button" class="btn btn-secondary btn-sm" id="media-crop-reset-btn">Reset</button><label class="view-once-toggle"><input type="checkbox" id="media-view-once-chk"><span>View Once (1)</span></label></div><div class="form-group" style="margin-top:12px;margin-bottom:12px;"><input type="text" id="media-caption-input" placeholder="Add a caption (optional)..." maxlength="1000" autocomplete="off"></div><div style="display:flex;gap:8px;justify-content:flex-end;"><button type="button" class="btn btn-secondary btn-sm" id="media-send-cancel">Cancel</button><button type="button" class="btn btn-primary btn-sm" id="media-send-confirm">Send</button></div></div></div></dialog>
  <dialog class="modal" id="msg-info-modal"><div class="modal-card"><header class="modal-header"><h2>Message Info</h2><button type="button" class="btn-icon modal-close-btn" data-close="msg-info-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body" id="msg-info-body"></div></div></dialog>
  <dialog class="modal" id="schedule-modal"><div class="modal-card"><header class="modal-header"><h2>Schedule Message</h2><button type="button" class="btn-icon modal-close-btn" data-close="schedule-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><form id="schedule-form"><div class="form-group"><label for="schedule-text-input">Message</label><textarea id="schedule-text-input" rows="3" maxlength="4000" required placeholder="Type message to schedule..." style="width:100%;padding:8px;border-radius:8px;border:1px solid var(--border-color);background:var(--bg-main);color:var(--text-main);"></textarea></div><div class="form-group"><label for="schedule-time-input">Send At</label><input type="datetime-local" id="schedule-time-input" required style="width:100%;padding:8px;border-radius:8px;border:1px solid var(--border-color);background:var(--bg-main);color:var(--text-main);"></div><button type="submit" class="btn btn-primary btn-block btn-sm">Schedule Message</button></form></div></div></dialog>
  <dialog class="modal" id="forward-modal"><div class="modal-card"><header class="modal-header"><h2>Forward Message</h2><button type="button" class="btn-icon modal-close-btn" data-close="forward-modal"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg></button></header><div class="modal-body"><ul class="modal-list" id="forward-peer-list"></ul></div></div></dialog>

  <div class="emoji-picker hidden" id="emoji-picker"><div class="emoji-categories" role="tablist"><button type="button" role="tab" data-category="smileys" aria-selected="true">😀</button><button type="button" role="tab" data-category="gestures" aria-selected="false">👍</button><button type="button" role="tab" data-category="hearts" aria-selected="false">❤️</button><button type="button" role="tab" data-category="objects" aria-selected="false">🎉</button><button type="button" role="tab" data-category="stickers" aria-selected="false" title="Quick Stickers">✨</button></div><div class="emoji-grid" id="emoji-grid"></div></div>
  <div class="reaction-picker hidden" id="reaction-picker" role="menu"><button type="button" class="reaction-btn" data-reaction="👍">👍</button><button type="button" class="reaction-btn" data-reaction="❤️">❤️</button><button type="button" class="reaction-btn" data-reaction="😂">😂</button><button type="button" class="reaction-btn" data-reaction="😮">😮</button><button type="button" class="reaction-btn" data-reaction="😢">😢</button><button type="button" class="reaction-btn" data-reaction="😡">😡</button></div>
  <div class="context-menu hidden" id="context-menu" role="menu"><button type="button" class="context-menu-item" data-action="reply">Reply</button><button type="button" class="context-menu-item" data-action="forward">Forward</button><button type="button" class="context-menu-item" data-action="copy">Copy Text</button><button type="button" class="context-menu-item" data-action="react">React</button><button type="button" class="context-menu-item" data-action="star">Star / Unstar</button><button type="button" class="context-menu-item" data-action="pin">Pin / Unpin</button><button type="button" class="context-menu-item" data-action="info">Message Info</button><button type="button" class="context-menu-item" data-action="edit">Edit</button><button type="button" class="context-menu-item danger" data-action="delete">Delete for Everyone</button></div>
  <div class="offline-banner hidden" id="offline-banner"><span>You're offline. Messages will sync when reconnected.</span></div>
  <div class="toast hidden" id="toast" role="status" aria-live="polite"></div>
</div>

<script type="module">
import {{ initializeApp }} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js';
import {{ getAuth, setPersistence, browserLocalPersistence, onAuthStateChanged, signInWithEmailAndPassword, createUserWithEmailAndPassword, updateProfile, updatePassword, reauthenticateWithCredential, EmailAuthProvider, signOut as fbSignOut }} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js';
import {{ initializeFirestore, collection, doc, getDoc, setDoc, updateDoc, deleteDoc, query, where, orderBy, onSnapshot, serverTimestamp }} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js';
import {{ getDatabase, ref as rtdbRef, get as rtdbGet, push as rtdbPush, set as rtdbSet, update as rtdbUpdate, remove as rtdbRemove, onValue as rtdbOnValue, onDisconnect as rtdbOnDisconnect, serverTimestamp as rtdbServerTimestamp }} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-database.js';

const PORTAL_USER = {u_json};
const PORTAL_DISPLAY = {d_json};
const PORTAL_ROLE = {role_json};
const PORTAL_SSO_KEY = {sso_json};
const TEAM_ROSTER = {roster_json};
const HIDDEN_PRESENCE_SET = new Set({hidden_json}.map((x) => String(x || '').toLowerCase()));
const LOGO_URI = {json.dumps(logo_src)};
let SERVER_TIME_OFFSET_MS = 0;
function serverNowMs() {{ return Date.now() + SERVER_TIME_OFFSET_MS; }}
const PRESENCE_TIMEOUT_MS = 10000;
function isPresenceHiddenForPeer(peer) {{
  if (!peer || peer.isSelf || peer.isGroup) return false;
  if (PORTAL_ROLE === 'admin' || PORTAL_ROLE === 'super_admin') return false;
  const h1 = String(peer.usernameLower || '').toLowerCase();
  const h2 = toFbHandle(peer.username || '');
  return (h1 && HIDDEN_PRESENCE_SET.has(h1)) || (h2 && HIDDEN_PRESENCE_SET.has(h2));
}}

const firebaseConfig = {{
  apiKey: "AIzaSyApqUowOBllRyFsxqEGsU1kKCNS6h-4oqQ",
  authDomain: "voxo-web.firebaseapp.com",
  databaseURL: "https://voxo-web-default-rtdb.firebaseio.com",
  projectId: "voxo-web",
  storageBucket: "voxo-web.firebasestorage.app",
  messagingSenderId: "15553763738",
  appId: "1:15553763738:web:89e5f4350455a925400223",
  measurementId: "G-7TLH17SXFC"
}};
const cloudinaryConfig = {{ cloudName: "lvkle7cc", uploadPreset: "voxo_unsigned" }};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
setPersistence(auth, browserLocalPersistence).catch(() => {{}});
const db = initializeFirestore(app, {{ experimentalForceLongPolling: true }});
const rtdb = getDatabase(app);

const USERNAME_RE = /^[a-zA-Z0-9_]{{3,20}}$/;
const STRONG_PASS_RE = /^(?=.*[A-Za-z])(?=.*\\d).{{8,50}}$/;
const INVITE_SHA256 = '88473ceada18624117f0bd62300ac7cd20f5168d3b151ff8a19a0548b946e6e6';
const SESSION_META_KEY = 'th_chat_session_meta';
const IDLE_TTL_MS = 4 * 3600 * 1000;
const ABS_TTL_MS = 12 * 3600 * 1000;
const MAX_FAILS = 5;
const LOCK_MS = 5 * 60 * 1000;
const MAX_MEDIA_BYTES = 50 * 1024 * 1024;
const TH_PREFIX = 'th_';

function toFbHandle(raw) {{
  const clean = String(raw || '').trim().toLowerCase().replace(/^th_/, '');
  return clean ? (TH_PREFIX + clean) : '';
}}
function stripThPrefix(raw) {{
  return String(raw || '').replace(/^th_/i, '').trim();
}}
function getChatId(uid1, uid2) {{ return [uid1, uid2].sort().join('_'); }}
async function sha256Hex(text) {{
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(String(text)));
  return Array.from(new Uint8Array(buf)).map((b) => b.toString(16).padStart(2, '0')).join('');
}}
function getUaFingerprint() {{ return navigator.userAgent.slice(0, 80); }}

const customAuth = {{
  signIn: async (rawUsername, password) => {{
    const rawClean = String(rawUsername || '').trim().replace(/^th_/i, '');
    if (!USERNAME_RE.test(rawClean)) throw new Error('Username must be 3-20 chars (letters, numbers, underscore).');
    if (!password) throw new Error('Password is required.');
    const unameLower = rawClean.toLowerCase();
    const lockRaw = localStorage.getItem(`th_chat_lock_${{unameLower}}`);
    const lock = lockRaw ? JSON.parse(lockRaw) : {{ fails: 0, until: 0 }};
    if (lock.until && Date.now() < lock.until) throw new Error(`Too many failed attempts. Try again in ${{Math.ceil((lock.until - Date.now()) / 1000)}}s.`);

    const fbHandle = toFbHandle(rawClean);
    const email = `${{fbHandle}}@voxo.io`;
    const now = Date.now();
    localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: 'pending', issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
    try {{
      const cred = await signInWithEmailAndPassword(auth, email, password);
      const user = cred.user;
      localStorage.removeItem(`th_chat_lock_${{unameLower}}`);
      localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: user.uid, issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
      try {{
        const mSnap = await rtdbGet(rtdbRef(rtdb, `members/${{user.uid}}`));
        if (!mSnap.exists()) await rtdbSet(rtdbRef(rtdb, `members/${{user.uid}}`), INVITE_SHA256);
      }} catch {{}}
      const disp = stripThPrefix(PORTAL_DISPLAY || user.displayName || rawClean);
      if (user.displayName !== disp) await updateProfile(user, {{ displayName: disp }}).catch(() => {{}});
      setDoc(doc(db, 'usernames', fbHandle), {{ uid: user.uid, username: rawClean, createdAt: serverTimestamp() }}, {{ merge: true }}).catch(() => {{}});
      setDoc(doc(db, 'users', user.uid), {{ uid: user.uid, username: disp, usernameLower: fbHandle, isOnline: true, lastSeen: serverTimestamp() }}, {{ merge: true }}).catch(() => {{}});
      return user;
    }} catch (err) {{
      localStorage.removeItem(SESSION_META_KEY);
      if (err.code === 'auth/user-not-found' || err.code === 'auth/invalid-credential' || err.code === 'auth/wrong-password') {{
        const fails = (lock.fails || 0) + 1;
        const until = fails >= MAX_FAILS ? Date.now() + LOCK_MS : 0;
        try {{ localStorage.setItem(`th_chat_lock_${{unameLower}}`, JSON.stringify({{ fails, until }})); }} catch {{}}
        const rem = Math.max(0, MAX_FAILS - fails);
        throw new Error(rem > 0 ? `Invalid username or password (${{rem}} attempts left).` : 'Account locked for 5 minutes.');
      }}
      throw err;
    }}
  }},
  ensurePortalSso: async (rawUsername, displayName, ssoPassword) => {{
    if (customAuth._ssoPromise) return customAuth._ssoPromise;
    customAuth._ssoPromise = (async () => {{
      const rawClean = stripThPrefix(rawUsername || 'user').toLowerCase();
      const disp = stripThPrefix(displayName || rawClean);
      const fbHandle = toFbHandle(rawClean);
      const email = `${{fbHandle}}@voxo.io`;
      const now = Date.now();
      localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: 'pending', issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
      let user = null;
      try {{
        const cred = await signInWithEmailAndPassword(auth, email, ssoPassword);
        user = cred.user;
      }} catch (err) {{
        if (err.code === 'auth/user-not-found' || err.code === 'auth/invalid-credential' || err.code === 'auth/wrong-password') {{
          try {{
            const cred = await createUserWithEmailAndPassword(auth, email, ssoPassword);
            user = cred.user;
          }} catch (createErr) {{
            localStorage.removeItem(SESSION_META_KEY);
            throw createErr;
          }}
        }} else {{
          localStorage.removeItem(SESSION_META_KEY);
          throw err;
        }}
      }}
      if (!user) throw new Error('Could not initialize TH Connect session.');
      localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: user.uid, issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
      try {{
        const mSnap = await rtdbGet(rtdbRef(rtdb, `members/${{user.uid}}`));
        if (!mSnap.exists()) await rtdbSet(rtdbRef(rtdb, `members/${{user.uid}}`), INVITE_SHA256);
      }} catch {{}}
      if (user.displayName !== disp) await updateProfile(user, {{ displayName: disp }}).catch(() => {{}});
      await setDoc(doc(db, 'usernames', fbHandle), {{ uid: user.uid, username: rawClean, createdAt: serverTimestamp() }}, {{ merge: true }}).catch(() => {{}});
      await setDoc(doc(db, 'users', user.uid), {{ uid: user.uid, username: disp, usernameLower: fbHandle, isOnline: true, notBefore: 0, lastSeen: serverTimestamp() }}, {{ merge: true }}).catch(() => {{}});
      return user;
    }})().finally(() => {{ customAuth._ssoPromise = null; }});
    return customAuth._ssoPromise;
  }},
  signUp: async (rawUsername, password, inviteCode = '') => {{
    const codeHash = await sha256Hex(String(inviteCode || '').trim().toUpperCase());
    if (codeHash !== INVITE_SHA256) throw new Error('Invalid Team Invite Code.');
    const rawClean = String(rawUsername || '').trim().replace(/^th_/i, '');
    if (!USERNAME_RE.test(rawClean)) throw new Error('Username must be 3-20 chars (letters, numbers, underscore).');
    if (!STRONG_PASS_RE.test(password || '')) throw new Error('Password must be 8+ chars with at least 1 letter & 1 number.');
    const fbHandle = toFbHandle(rawClean);
    const unameRef = doc(db, 'usernames', fbHandle);
    try {{
      const ex = await getDoc(unameRef);
      if (ex.exists()) throw new Error('Username already taken.');
    }} catch (e) {{ if (e.message === 'Username already taken.') throw e; }}

    const email = `${{fbHandle}}@voxo.io`;
    const now = Date.now();
    localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: 'pending', issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
    try {{
      const cred = await createUserWithEmailAndPassword(auth, email, password);
      const user = cred.user;
      try {{ await rtdbSet(rtdbRef(rtdb, `members/${{user.uid}}`), codeHash); }}
      catch {{ await user.delete().catch(() => {{}}); throw new Error('Invalid Team Invite Code.'); }}
      localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: user.uid, issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
      await updateProfile(user, {{ displayName: rawClean }});
      await setDoc(unameRef, {{ uid: user.uid, username: rawClean, createdAt: serverTimestamp() }}).catch(() => {{}});
      await setDoc(doc(db, 'users', user.uid), {{ uid: user.uid, username: rawClean, usernameLower: fbHandle, isOnline: true, notBefore: 0, createdAt: serverTimestamp(), lastSeen: serverTimestamp() }}).catch(() => {{}});
      return user;
    }} catch (err) {{
      localStorage.removeItem(SESSION_META_KEY);
      if (err.code === 'auth/email-already-in-use') throw new Error('Username already taken.');
      throw err;
    }}
  }},
  validateSessionTimeout: (touch = false) => {{
    try {{
      const raw = localStorage.getItem(SESSION_META_KEY);
      if (!raw) return false;
      const meta = JSON.parse(raw);
      const now = Date.now();
      if (meta.ua && meta.ua !== getUaFingerprint()) {{ localStorage.removeItem(SESSION_META_KEY); return false; }}
      if (now - meta.issuedAt > ABS_TTL_MS || now - meta.lastActive > IDLE_TTL_MS) {{ localStorage.removeItem(SESSION_META_KEY); return false; }}
      if (touch) {{ meta.lastActive = now; localStorage.setItem(SESSION_META_KEY, JSON.stringify(meta)); }}
      return true;
    }} catch {{ return false; }}
  }},
  touchSessionActivity: () => {{
    const now = Date.now();
    if (customAuth._lastTouch && now - customAuth._lastTouch < 30000) return;
    customAuth._lastTouch = now;
    customAuth.validateSessionTimeout(true);
  }},
  getSessionIssuedAt: () => {{ try {{ const raw = localStorage.getItem(SESSION_META_KEY); return raw ? Number(JSON.parse(raw).issuedAt || 0) : 0; }} catch {{ return 0; }} }},
  forceLogoutAllDevices: async () => {{
    const user = auth.currentUser;
    if (!user) return;
    await Promise.race([
      Promise.all([updateDoc(doc(db, 'users', user.uid), {{ notBefore: Date.now() + 500 }}), rtdbSet(rtdbRef(rtdb, `notBefore/${{user.uid}}`), rtdbServerTimestamp())]),
      new Promise((res) => setTimeout(res, 2500))
    ]).catch(() => {{}});
    customAuth.updateOnlineStatus(false);
    localStorage.removeItem(SESSION_META_KEY);
    await fbSignOut(auth);
  }},
  changePassword: async (curr, nextPw) => {{
    const user = auth.currentUser;
    if (!user || !user.email) throw new Error('Not signed in.');
    if (!STRONG_PASS_RE.test(nextPw || '')) throw new Error('Password must be 8+ chars with at least 1 letter & 1 number.');
    const cred = EmailAuthProvider.credential(user.email, curr);
    await reauthenticateWithCredential(user, cred);
    await updatePassword(user, nextPw);
  }},
  signOut: async () => {{ localStorage.removeItem(SESSION_META_KEY); customAuth.updateOnlineStatus(false); await fbSignOut(auth); }},
  _getPresSid: () => {{
    try {{
      let sid = sessionStorage.getItem('th_chat_pres_sid');
      if (!sid) {{ sid = `s_${{Date.now().toString(36)}}_${{Math.random().toString(36).slice(2, 8)}}`; sessionStorage.setItem('th_chat_pres_sid', sid); }}
      return sid;
    }} catch {{ return 's_default'; }}
  }},
  updateOnlineStatus: (isOnline, forceHeartbeat = false) => {{
    const user = auth.currentUser;
    if (!user) return;
    const next = Boolean(isOnline);
    if (!next && customAuth._lastOnline === false) return;
    if (next && !forceHeartbeat && customAuth._lastOnline === true && customAuth._lastHbAt && (Date.now() - customAuth._lastHbAt < 3500)) return;
    customAuth._lastOnline = next;
    if (next) customAuth._lastHbAt = Date.now();
    const sid = customAuth._getPresSid();
    const presRef = rtdbRef(rtdb, `presence/${{user.uid}}/${{sid}}`);
    try {{
      if (next) {{
        rtdbOnDisconnect(presRef).set({{ isOnline: false, lastSeen: rtdbServerTimestamp() }}).catch(() => {{}});
        rtdbSet(presRef, {{ isOnline: true, lastSeen: rtdbServerTimestamp() }}).catch(() => {{}});
      }} else {{
        rtdbSet(presRef, {{ isOnline: false, lastSeen: rtdbServerTimestamp() }}).catch(() => {{}});
      }}
    }} catch {{}}
  }}
}};

const STICKER_PACK = [
  {{ id: 'stk_love', art: '❤️‍🔥', label: 'Love' }}, {{ id: 'stk_rose', art: '🌹', label: 'Rose' }},
  {{ id: 'stk_hug', art: '🫂', label: 'Hug' }}, {{ id: 'stk_laugh', art: '😂', label: 'Haha' }},
  {{ id: 'stk_clap', art: '👏', label: 'Bravo' }}, {{ id: 'stk_fire', art: '🔥', label: 'Fire' }},
  {{ id: 'stk_sparkles', art: '✨', label: 'Magic' }}, {{ id: 'stk_moon', art: '🌙', label: 'Good Night' }},
  {{ id: 'stk_coffee', art: '☕', label: 'Chai/Coffee' }}, {{ id: 'stk_ok', art: '👌', label: 'Perfect' }},
  {{ id: 'stk_celebrate', art: '🥳', label: 'Party' }}, {{ id: 'stk_heart_hands', art: '🫶', label: 'Always' }}
];
const EMOJI_DATA = {{
  smileys: ['😀','😃','😄','😁','😅','😂','🤣','😊','😇','🙂','😉','😍','🥰','😘','😋','😜','🤪','😎','🤩','🥳','😏','😔','😢','😭','😡','🤯','🤔','🤫','😴'],
  gestures: ['👍','👎','👌','✌️','🤞','🤟','🤘','👏','🙌','🤝','🙏','💪','👋','🫶'],
  hearts: ['❤️','🧡','💛','💚','💙','💜','🖤','🤍','💔','❣️','💕','💞','💓','💖','✨','🔥'],
  objects: ['🎉','🎊','🎁','🎈','📸','🎥','🎵','🎶','📌','✅','⚡','💡','🚀','⭐']
}};
function hasUid(val, uid) {{ return Boolean(val && uid && (Array.isArray(val) ? val.includes(uid) : val[uid])); }}
function summarizePresence(pData) {{
  if (!pData || typeof pData !== 'object') return {{ isOnline: false, lastSeen: 0 }};
  const now = serverNowMs(), FRESH_MS = PRESENCE_TIMEOUT_MS, sessions = [];
  if (typeof pData.isOnline === 'boolean' || typeof pData.lastSeen === 'number') sessions.push({{ isOnline: Boolean(pData.isOnline), lastSeen: Number(pData.lastSeen || 0) }});
  Object.values(pData).forEach((v) => {{ if (v && typeof v === 'object' && ('isOnline' in v || 'lastSeen' in v)) sessions.push({{ isOnline: Boolean(v.isOnline), lastSeen: Number(v.lastSeen || 0) }}); }});
  let anyOnline = false, maxLastSeen = 0;
  sessions.forEach((s) => {{ if (s.lastSeen > maxLastSeen) maxLastSeen = s.lastSeen; if (s.isOnline && (s.lastSeen === 0 || (now - s.lastSeen < FRESH_MS))) anyOnline = true; }});
  return {{ isOnline: anyOnline, lastSeen: maxLastSeen }};
}}
function isPeerCurrentlyOnline(peer) {{
  if (!peer || isPresenceHiddenForPeer(peer)) return false;
  if (!peer.isOnline) return false;
  const lastMs = toMillis(peer.lastSeen);
  return lastMs === 0 || (serverNowMs() - lastMs < PRESENCE_TIMEOUT_MS);
}}
function toMillis(ts) {{
  if (!ts) return 0;
  if (typeof ts === 'number') return ts;
  if (typeof ts.toDate === 'function') return ts.toDate().getTime();
  const n = new Date(ts).getTime();
  return Number.isFinite(n) ? n : 0;
}}
function escapeHtml(str) {{ const div = document.createElement('div'); div.textContent = str == null ? '' : String(str); return div.innerHTML; }}
function formatFileSize(bytes) {{
  const b = Number(bytes || 0);
  if (!Number.isFinite(b) || b <= 0) return '';
  if (b < 1024) return `${{b}} B`;
  if (b < 1048576) return `${{(b / 1024).toFixed(b < 10240 ? 1 : 0)}} KB`;
  return `${{(b / 1048576).toFixed(2)}} MB`;
}}
function getFileExtLabel(name, url) {{
  const src = String(name || url || '').split('?')[0];
  const m = src.match(/\\.([a-z0-9]{{1,6}})$/i);
  return m ? m[1].toUpperCase() : 'FILE';
}}
function looksLikeRateTable(text) {{
  const lines = String(text || '').trim().split(/\\r?\\n/).filter((l) => l.trim().length > 0);
  if (lines.length < 2) return false;
  const delimLines = lines.filter((l) => l.includes('|') || l.includes('\\t')).length;
  if (delimLines >= 2) return true;
  const rateLines = lines.filter((l) => /^[a-z0-9+\\s()._-]{{2,}}\\s+[-–:|]?\\s*\\$?\\d+\\.\\d{{2,6}}/i.test(l.trim())).length;
  return rateLines >= 2;
}}
function tickSvg(isDelivered, isPending = false) {{
  if (isPending) {{
    return '<svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><circle cx="8" cy="8" r="6"></circle><polyline points="8 4.8 8 8 10.2 9.4"></polyline></svg>';
  }}
  if (isDelivered) {{
    return '<svg viewBox="-1 -1 22 16" width="17" height="13" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="1 7.5 4.8 11.2 11.8 2.8"></polyline><polyline points="7 7.5 10.8 11.2 17.8 2.8"></polyline></svg>';
  }}
  return '<svg viewBox="-1 -1 16 16" width="14" height="13" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="2 7.5 5.5 11 12 3"></polyline></svg>';
}}
function isAllowedMediaUrl(url) {{ return typeof url === 'string' && (url.startsWith(`https://res.cloudinary.com/${{cloudinaryConfig.cloudName}}/`) || url.startsWith('https://firebasestorage.googleapis.com/')); }}
function showToast(msg) {{
  const toast = document.getElementById('toast');
  if (!toast) return;
  toast.textContent = msg;
  toast.classList.remove('hidden');
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => toast.classList.add('hidden'), 2800);
}}

const chatEngine = {{
  currentUser: null, currentPeer: null, currentChatId: null,
  messages: [], peers: [], groups: [],
  replyTo: null, editingMsgId: null, activeContextMsgId: null,
  peerUnsubs: {{}}, groupUnsubs: {{}},
  chatUnreadMap: {{}}, knownLastMsgMap: {{}},
  sidebarSearch: '', sidebarTab: 'all', searchFilter: 'all',
  userPrefs: {{ pinnedChats: {{}}, starredMessages: {{}}, manualUnread: {{}}, autoClearClipboard: false, mutedChats: {{}}, chatThemes: {{}}, scheduledMessages: {{}}, clearedChats: {{}} }},
  myProfile: {{ dpUrl: '', dpPrivacy: 'all', bio: '' }},

  saveDraft(cid, val) {{
    if (!cid || !this.currentUser?.uid) return;
    try {{
      const k = `th_draft_${{this.currentUser.uid}}_${{cid}}`;
      if (val && val.trim()) localStorage.setItem(k, val);
      else localStorage.removeItem(k);
    }} catch {{}}
  }},
  loadDraft(cid) {{
    if (!cid || !this.currentUser?.uid) return '';
    try {{ return localStorage.getItem(`th_draft_${{this.currentUser.uid}}_${{cid}}`) || ''; }} catch {{ return ''; }}
  }},
  syncDndButtonUi() {{
    const isDnd = localStorage.getItem('th-chat-dnd') === '1';
    const btn = document.getElementById('dnd-toggle-btn');
    const ic = document.getElementById('dnd-bell-icon');
    if (btn) {{
      btn.title = isDnd ? 'Sound Muted (DND) — click to unmute' : 'Sound ON — click to mute (DND)';
      btn.classList.toggle('privacy-active', isDnd);
    }}
    if (ic) {{
      ic.innerHTML = isDnd
        ? '<path d="M13.73 21a2 2 0 0 1-3.46 0"></path><path d="M18.63 13A17.89 17.89 0 0 1 18 8"></path><path d="M6.26 6.26A5.86 5.86 0 0 0 6 8c0 7-3 9-3 9h14"></path><path d="M18 8a6 6 0 0 0-9.33-5"></path><line x1="1" y1="1" x2="23" y2="23"></line>'
        : '<path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"></path><path d="M13.73 21a2 2 0 0 1-3.46 0"></path>';
    }}
  }},
  updateUnreadBadges() {{
    try {{
      const myUid = this.currentUser?.uid;
      if (!myUid) return;
      const all = [...(this.peers || []), ...(this.groups || [])];
      let totalUnread = 0;
      all.forEach((p) => {{
        const cid = p.chatId || getChatId(myUid, p.uid);
        const clearedAt = Number(this.userPrefs?.clearedChats?.[cid] || 0);
        const effLastMsg = (clearedAt > 0 && toMillis(p.lastMessageTime) <= clearedAt) ? '' : (p.lastMessage || '');
        const isSent = p.lastMessageSender === myUid;
        const hasUnread = Boolean(this.userPrefs?.manualUnread?.[cid]) || (Number(this.chatUnreadMap[cid] || 0) > 0) || (!isSent && Boolean(effLastMsg) && !hasUid(p.lastMessageReadBy, myUid));
        if (hasUnread) totalUnread += Math.max(1, Number(this.chatUnreadMap[cid] || 0));
      }});
      const pDoc = window.parent?.document;
      if (!pDoc) return;
      const baseTitle = 'Telecom Hub';
      pDoc.title = totalUnread > 0 ? `(${{totalUnread}}) ${{baseTitle}}` : baseTitle;
      const radios = pDoc.querySelectorAll('section[data-testid="stSidebar"] div[role="radiogroup"] label');
      radios.forEach((lbl) => {{
        const pEl = lbl.querySelector('p') || lbl;
        const rawTxt = (pEl.textContent || '').trim();
        if (!rawTxt.startsWith('TH Connect')) return;
        let b = lbl.querySelector('.th-sb-unread-pill');
        if (totalUnread > 0) {{
          if (!b) {{
            b = pDoc.createElement('span');
            b.className = 'th-sb-unread-pill';
            b.style.cssText = 'margin-left:auto;background:#0E7490;color:#fff;font-size:0.7rem;font-weight:800;min-width:20px;height:18px;padding:0 6px;border-radius:999px;display:inline-flex;align-items:center;justify-content:center;';
            pEl.style.display = 'flex';
            pEl.style.alignItems = 'center';
            pEl.style.width = '100%';
            pEl.appendChild(b);
          }}
          b.textContent = String(totalUnread);
        }} else if (b) {{
          b.remove();
        }}
      }});
    }} catch {{}}
  }},

  setAvatarContent(el, name, dpUrl, dpPrivacy) {{
    if (!el) return;
    const cleanName = stripThPrefix(name || 'U');
    const initial = (cleanName || 'U').charAt(0).toUpperCase();
    const canShow = Boolean(dpUrl && isAllowedMediaUrl(dpUrl) && dpPrivacy !== 'nobody');
    if (canShow) {{
      el.innerHTML = '';
      const img = document.createElement('img');
      img.className = 'avatar-img'; img.src = dpUrl; img.alt = cleanName;
      img.onerror = () => {{ el.textContent = initial; }};
      el.appendChild(img);
    }} else {{ el.textContent = initial; }}
  }},
  init() {{ this.bindUIEvents(); this.renderEmojiGrid('smileys'); this.syncDndButtonUi(); }},
  showScreen(screenId) {{
    document.getElementById('boot-splash')?.classList.add('hidden');
    ['auth-screen', 'register-screen', 'chat-screen'].forEach((id) => {{ document.getElementById(id)?.classList.toggle('hidden', id !== screenId); }});
  }},
  getPeerName(peer) {{
    if (!peer) return 'Partner';
    if (peer.isSelf) return 'Saved Messages';
    const alias = this.peerAliases?.[peer.uid];
    if (alias) return alias;
    return stripThPrefix(peer.displayName || peer.username || 'Partner');
  }},
  onUserSignedIn(user) {{
    this.currentUser = user;
    this._peersLoaded = false;
    this._autoOpenedOnce = false;
    this.sidebarSearch = '';
    const sInput = document.getElementById('sidebar-search-input');
    if (sInput) sInput.value = '';
    this.showScreen('chat-screen');
    this.closeChat();
    customAuth.updateOnlineStatus(!document.hidden && navigator.onLine);
    const myName = stripThPrefix(user.displayName || PORTAL_DISPLAY || 'User');
    const myNameEl = document.getElementById('my-name');
    const myAvatarEl = document.getElementById('my-avatar');
    if (myNameEl) myNameEl.textContent = myName;
    if (myAvatarEl) myAvatarEl.textContent = myName.charAt(0).toUpperCase();
    this.peerAliases = {{}}; this._clearedAtMap = {{}}; this._rtMetaByChatId = {{}};
    try {{ this.knownLastMsgMap = JSON.parse(localStorage.getItem(`th_chat_notif_${{user.uid}}`) || '{{}}'); }} catch {{ this.knownLastMsgMap = {{}}; }}
    try {{ this._localReadTs = JSON.parse(localStorage.getItem(`th_chat_read_${{user.uid}}`) || '{{}}'); }} catch {{ this._localReadTs = {{}}; }}
    try {{
      const cp = JSON.parse(localStorage.getItem(`th_chat_prefs_${{user.uid}}`) || 'null');
      if (cp) this.userPrefs = {{ ...this.userPrefs, ...cp }};
    }} catch {{}}
    this.listenPeers(); this.listenUserGroups(); this.listenChatRequests();
    this.listenUserPrefs(); this.listenSelfProfile(); this.listenPeerAliases(); this.listenSelfSecurity();
    this.startScheduleChecker();
    clearInterval(this._hbTimer);
    this._hbTimer = setInterval(() => {{
      if (auth.currentUser && !document.hidden && navigator.onLine) {{
        customAuth.updateOnlineStatus(true, true);
      }}
    }}, 4000);
    clearInterval(this._presTickTimer);
    this._presTickTimer = setInterval(() => {{
      if (this.currentPeer) this.updatePeerHeader(this.currentPeer);
      this.renderWelcomeDashboard();
    }}, 2000);
  }},
  onUserSignedOut() {{
    this.cleanupListeners();
    clearInterval(this._scheduleTimer);
    clearInterval(this._hbTimer);
    clearInterval(this._presTickTimer);
    this.currentUser = null; this.currentPeer = null; this.currentChatId = null;
    this.messages = []; this.peers = []; this.groups = [];
    this.showScreen('auth-screen');
  }},
  cleanupListeners() {{
    ['unsubUsers','unsubUserGroups','unsubRequests','unsubUserPrefs','unsubSelfProfile','unsubAliases','unsubSelf','unsubChat','unsubMessages','unsubChatTheme'].forEach((k) => {{
      if (this[k]) {{ try {{ this[k](); }} catch {{}} this[k] = null; }}
    }});
    if (this.peerUnsubs) {{ Object.values(this.peerUnsubs).forEach((u) => u && u()); this.peerUnsubs = {{}}; }}
    if (this.groupUnsubs) {{ Object.values(this.groupUnsubs).forEach((u) => u && u()); this.groupUnsubs = {{}}; }}
  }},
  startScheduleChecker() {{
    clearInterval(this._scheduleTimer);
    this._scheduleTimer = setInterval(async () => {{
      const me = this.currentUser;
      const list = this.userPrefs?.scheduledMessages || {{}};
      if (!me) return;
      const now = Date.now();
      for (const [id, item] of Object.entries(list)) {{
        if (!item?.chatId || !item?.text || !item?.sendAt || item.sendAt > now) continue;
        await rtdbRemove(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/scheduledMessages/${{id}}`)).catch(() => {{}});
        const payload = {{ senderId: me.uid, senderName: stripThPrefix(me.displayName || 'User'), text: item.text, type: 'text', timestamp: rtdbServerTimestamp(), clientTime: Date.now(), readBy: {{ [me.uid]: true }}, reactions: {{}}, pinned: false, deleted: false, edited: false }};
        await Promise.all([
          rtdbPush(rtdbRef(rtdb, `rtMessages/${{item.chatId}}`), payload),
          rtdbSet(rtdbRef(rtdb, `rtChatMeta/${{item.chatId}}`), {{ lastMessage: item.text, lastMessageSender: me.uid, lastMessageReadBy: {{ [me.uid]: true }}, lastMessageDeliveredTo: {{}}, lastMessageTime: rtdbServerTimestamp() }})
        ]).catch(() => {{}});
      }}
    }}, 8000);
  }},
  listenUserPrefs() {{
    if (this.unsubUserPrefs) this.unsubUserPrefs();
    const me = this.currentUser;
    if (!me) return;
    this.unsubUserPrefs = rtdbOnValue(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}`), (snap) => {{
      const val = snap.val() || {{}};
      this.userPrefs = {{
        pinnedChats: val.pinnedChats || {{}}, starredMessages: val.starredMessages || {{}},
        manualUnread: val.manualUnread || {{}}, autoClearClipboard: Boolean(val.autoClearClipboard),
        mutedChats: val.mutedChats || {{}}, chatThemes: val.chatThemes || {{}}, scheduledMessages: val.scheduledMessages || {{}},
        clearedChats: val.clearedChats || {{}}
      }};
      try {{ localStorage.setItem(`th_chat_prefs_${{me.uid}}`, JSON.stringify(this.userPrefs)); }} catch {{}}
      const clipChk = document.getElementById('auto-clear-clipboard-chk');
      if (clipChk) clipChk.checked = this.userPrefs.autoClearClipboard;
      this.renderSidebarPeers();
      this.updatePinChatButton();
      if (this.currentChatId) this.applyChatTheme(this.currentChatId);
      if (this.messages.length) this.renderMessages();
    }});
  }},
  listenSelfProfile() {{
    if (this.unsubSelfProfile) this.unsubSelfProfile();
    const me = this.currentUser;
    if (!me) return;
    this.unsubSelfProfile = rtdbOnValue(rtdbRef(rtdb, `rtProfiles/${{me.uid}}`), (snap) => {{
      const val = snap.val() || {{}};
      this.myProfile = {{ dpUrl: val.dpUrl || '', dpPrivacy: val.dpPrivacy || 'all', bio: val.bio || '' }};
      const myName = stripThPrefix(me.displayName || 'User');
      this.setAvatarContent(document.getElementById('my-avatar'), myName, this.myProfile.dpUrl, 'all');
      this.setAvatarContent(document.getElementById('my-dp-preview'), myName, this.myProfile.dpUrl, 'all');
      const sel = document.getElementById('dp-privacy-select');
      if (sel) sel.value = this.myProfile.dpPrivacy;
      const bioEl = document.getElementById('my-bio-input');
      if (bioEl && document.activeElement !== bioEl) bioEl.value = this.myProfile.bio;
    }});
  }},
  listenPeerAliases() {{
    if (this.unsubAliases) this.unsubAliases();
    const me = this.currentUser;
    if (!me) return;
    this.unsubAliases = rtdbOnValue(rtdbRef(rtdb, `rtAliases/${{me.uid}}`), (snap) => {{
      this.peerAliases = snap.val() || {{}};
      this.renderSidebarPeers();
      if (this.currentPeer) this.updatePeerHeader(this.currentPeer);
    }});
  }},
  listenSelfSecurity() {{
    if (this.unsubSelf) this.unsubSelf();
    const me = this.currentUser;
    if (!me) return;
    const issued = customAuth.getSessionIssuedAt();
    this.unsubSelf = rtdbOnValue(rtdbRef(rtdb, `notBefore/${{me.uid}}`), (snap) => {{
      const nb = Number(snap.val() || 0);
      if (nb > 0 && issued > 0 && issued < nb) {{ showToast('Logged out from all devices.'); customAuth.signOut(); }}
    }});
  }},
  listenPeers() {{
    if (this.unsubUsers) this.unsubUsers();
    if (this.peerUnsubs) {{ Object.values(this.peerUnsubs).forEach((u) => u && u()); this.peerUnsubs = {{}}; }}
    const me = this.currentUser;
    if (!me) return;
    this._fsPeers = []; this._rtPeers = [];
    const attachPeerListeners = (peerUid, chatId, fallbackName) => {{
      if (this.peerUnsubs[peerUid]) return;
      const u1 = onSnapshot(doc(db, 'users', peerUid), (uSnap) => {{
        if (!uSnap.exists()) return;
        const uData = uSnap.data();
        const idx = this.peers.findIndex((p) => p.uid === peerUid);
        if (idx >= 0) {{ const {{ isOnline: _o, lastSeen: _l, ...prof }} = uData; this.peers[idx] = {{ ...this.peers[idx], ...prof }}; }}
        this.renderSidebarPeers();
        if (this.currentPeer?.uid === peerUid) {{ this.currentPeer = {{ ...this.currentPeer, ...uData }}; this.updatePeerHeader(this.currentPeer); }}
      }});
      const u2 = rtdbOnValue(rtdbRef(rtdb, `presence/${{peerUid}}`), (pSnap) => {{
        const patch = summarizePresence(pSnap.val());
        const idx = this.peers.findIndex((p) => p.uid === peerUid);
        if (idx >= 0) this.peers[idx] = {{ ...this.peers[idx], ...patch }};
        this.renderSidebarPeers();
        if (this.currentPeer?.uid === peerUid) {{ this.currentPeer = {{ ...this.currentPeer, ...patch }}; this.updatePeerHeader(this.currentPeer); }}
      }});
      const u3 = rtdbOnValue(rtdbRef(rtdb, `chatSignals/${{chatId}}/${{peerUid}}`), (sSnap) => {{
        const sData = sSnap.val() || {{}};
        const isTyping = Number(sData.typing || 0) > 0 && (Date.now() - Number(sData.typing || 0) < 4500);
        const idx = this.peers.findIndex((p) => p.uid === peerUid);
        if (idx >= 0) this.peers[idx].isTyping = isTyping;
        this.renderSidebarPeers();
      }});
      let rtMetaInit = false;
      const u4 = rtdbOnValue(rtdbRef(rtdb, `rtChatMeta/${{chatId}}`), (mSnap) => {{
        const mData = mSnap.val();
        if (!mData) {{ rtMetaInit = true; return; }}
        const rtAt = Number(mData.lastMessageTime || 0), rtSender = mData.lastMessageSender || '';
        const rtDelivered = mData.lastMessageDeliveredTo || {{}};
        if (rtSender && rtSender !== me.uid && !hasUid(rtDelivered, me.uid)) {{
          const dNow = Date.now();
          rtdbUpdate(rtdbRef(rtdb, `rtChatMeta/${{chatId}}/lastMessageDeliveredTo`), {{ [me.uid]: dNow }}).catch(() => {{}});
          rtDelivered[me.uid] = dNow;
        }}
        if (rtSender === me.uid) delete this.chatUnreadMap[chatId];
        if (rtMetaInit && rtAt > 0 && rtAt > (this.knownLastMsgMap[chatId] || 0) && rtSender && rtSender !== me.uid) {{
          if (this.currentChatId !== chatId) this.chatUnreadMap[chatId] = (this.chatUnreadMap[chatId] || 0) + 1;
          if (this.currentChatId !== chatId || document.hidden) this.notifyIncoming({{ chatId, senderName: stripThPrefix(fallbackName), text: mData.lastMessage || 'New message' }}, true);
        }}
        rtMetaInit = true;
        if (rtAt > 0) {{
          this.knownLastMsgMap[chatId] = Math.max(this.knownLastMsgMap[chatId] || 0, rtAt);
          try {{ localStorage.setItem(`th_chat_notif_${{me.uid}}`, JSON.stringify(this.knownLastMsgMap)); }} catch {{}}
        }}
        const prevMeta = this._rtMetaByChatId?.[chatId] || {{}};
        const mergedRead = {{ ...(prevMeta.lastMessageReadBy || {{}}), ...(mData.lastMessageReadBy || {{}}) }};
        const mergedDeliv = {{ ...(prevMeta.lastMessageDeliveredTo || {{}}), ...rtDelivered }};
        const metaPatch = {{ _rtMetaAt: rtAt, lastMessage: mData.lastMessage ?? '', lastMessageSender: rtSender, lastMessageReadBy: mergedRead, lastMessageDeliveredTo: mergedDeliv, lastMessageTime: rtAt || null }};
        this._rtMetaByChatId[chatId] = metaPatch;
        const idx = this.peers.findIndex((p) => p.uid === peerUid);
        if (idx >= 0) {{
          this.peers[idx] = {{ ...this.peers[idx], ...metaPatch }};
          this.renderSidebarPeers();
        }}
        if (this.currentPeer?.uid === peerUid) {{
          this.currentPeer = {{ ...this.currentPeer, ...metaPatch }};
          if (this.messages.length) this.renderMessages();
        }}
      }});
      const u5 = rtdbOnValue(rtdbRef(rtdb, `rtProfiles/${{peerUid}}`), (profSnap) => {{
        const prof = profSnap.val(); if (!prof) return;
        const idx = this.peers.findIndex((p) => p.uid === peerUid);
        if (idx >= 0) {{ this.peers[idx] = {{ ...this.peers[idx], dpUrl: prof.dpUrl || '', dpPrivacy: prof.dpPrivacy || 'all', bio: prof.bio || '' }}; }}
        this.renderSidebarPeers();
        if (this.currentPeer?.uid === peerUid) {{ this.currentPeer = {{ ...this.currentPeer, dpUrl: prof.dpUrl || '', dpPrivacy: prof.dpPrivacy || 'all', bio: prof.bio || '' }}; this.updatePeerHeader(this.currentPeer); }}
      }});
      this.peerUnsubs[peerUid] = () => {{ u1(); u2(); u3(); u4(); u5(); }};
    }};
    const mergeAll = () => {{
      const byUid = new Map();
      [...(this._fsPeers || []), ...(this._rtPeers || [])].forEach((cp) => {{ if (!byUid.has(cp.uid)) byUid.set(cp.uid, cp); }});
      const combined = Array.from(byUid.values());
      combined.forEach((cp) => attachPeerListeners(cp.uid, cp.chatId, cp.username));
      this._peersLoaded = true;
      this.peers = combined.map((cp) => {{
        const prev = this.peers.find((p) => p.uid === cp.uid);
        const rtCached = this._rtMetaByChatId?.[cp.chatId];
        return {{ ...(prev || {{}}), ...cp, ...(rtCached || {{}}) }};
      }});
      this.renderSidebarPeers();
    }};
    const chatsQ = query(collection(db, 'chats'), where('participants', 'array-contains', me.uid));
    const uFs = onSnapshot(chatsQ, (snap) => {{
      const arr = [];
      snap.forEach((d) => {{
        const data = d.data(), peerUid = (data.participants || []).find((u) => u !== me.uid);
        if (peerUid) arr.push({{ uid: peerUid, chatId: d.id, username: stripThPrefix(data.participantNames?.[peerUid] || 'Partner'), lastMessage: data.lastMessage || '', lastMessageSender: data.lastMessageSender || '', lastMessageTime: data.lastMessageTime || null }});
      }});
      this._fsPeers = arr; mergeAll();
    }});
    const uRt = rtdbOnValue(rtdbRef(rtdb, `rtChats/${{me.uid}}`), (snap) => {{
      const val = snap.val() || {{}};
      this._rtPeers = Object.entries(val).map(([peerUid, info]) => ({{ uid: peerUid, chatId: getChatId(me.uid, peerUid), username: stripThPrefix(info.username || 'Partner'), lastMessage: '', lastMessageSender: '', lastMessageReadBy: {{}}, lastMessageDeliveredTo: {{}}, lastMessageTime: info.createdAt || null }}));
      mergeAll();
    }});
    this.unsubUsers = () => {{ uFs(); uRt(); }};
  }},
  listenUserGroups() {{
    if (this.unsubUserGroups) this.unsubUserGroups();
    const me = this.currentUser; if (!me) return;
    this.unsubUserGroups = rtdbOnValue(rtdbRef(rtdb, `rtUserGroups/${{me.uid}}`), (snap) => {{
      const val = snap.val() || {{}};
      const groupIds = Object.keys(val).filter((id) => val[id]);
      Object.keys(this.groupUnsubs).forEach((gid) => {{ if (!groupIds.includes(gid)) {{ this.groupUnsubs[gid](); delete this.groupUnsubs[gid]; }} }});
      this.groups = (this.groups || []).filter((g) => groupIds.includes(g.uid));
      groupIds.forEach((gid) => {{
        if (this.groupUnsubs[gid]) return;
        const uGrp = rtdbOnValue(rtdbRef(rtdb, `rtGroups/${{gid}}`), (gSnap) => {{
          const g = gSnap.val();
          if (!g) {{ this.groups = this.groups.filter((x) => x.uid !== gid); this.renderSidebarPeers(); return; }}
          const idx = this.groups.findIndex((x) => x.uid === gid);
          const entry = {{ ...(idx >= 0 ? this.groups[idx] : {{}}), uid: gid, chatId: gid, isGroup: true, username: g.name || 'Group', displayName: g.name || 'Group', dpUrl: g.iconUrl || '', dpPrivacy: 'all', members: g.members || {{}}, admins: g.admins || {{}} }};
          if (idx >= 0) this.groups[idx] = entry; else this.groups.push(entry);
          if (this.currentPeer?.uid === gid) {{ this.currentPeer = {{ ...this.currentPeer, ...entry }}; this.updatePeerHeader(this.currentPeer); }}
          this.renderSidebarPeers();
        }});
        const uMeta = rtdbOnValue(rtdbRef(rtdb, `rtChatMeta/${{gid}}`), (mSnap) => {{
          const m = mSnap.val(); if (!m) return;
          const idx = this.groups.findIndex((x) => x.uid === gid);
          if (idx >= 0) this.groups[idx] = {{ ...this.groups[idx], lastMessage: m.lastMessage || '', lastMessageSender: m.lastMessageSender || '', lastMessageReadBy: m.lastMessageReadBy || {{}}, lastMessageTime: m.lastMessageTime || this.groups[idx].lastMessageTime || null }};
          this.renderSidebarPeers();
        }});
        this.groupUnsubs[gid] = () => {{ uGrp(); uMeta(); }};
      }});
      this.renderSidebarPeers();
    }});
  }},
  listenChatRequests() {{
    if (this.unsubRequests) this.unsubRequests();
    const me = this.currentUser; if (!me) return;
    let rtInit = false; const known = new Set();
    this._rtReqs = []; this._rtSentReqs = [];
    const sync = () => this.renderChatRequests(this._rtReqs, this._rtSentReqs);
    const uRt = rtdbOnValue(rtdbRef(rtdb, `rtRequests/${{me.uid}}`), (snap) => {{
      const arr = Object.entries(snap.val() || {{}}).filter(([,d]) => d?.status === 'pending').map(([id, d]) => ({{ id, ...d }}));
      if (rtInit) arr.forEach((r) => {{ if (!known.has(r.id)) {{ showToast(`New chat request from ${{stripThPrefix(r.fromUsername || 'someone')}}!`); this.playNotifSound(); }} }});
      arr.forEach((r) => known.add(r.id)); rtInit = true;
      this._rtReqs = arr; sync();
    }});
    const uSent = rtdbOnValue(rtdbRef(rtdb, `rtSentRequests/${{me.uid}}`), (snap) => {{
      this._rtSentReqs = Object.entries(snap.val() || {{}}).filter(([,d]) => d?.status === 'pending').map(([id, d]) => ({{ id, ...d }}));
      sync();
    }});
    this.unsubRequests = () => {{ uRt(); uSent(); }};
  }},
  renderChatRequests(requests, sentRequests = []) {{
    const box = document.getElementById('sidebar-requests'); if (!box) return;
    const peerUids = new Set((this.peers || []).map((p) => p.uid));
    const activeSent = sentRequests.filter((r) => !(r?.toUid && peerUids.has(r.toUid)));
    box.innerHTML = '';
    box.classList.toggle('hidden', requests.length === 0 && activeSent.length === 0);
    requests.forEach((req) => {{
      const card = document.createElement('div'); card.className = 'req-card';
      card.innerHTML = `<div class="req-info"><span class="req-name">${{escapeHtml(stripThPrefix(req.fromUsername || 'User'))}}</span><span class="req-sub">wants to chat</span></div><div class="req-actions"><button type="button" class="btn-accept">Accept</button><button type="button" class="btn-decline">Decline</button></div>`;
      card.querySelector('.btn-accept').onclick = () => this.acceptChatRequest(req);
      card.querySelector('.btn-decline').onclick = () => this.declineChatRequest(req);
      box.appendChild(card);
    }});
    activeSent.forEach((req) => {{
      const card = document.createElement('div'); card.className = 'req-card';
      card.innerHTML = `<div class="req-info"><span class="req-name">${{escapeHtml(stripThPrefix(req.toUsername || 'User'))}}</span><span class="req-sub">Request sent · Waiting</span></div><div class="req-actions"><button type="button" class="btn-decline">Cancel</button></div>`;
      card.querySelector('.btn-decline').onclick = () => this.cancelSentRequest(req);
      box.appendChild(card);
    }});
  }},
  async cancelSentRequest(req) {{
    const me = this.currentUser; if (!me || !req?.toUid) return;
    const cid = getChatId(me.uid, req.toUid);
    await Promise.all([rtdbRemove(rtdbRef(rtdb, `rtRequests/${{req.toUid}}/${{cid}}`)), rtdbRemove(rtdbRef(rtdb, `rtSentRequests/${{me.uid}}/${{cid}}`))]);
    showToast('Request cancelled.');
  }},
  async acceptChatRequest(req) {{
    const me = this.currentUser; if (!me) return;
    const cid = getChatId(req.fromUid, me.uid), now = Date.now();
    await rtdbUpdate(rtdbRef(rtdb), {{
      [`rtChats/${{me.uid}}/${{req.fromUid}}`]: {{ chatId: cid, username: stripThPrefix(req.fromUsername || 'User'), createdAt: now }},
      [`rtChats/${{req.fromUid}}/${{me.uid}}`]: {{ chatId: cid, username: stripThPrefix(me.displayName || 'User'), createdAt: now }},
      [`rtRequests/${{me.uid}}/${{cid}}`]: null,
      [`rtSentRequests/${{req.fromUid}}/${{cid}}`]: null
    }});
    showToast(`Accepted ${{stripThPrefix(req.fromUsername)}}`);
    await this.openChatWith({{ uid: req.fromUid, username: stripThPrefix(req.fromUsername) }});
  }},
  async declineChatRequest(req) {{
    const me = this.currentUser; if (!me) return;
    const cid = getChatId(req.fromUid, me.uid);
    await Promise.all([rtdbRemove(rtdbRef(rtdb, `rtRequests/${{me.uid}}/${{cid}}`)), rtdbRemove(rtdbRef(rtdb, `rtSentRequests/${{req.fromUid}}/${{cid}}`))]);
    showToast('Request declined.');
  }},
  async startChatByUsername(rawUsername) {{
    const me = this.currentUser, errEl = document.getElementById('new-chat-error');
    const btn = document.querySelector('#new-chat-form button[type="submit"]');
    if (errEl) errEl.textContent = '';
    const displayRaw = stripThPrefix(rawUsername);
    const fbHandle = toFbHandle(displayRaw);
    if (!displayRaw) return;
    const myFbHandle = (me?.email || '').split('@')[0].toLowerCase();
    if (fbHandle === myFbHandle) {{ if (errEl) errEl.textContent = 'You cannot chat with yourself.'; return; }}
    if (btn) {{ btn.disabled = true; btn.textContent = 'Sending...'; }}
    try {{
      const snap = await getDoc(doc(db, 'usernames', fbHandle));
      if (!snap.exists()) {{ if (errEl) errEl.textContent = 'Teammate has not opened TH Connect yet.'; return; }}
      const data = snap.data();
      const cid = getChatId(me.uid, data.uid);
      const existing = this.peers.find((p) => p.uid === data.uid);
      if (existing) {{ document.getElementById('new-chat-modal')?.close(); await this.openChatWith(existing); return; }}
      const rtSnap = await rtdbGet(rtdbRef(rtdb, `rtChats/${{me.uid}}/${{data.uid}}`));
      if (rtSnap.exists()) {{ document.getElementById('new-chat-modal')?.close(); await this.openChatWith({{ uid: data.uid, username: stripThPrefix(data.username || displayRaw) }}); return; }}
      const incSnap = await rtdbGet(rtdbRef(rtdb, `rtRequests/${{me.uid}}/${{cid}}`));
      if (incSnap.exists() && incSnap.val()?.status === 'pending') {{
        await this.acceptChatRequest({{ id: cid, ...incSnap.val() }});
        document.getElementById('new-chat-modal')?.close(); return;
      }}
      const reqPayload = {{ fromUid: me.uid, fromUsername: stripThPrefix(me.displayName || myFbHandle), fromLoginName: myFbHandle, toUid: data.uid, toUsername: stripThPrefix(data.username || displayRaw), status: 'pending', createdAt: Date.now() }};
      await Promise.all([rtdbSet(rtdbRef(rtdb, `rtRequests/${{data.uid}}/${{cid}}`), reqPayload), rtdbSet(rtdbRef(rtdb, `rtSentRequests/${{me.uid}}/${{cid}}`), reqPayload)]);
      document.getElementById('new-chat-modal')?.close();
      document.getElementById('partner-username-input').value = '';
      showToast(`Chat request sent to ${{stripThPrefix(data.username || displayRaw)}}!`);
    }} catch (err) {{ if (errEl) errEl.textContent = err.message || 'Could not send request.'; }}
    finally {{ if (btn) {{ btn.disabled = false; btn.textContent = 'Send Chat Request'; }} }}
  }},
  renderSidebarPeers() {{
    const list = document.getElementById('sidebar-chats-list'); if (!list) return;
    const q = (this.sidebarSearch || '').trim().toLowerCase(), tab = this.sidebarTab || 'all';
    const pinnedMap = this.userPrefs?.pinnedChats || {{}}, manualUnreadMap = this.userPrefs?.manualUnread || {{}};
    const combined = [...(this.peers || []), ...(this.groups || [])];
    const sorted = combined.filter((p) => {{
      const dName = this.getPeerName(p).toLowerCase();
      if (q && !dName.includes(q) && !(p.lastMessage || '').toLowerCase().includes(q)) return false;
      if (tab === 'groups') return Boolean(p.isGroup);
      if (tab === 'pinned') return Boolean(pinnedMap[p.uid]);
      if (tab === 'unread') {{
        const cid = p.chatId || getChatId(this.currentUser?.uid, p.uid), myUid = this.currentUser?.uid;
        const isSent = p.lastMessageSender === myUid;
        return Boolean(manualUnreadMap[cid]) || (this.chatUnreadMap[cid] > 0) || (!isSent && p.lastMessage && !hasUid(p.lastMessageReadBy, myUid));
      }}
      return true;
    }}).sort((a, b) => {{
      const pinDiff = (pinnedMap[b.uid] ? 1 : 0) - (pinnedMap[a.uid] ? 1 : 0);
      if (pinDiff !== 0) return pinDiff;
      return (b.lastMessage ? toMillis(b.lastMessageTime) : 0) - (a.lastMessage ? toMillis(a.lastMessageTime) : 0);
    }});

    list.innerHTML = '';
    if (sorted.length === 0) {{
      list.innerHTML = this._peersLoaded ? '<p class="empty-state" style="padding:10px 8px;margin:0;font-size:0.82rem;color:var(--text-muted);">No active chats yet</p>' : '<p class="empty-state" style="padding:10px 8px;margin:0;font-size:0.82rem;color:var(--text-muted);">Loading chats...</p>';
    }} else {{
      const myUid = this.currentUser?.uid;
      sorted.forEach((p) => {{
        const cid = p.chatId || getChatId(myUid, p.uid);
        const clearedAt = Number(this.userPrefs?.clearedChats?.[cid] || 0);
        const effLastMsg = (clearedAt > 0 && toMillis(p.lastMessageTime) <= clearedAt) ? '' : (p.lastMessage || '');
        const isSent = p.lastMessageSender === myUid;
        const isRead = isSent && !p.isGroup && hasUid(p.lastMessageReadBy, p.uid);
        const isDelivered = isRead || (isSent && !p.isGroup && (isPeerCurrentlyOnline(p) || hasUid(p.lastMessageDeliveredTo, p.uid)));
        const unread = Boolean(manualUnreadMap[cid]) || (this.chatUnreadMap[cid] > 0) || (!isSent && Boolean(effLastMsg) && !hasUid(p.lastMessageReadBy, myUid));
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `sidebar-chat-item ${{this.currentChatId === cid ? 'active' : ''}}`;
        const av = document.createElement('div'); av.className = 'avatar-sm';
        this.setAvatarContent(av, this.getPeerName(p), p.dpUrl, p.dpPrivacy);
        const meta = document.createElement('div'); meta.className = 'sidebar-chat-meta';
        const pinBadge = pinnedMap[p.uid] ? '<span class="sidebar-pin-badge">📌</span>' : '';
        const previewTxt = p.isTyping ? '<span style="color:var(--accent);font-weight:600;">typing...</span>' : escapeHtml(effLastMsg || (p.isGroup ? 'Group chat' : 'Say hello'));
        const tickHtml = isSent && effLastMsg ? `<span class="msg-tick ${{isRead ? 'read' : ''}}">${{tickSvg(isDelivered, false)}}</span> ` : '';
        meta.innerHTML = `<div class="sidebar-chat-row"><span class="sidebar-chat-name">${{pinBadge}}${{escapeHtml(this.getPeerName(p))}}</span><span class="sidebar-chat-time">${{this.formatSidebarTime(p.lastMessageTime)}}</span></div><div class="sidebar-chat-row"><span class="sidebar-chat-preview">${{tickHtml}}${{previewTxt}}</span>${{unread ? `<span class="unread-badge">${{Math.max(1, Number(this.chatUnreadMap[cid] || 0))}}</span>` : ''}}</div>`;
        const avWrap = document.createElement('div');
        avWrap.className = 'avatar-wrap';
        avWrap.appendChild(av);
        if (!p.isGroup && !p.isSelf && !isPresenceHiddenForPeer(p) && isPeerCurrentlyOnline(p)) {{
          const dot = document.createElement('span');
          dot.className = 'peer-online-dot';
          avWrap.appendChild(dot);
        }}
        btn.appendChild(avWrap); btn.appendChild(meta);
        btn.onclick = () => this.openChatWith(p);
        list.appendChild(btn);
      }});
    }}

    // Always list remaining Telecom Hub team members directly in sidebar under "Team"
    if (tab === 'all') {{
      const existingHandles = new Set((this.peers || []).map((p) => toFbHandle(p.username || p.usernameLower || '')));
      const remainingTeam = (TEAM_ROSTER || []).filter((tm) => {{
        const th = toFbHandle(tm.username);
        if (th && existingHandles.has(th)) return false;
        if (q && !tm.name.toLowerCase().includes(q) && !tm.username.toLowerCase().includes(q)) return false;
        return true;
      }});
      if (remainingTeam.length > 0) {{
        const secLbl = document.createElement('div');
        secLbl.className = 'sidebar-section-lbl';
        secLbl.textContent = 'Team';
        list.appendChild(secLbl);
        remainingTeam.forEach((tm) => {{
          const isPendingSent = (this._rtSentReqs || []).some((sr) => toFbHandle(sr.toUsername) === toFbHandle(tm.username));
          const btn = document.createElement('button');
          btn.type = 'button';
          btn.className = 'sidebar-chat-item';
          const av = document.createElement('div'); av.className = 'avatar-sm';
          this.setAvatarContent(av, tm.name, '', 'all');
          const meta = document.createElement('div'); meta.className = 'sidebar-chat-meta';
          meta.innerHTML = `<div class="sidebar-chat-row"><span class="sidebar-chat-name">${{escapeHtml(tm.name)}}</span><span class="team-member-chip-tag">${{isPendingSent ? 'Pending' : 'Message'}}</span></div><div class="sidebar-chat-row"><span class="sidebar-chat-preview">@${{escapeHtml(tm.username)}}</span></div>`;
          btn.appendChild(av); btn.appendChild(meta);
          btn.onclick = () => this.startChatByUsername(tm.username);
          list.appendChild(btn);
        }});
      }}
    }}

    // Auto-open ONLY previously open chat on desktop if it has zero unread messages (prevents accidental reads)
    if (!this._autoOpenedOnce && !this.currentChatId && this._peersLoaded && window.innerWidth > 768 && (this.peers || []).length > 0) {{
      this._autoOpenedOnce = true;
      let targetPeer = null;
      try {{
        const lastCid = localStorage.getItem(`th_connect_last_chat_${{this.currentUser?.uid}}`);
        if (lastCid && !(Number(this.chatUnreadMap?.[lastCid] || 0) > 0)) {{
          targetPeer = (this.peers || []).find((p) => (p.chatId || getChatId(this.currentUser?.uid, p.uid)) === lastCid) || null;
        }}
      }} catch {{}}
      if (targetPeer) setTimeout(() => {{ if (!this.currentChatId) this.openChatWith(targetPeer); }}, 0);
    }}
    this.renderWelcomeDashboard();
    this.updateUnreadBadges();
  }},
  renderWelcomeDashboard() {{
    const box = document.getElementById('welcome-online-chips');
    const onlinePeers = (this.peers || []).filter((p) => !isPresenceHiddenForPeer(p) && isPeerCurrentlyOnline(p));
    if (box) {{
      box.innerHTML = '';
      box.classList.toggle('hidden', onlinePeers.length === 0);
      onlinePeers.forEach((p) => {{
        const c = document.createElement('button'); c.type = 'button'; c.className = 'online-chip';
        c.textContent = this.getPeerName(p); c.onclick = () => this.openChatWith(p); box.appendChild(c);
      }});
    }}
    const myUid = this.currentUser?.uid, allPeers = [...(this.peers || []), ...(this.groups || [])];
    const unreadPeers = allPeers.filter((p) => {{
      const cid = p.chatId || getChatId(myUid, p.uid), isSent = p.lastMessageSender === myUid;
      const clearedAt = Number(this.userPrefs?.clearedChats?.[cid] || 0);
      const effLastMsg = (clearedAt > 0 && toMillis(p.lastMessageTime) <= clearedAt) ? '' : (p.lastMessage || '');
      return Boolean(this.userPrefs?.manualUnread?.[cid]) || (Number(this.chatUnreadMap[cid] || 0) > 0) || (!isSent && Boolean(effLastMsg) && !hasUid(p.lastMessageReadBy, myUid));
    }});
    const unreadBox = document.getElementById('welcome-unread-list');
    if (unreadBox) {{
      unreadBox.innerHTML = '';
      unreadBox.classList.toggle('hidden', unreadPeers.length === 0);
      unreadPeers.slice(0, 3).forEach((p) => {{
        const cid = p.chatId || getChatId(myUid, p.uid);
        const cnt = Math.max(1, Number(this.chatUnreadMap[cid] || 0));
        const r = document.createElement('button'); r.type = 'button'; r.className = 'welcome-unread-chip';
        r.innerHTML = `<span><strong>${{escapeHtml(this.getPeerName(p))}}</strong> · ${{escapeHtml((p.lastMessage || 'New message').slice(0, 32))}}</span><span class="unread-badge">${{cnt}}</span>`;
        r.onclick = () => this.openChatWith(p); unreadBox.appendChild(r);
      }});
    }}
  }},
  updatePeerHeader(peer) {{
    const nameEl = document.getElementById('peer-name'), avatarEl = document.getElementById('peer-avatar'), statusEl = document.getElementById('peer-status');
    const dName = this.getPeerName(peer);
    if (nameEl) nameEl.textContent = dName;
    if (avatarEl) {{ if (peer.isSelf) avatarEl.textContent = '★'; else this.setAvatarContent(avatarEl, dName, peer.dpUrl, peer.dpPrivacy); }}
    if (statusEl) {{
      if (peer.isSelf) {{ statusEl.textContent = 'Personal Saved Notes'; statusEl.classList.remove('online'); return; }}
      if (peer.isGroup) {{
        const activeUids = Object.keys(peer.members || {{}}).filter((k) => peer.members[k]);
        const sampleNames = activeUids.slice(0, 3).map((uid) => {{
          if (uid === this.currentUser?.uid) return 'You';
          const f = (this.peers || []).find((x) => x.uid === uid);
          return f ? this.getPeerName(f) : '';
        }}).filter(Boolean);
        const tail = sampleNames.length ? ` · ${{sampleNames.join(', ')}}${{activeUids.length > 3 ? ` +${{activeUids.length - 3}}` : ''}}` : '';
        statusEl.textContent = `${{activeUids.length}} members${{tail}}`;
        statusEl.classList.remove('online');
        return;
      }}
      if (isPresenceHiddenForPeer(peer)) {{
        statusEl.textContent = 'Team Member';
        statusEl.classList.remove('online');
        return;
      }}
      const lastMs = toMillis(peer.lastSeen), isOnline = isPeerCurrentlyOnline(peer);
      if (isOnline) statusEl.textContent = peer.isInThisChat ? 'Online • In this chat' : 'Online';
      else if (lastMs > 0) statusEl.textContent = `Last seen ${{this.formatDateLabel(peer.lastSeen)}}, ${{this.formatTime(peer.lastSeen)}}`;
      else statusEl.textContent = 'Offline';
      statusEl.classList.toggle('online', isOnline);
    }}
  }},
  closeChat() {{
    const _mi = document.getElementById('message-input');
    if (this.currentChatId && _mi) this.saveDraft(this.currentChatId, _mi.value);
    this.sendPresence(false);
    clearInterval(this.presenceTimer); this.presenceTimer = null;
    if (this.unsubChat) {{ this.unsubChat(); this.unsubChat = null; }}
    if (this.unsubMessages) {{ this.unsubMessages(); this.unsubMessages = null; }}
    this.clearReplyOrEdit();
    this._autoOpenedOnce = true;
    try {{ if (this.currentUser?.uid) localStorage.removeItem(`th_connect_last_chat_${{this.currentUser.uid}}`); }} catch {{}}
    this.currentPeer = null; this.currentChatId = null; this.messages = []; this._firstUnreadMsgId = null;
    if (_mi) {{ _mi.value = ''; _mi.style.height = 'auto'; }}
    document.getElementById('send-btn') && (document.getElementById('send-btn').disabled = true);
    this.renderSidebarPeers();
    document.querySelector('.chat-shell')?.classList.add('no-chat-open');
    document.getElementById('chat-welcome')?.classList.remove('hidden');
    document.getElementById('chat-active-view')?.classList.add('hidden');
  }},
  async openChatWith(peer) {{
    const me = this.currentUser; if (!me || !peer) return;
    const _miPrev = document.getElementById('message-input');
    if (this.currentChatId && _miPrev) this.saveDraft(this.currentChatId, _miPrev.value);
    document.querySelector('.chat-shell')?.classList.remove('no-chat-open');
    document.getElementById('chat-welcome')?.classList.add('hidden');
    document.getElementById('chat-active-view')?.classList.remove('hidden');
    this.currentPeer = peer; this.updatePeerHeader(peer);
    const chatId = peer.chatId || getChatId(me.uid, peer.uid);
    this.currentChatId = chatId;
    this._firstUnreadMsgId = null;
    this._autoOpenedOnce = true;
    try {{ if (!peer.isSelf) localStorage.setItem(`th_connect_last_chat_${{me.uid}}`, chatId); }} catch {{}}
    const _draftTxt = this.loadDraft(chatId);
    if (_miPrev) {{
      _miPrev.value = _draftTxt;
      _miPrev.style.height = 'auto';
      if (_draftTxt) _miPrev.style.height = `${{Math.min(_miPrev.scrollHeight, 110)}}px`;
      const _sBtn = document.getElementById('send-btn');
      if (_sBtn) _sBtn.disabled = !_draftTxt.trim();
    }}
    delete this.chatUnreadMap[chatId];
    if (this.userPrefs?.manualUnread?.[chatId]) rtdbRemove(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/manualUnread/${{chatId}}`)).catch(() => {{}});
    this.updatePinChatButton();
    if (this.unsubChatTheme) {{ this.unsubChatTheme(); this.unsubChatTheme = null; }}
    this._sharedChatTheme = {{}};
    this.applyChatTheme(chatId);
    if (!peer.isSelf) {{
      this.unsubChatTheme = rtdbOnValue(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/thChatThemes/${{chatId}}`), (snap) => {{
        if (this.currentChatId !== chatId) return;
        this._sharedChatTheme = snap.val() || {{}};
        this.applyChatTheme(chatId);
        if (!document.getElementById('chat-info-panel')?.classList.contains('hidden')) this.renderChatInfoPanel();
      }});
    }}
    this.messages = []; this.renderedMsgIds = new Set(); this.firstRenderForChat = true; this._autoScrollUntil = Date.now() + 2500;
    this.clearReplyOrEdit();
    document.getElementById('messages-list').innerHTML = '<div class="empty-chat"><p>Loading messages...</p></div>';
    if (this.unsubChat) this.unsubChat();
    this.sendPresence(true);
    clearInterval(this.presenceTimer);
    this.presenceTimer = setInterval(() => {{ if (this.currentChatId && !document.hidden) this.sendPresence(true); }}, 45000);
    this.unsubChat = rtdbOnValue(rtdbRef(rtdb, `chatSignals/${{chatId}}/${{peer.uid}}`), (snap) => {{
      if (this.currentChatId !== chatId) return;
      const d = snap.val() || {{}};
      const isTyping = Number(d.typing || 0) > 0 && (Date.now() - Number(d.typing || 0) < 4500);
      if (this.currentPeer) {{
        this.currentPeer.isInThisChat = !isPresenceHiddenForPeer(this.currentPeer) && Boolean(d.inChat) && (Number(d.presence || 0) === 0 || serverNowMs() - Number(d.presence || 0) < PRESENCE_TIMEOUT_MS);
        this.updatePeerHeader(this.currentPeer);
      }}
      const pb = document.getElementById('presence-bar'), pl = document.getElementById('presence-label');
      if (pb && pl) {{ pb.classList.toggle('hidden', !isTyping); if (isTyping) pl.textContent = `${{this.getPeerName(peer)}} is typing...`; }}
    }});
    if (this.unsubMessages) this.unsubMessages();
    this._rtLoaded = false; this._rtMessages = [];
    const uRt = rtdbOnValue(rtdbRef(rtdb, `rtMessages/${{chatId}}`), (snap) => {{
      if (this.currentChatId !== chatId) return;
      this._rtMessages = Object.entries(snap.val() || {{}}).map(([id, m]) => ({{ id, _isRtdb: true, ...m }})).sort((a, b) => toMillis(a.timestamp || a.clientTime) - toMillis(b.timestamp || b.clientTime));
      this._rtLoaded = true;
      const _clAt = Number(this.userPrefs?.clearedChats?.[chatId] || 0);
      this.messages = _clAt > 0 ? this._rtMessages.filter((m) => toMillis(m.timestamp || m.clientTime) > _clAt) : this._rtMessages;
      if (this.firstRenderForChat && this._firstUnreadMsgId == null) {{
        const firstUn = this.messages.find((m) => !m.deleted && m.senderId !== me.uid && !hasUid(m.readBy, me.uid));
        this._firstUnreadMsgId = firstUn ? firstUn.id : '';
      }}
      if (this.messages.length > 0 && this.currentPeer && !this.currentPeer.isSelf && !this.currentPeer.isGroup) {{
        const last = this.messages[this.messages.length - 1];
        const metaObj = this._rtMetaByChatId?.[chatId] || {{}};
        const mergedRead = {{ ...(last.readBy || {{}}), ...(metaObj.lastMessageReadBy || {{}}) }};
        const mergedDeliv = {{ ...(last.deliveredTo || {{}}), ...(metaObj.lastMessageDeliveredTo || {{}}) }};
        this._rtMetaByChatId[chatId] = {{ ...metaObj, lastMessageReadBy: mergedRead, lastMessageDeliveredTo: mergedDeliv }};
        this.currentPeer.lastMessageReadBy = mergedRead;
        this.currentPeer.lastMessageDeliveredTo = mergedDeliv;
        const pIdx = this.peers.findIndex((p) => p.uid === this.currentPeer.uid);
        if (pIdx >= 0) {{
          this.peers[pIdx].lastMessageReadBy = mergedRead;
          this.peers[pIdx].lastMessageDeliveredTo = mergedDeliv;
        }}
      }}
      this.renderMessages();
      this.renderSidebarPeers();
      this.firstRenderForChat = false;
      this.updatePinnedBanner();
      this.markMessagesAsRead();
    }});
    this.unsubMessages = uRt;
  }},
  renderMessages() {{
    const listEl = document.getElementById('messages-list'), container = document.getElementById('messages-container');
    if (!listEl || !container) return;
    const _clAt = Number(this.userPrefs?.clearedChats?.[this.currentChatId] || 0);
    if (_clAt > 0 && Array.isArray(this._rtMessages)) {{
      this.messages = this._rtMessages.filter((m) => toMillis(m.timestamp || m.clientTime) > _clAt);
    }}
    if (this.messages.length === 0) {{ listEl.innerHTML = this._rtLoaded ? '<div class="empty-chat"><p>No messages yet. Say hello!</p></div>' : '<div class="empty-chat"><p>Loading messages...</p></div>'; return; }}
    const wasNearBottom = this.firstRenderForChat || Date.now() < (this._autoScrollUntil || 0) || (container.scrollHeight - container.scrollTop - container.clientHeight < 160);
    const myUid = this.currentUser?.uid, peerUid = this.currentPeer?.uid;
    listEl.innerHTML = '';
    let lastDate = '', prevSender = '';
    this.messages.forEach((msg) => {{
      if (this._firstUnreadMsgId && msg.id === this._firstUnreadMsgId) {{
        const uDiv = document.createElement('div');
        uDiv.className = 'unread-divider';
        uDiv.textContent = 'Unread Messages';
        listEl.appendChild(uDiv);
      }}
      const dLbl = this.formatDateLabel(msg.timestamp || msg.clientTime);
      if (dLbl && dLbl !== lastDate) {{
        lastDate = dLbl; prevSender = '';
        const div = document.createElement('div'); div.className = 'date-divider'; div.textContent = dLbl; listEl.appendChild(div);
      }}
      const isSent = msg.senderId === myUid, isNewGroup = msg.senderId !== prevSender; prevSender = msg.senderId;
      const row = document.createElement('div');
      row.className = `msg-row ${{isSent ? 'sent' : 'received'}} ${{isNewGroup ? 'new-group' : ''}} ${{!this.renderedMsgIds.has(msg.id) && !this.firstRenderForChat ? 'msg-animate' : ''}}`;
      this.renderedMsgIds.add(msg.id);
      row.dataset.id = msg.id;
      const bubble = document.createElement('div');
      bubble.className = `msg-bubble ${{msg.deleted ? 'deleted' : ''}}`;
      if (!isSent && this.currentPeer?.isGroup && !msg.deleted) {{
        const stg = document.createElement('div'); stg.style.cssText = 'font-size:0.72rem;font-weight:700;color:var(--accent);margin-bottom:2px;';
        stg.textContent = stripThPrefix(msg.senderName || 'Member'); bubble.appendChild(stg);
      }}
      if (!msg.deleted && msg.replyTo) {{
        const q = document.createElement('div'); q.className = 'msg-reply-quote';
        q.innerHTML = `<span class="msg-reply-sender">${{escapeHtml(stripThPrefix(msg.replyTo.senderName))}}</span><span>${{escapeHtml(msg.replyTo.text)}}</span>`;
        q.onclick = () => this.scrollToMessage(msg.replyTo.id); bubble.appendChild(q);
      }}
      if (!msg.deleted && msg.mediaUrl && isAllowedMediaUrl(msg.mediaUrl)) {{
        const isVisual = !msg.viewOnce && (msg.mediaType === 'video' || msg.mediaType === 'image');
        const mw = document.createElement('div'); mw.className = `msg-media ${{isVisual ? 'is-visual' : ''}}`;
        const isViewed = Boolean(msg.viewOnce && hasUid(msg.viewedBy, myUid));
        if (msg.viewOnce && msg.mediaType !== 'video') {{
          const vb = document.createElement('button'); vb.type = 'button'; vb.className = `view-once-btn ${{isViewed ? 'opened' : ''}}`;
          vb.textContent = isSent ? '1️⃣ View-once photo' : (isViewed ? '✓ Opened' : '1️⃣ Tap to view photo once');
          if (!isViewed || isSent) vb.onclick = () => this.openMediaPreview(msg.mediaUrl, 'image', {{ viewOnce: true, msgId: msg.id, isSent }});
          mw.appendChild(vb);
        }} else if (msg.mediaType === 'video') {{
          const v = document.createElement('video'); v.src = msg.mediaUrl; v.controls = true; v.preload = 'metadata'; mw.appendChild(v);
        }} else if (msg.mediaType === 'file') {{
          const extLbl = getFileExtLabel(msg.fileName, msg.mediaUrl);
          const szLbl = formatFileSize(msg.fileSize);
          const a = document.createElement('a'); a.className = 'msg-doc-card'; a.href = msg.mediaUrl; a.target = '_blank'; a.rel = 'noopener noreferrer';
          if (msg.fileName) a.setAttribute('download', msg.fileName);
          a.innerHTML = `<span class="msg-doc-icon"><span class="msg-doc-badge">${{escapeHtml(extLbl)}}</span></span><span class="msg-doc-name">${{escapeHtml(msg.fileName || 'Document')}}${{szLbl ? `<span class="msg-doc-meta">${{escapeHtml(szLbl)}}</span>` : ''}}</span><span class="msg-doc-dl" title="Download"><svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg></span>`;
          mw.appendChild(a);
        }} else {{
          const im = document.createElement('img'); im.src = msg.mediaUrl; im.alt = 'Shared photo'; im.loading = 'lazy';
          im.onclick = () => this.openMediaPreview(msg.mediaUrl, 'image'); mw.appendChild(im);
        }}
        bubble.appendChild(mw);
      }}
      const ir = document.createElement('div'); ir.className = 'msg-inline-row';
      if (msg.deleted) {{
        const td = document.createElement('div'); td.className = 'msg-text'; td.textContent = 'This message was deleted'; ir.appendChild(td);
      }} else if (msg.type === 'sticker' && msg.stickerId) {{
        const stk = STICKER_PACK.find((s) => s.id === msg.stickerId) || {{ art: '✨', label: 'Sticker' }};
        const sb = document.createElement('div'); sb.className = 'msg-sticker';
        sb.innerHTML = `<span class="msg-sticker-art">${{stk.art}}</span><span class="msg-sticker-label">${{escapeHtml(stk.label)}}</span>`; ir.appendChild(sb);
      }} else if (msg.text) {{
        const td = document.createElement('div'); td.className = 'msg-text'; this.renderMessageTextWithLinks(td, msg.text); ir.appendChild(td);
      }}
      const meta = document.createElement('div'); meta.className = 'msg-meta';
      const isStar = Boolean(this.userPrefs?.starredMessages?.[`${{this.currentChatId}}_${{msg.id}}`]);
      const span = document.createElement('span');
      span.textContent = [isStar && !msg.deleted ? '★' : '', msg.pinned && !msg.deleted ? '📌' : '', msg.edited && !msg.deleted ? 'edited' : '', this.formatTime(msg.timestamp || msg.clientTime)].filter(Boolean).join(' · ');
      meta.appendChild(span);
      if (isSent && !msg.deleted) {{
        const isPending = !msg.timestamp;
        const isLastMsg = this.messages.length > 0 && msg.id === this.messages[this.messages.length - 1].id;
        let isRead = false, isDeliv = false;
        if (this.currentPeer?.isGroup) {{
          const grpOthers = Object.keys(this.currentPeer.members || {{}}).filter((u) => u && u !== myUid && this.currentPeer.members[u]);
          isRead = !isPending && grpOthers.length > 0 && grpOthers.every((u) => hasUid(msg.readBy, u));
          isDeliv = isRead || (!isPending && grpOthers.some((u) => hasUid(msg.deliveredTo, u) || hasUid(msg.readBy, u)));
        }} else {{
          const isPeerOnline = isPeerCurrentlyOnline(this.currentPeer);
          const metaRead = isLastMsg && hasUid(this.currentPeer?.lastMessageReadBy, peerUid);
          const metaDeliv = isLastMsg && hasUid(this.currentPeer?.lastMessageDeliveredTo, peerUid);
          isRead = !isPending && Boolean(peerUid && (hasUid(msg.readBy, peerUid) || metaRead));
          isDeliv = isRead || (!isPending && (isPeerOnline || Boolean(peerUid && (hasUid(msg.deliveredTo, peerUid) || metaDeliv))));
        }}
        const tick = document.createElement('span'); tick.className = `msg-tick ${{isRead ? 'read' : ''}}`;
        tick.title = 'Message Info'; tick.style.cursor = 'pointer';
        tick.onclick = (e) => {{ e.stopPropagation(); this.openMessageInfoModal(msg.id); }};
        tick.innerHTML = tickSvg(isDeliv, isPending); meta.appendChild(tick);
      }}
      if (!msg.deleted) {{
        const trig = document.createElement('button'); trig.type = 'button'; trig.className = 'msg-actions-trigger'; trig.textContent = '⋯';
        trig.onclick = (e) => {{ e.stopPropagation(); this.openContextMenu(msg.id, e.clientX, e.clientY); }};
        meta.appendChild(trig);
        bubble.addEventListener('contextmenu', (e) => {{ e.preventDefault(); this.openContextMenu(msg.id, e.clientX, e.clientY); }});
        let lpTimer = null;
        bubble.addEventListener('touchstart', (e) => {{
          if (e.touches.length !== 1) return;
          const t = e.touches[0];
          lpTimer = setTimeout(() => {{ this.openContextMenu(msg.id, t.clientX, t.clientY); }}, 420);
        }}, {{ passive: true }});
        ['touchmove', 'touchend', 'touchcancel'].forEach((ev) => bubble.addEventListener(ev, () => {{ if (lpTimer) {{ clearTimeout(lpTimer); lpTimer = null; }} }}, {{ passive: true }}));
      }}
      ir.appendChild(meta); bubble.appendChild(ir); row.appendChild(bubble);
      if (!msg.deleted && msg.reactions) {{
        const ents = Object.entries(msg.reactions).filter(([, uids]) => Array.isArray(uids) && uids.length > 0);
        if (ents.length) {{
          const rb = document.createElement('div'); rb.className = 'msg-reactions';
          ents.forEach(([em, uids]) => {{
            const pill = document.createElement('button'); pill.type = 'button'; pill.className = `reaction-pill ${{uids.includes(myUid) ? 'mine' : ''}}`;
            pill.textContent = `${{em}} ${{uids.length}}`; pill.onclick = () => this.toggleReaction(msg.id, em); rb.appendChild(pill);
          }});
          row.appendChild(rb);
        }}
      }}
      listEl.appendChild(row);
    }});
    if (wasNearBottom) {{ container.scrollTop = container.scrollHeight; }}
  }},
  appendFormattedSegment(parent, segment) {{
    const myHandle = toFbHandle(this.currentUser?.displayName || PORTAL_USER || '');
    const tokenRe = /(\\|\\|[^|]+\\|\\||`[^`\\n]+`|(?<![\\w])@[a-zA-Z0-9_.-]{{2,24}}(?![\\w])|(?<![\\w*])\\*[^*\\n]+\\*(?![\\w*])|(?<![\\w])_[^_\\n]+_(?![\\w])|(?<![\\w~])~[^~\\n]+~(?![\\w~]))/g;
    let last = 0, m;
    while ((m = tokenRe.exec(segment)) !== null) {{
      if (m.index > last) parent.appendChild(document.createTextNode(segment.slice(last, m.index)));
      const tok = m[0]; let el;
      if (tok.startsWith('||') && tok.endsWith('||')) {{ el = document.createElement('span'); el.className = 'msg-spoiler'; el.textContent = tok.slice(2, -2); el.onclick = (e) => {{ e.stopPropagation(); el.classList.toggle('revealed'); }}; }}
      else if (tok.startsWith('@')) {{
        el = document.createElement('span');
        const tagU = tok.slice(1).toLowerCase();
        const isMe = Boolean(myHandle && (tagU === myHandle || tagU === String(PORTAL_USER || '').toLowerCase()));
        el.className = `msg-mention ${{isMe ? 'mine' : ''}}`;
        el.textContent = tok;
      }}
      else if (tok.startsWith('*')) {{ el = document.createElement('strong'); el.textContent = tok.slice(1, -1); }}
      else if (tok.startsWith('_')) {{ el = document.createElement('em'); el.textContent = tok.slice(1, -1); }}
      else if (tok.startsWith('~')) {{ el = document.createElement('del'); el.textContent = tok.slice(1, -1); }}
      else if (tok.startsWith('`')) {{ el = document.createElement('code'); el.className = 'msg-code'; el.textContent = tok.slice(1, -1); }}
      if (el) parent.appendChild(el);
      last = m.index + tok.length;
    }}
    if (last < segment.length) parent.appendChild(document.createTextNode(segment.slice(last)));
  }},
  renderMessageTextWithLinks(containerEl, rawText) {{
    if (looksLikeRateTable(rawText)) {{
      const wrap = document.createElement('div'); wrap.className = 'msg-rate-wrap';
      const pre = document.createElement('pre'); pre.className = 'msg-rate-block';
      pre.textContent = rawText;
      const cpBtn = document.createElement('button'); cpBtn.type = 'button'; cpBtn.className = 'msg-rate-copy-btn';
      cpBtn.textContent = 'Copy';
      cpBtn.onclick = (e) => {{ e.stopPropagation(); navigator.clipboard?.writeText(rawText).then(() => showToast('Rate table copied!')); }};
      wrap.appendChild(cpBtn); wrap.appendChild(pre);
      containerEl.appendChild(wrap);
      return;
    }}
    const urlRe = /(https?:\\/\\/[^\\s<>"']+)/gi;
    let last = 0, m; const urls = [];
    while ((m = urlRe.exec(rawText)) !== null) {{
      if (m.index > last) this.appendFormattedSegment(containerEl, rawText.slice(last, m.index));
      const a = document.createElement('a'); a.className = 'msg-link'; a.href = m[0]; a.target = '_blank'; a.rel = 'noopener noreferrer'; a.textContent = m[0];
      containerEl.appendChild(a); urls.push(m[0]); last = m.index + m[0].length;
    }}
    if (last < rawText.length) this.appendFormattedSegment(containerEl, rawText.slice(last));
    if (urls.length > 0) {{
      try {{
        const u = new URL(urls[0]), card = document.createElement('a');
        card.className = 'link-preview-card'; card.href = urls[0]; card.target = '_blank'; card.rel = 'noopener noreferrer';
        card.innerHTML = `<span class="link-preview-host">🔗 ${{escapeHtml(u.hostname)}}</span><span class="link-preview-url">${{escapeHtml(urls[0])}}</span>`;
        containerEl.appendChild(card);
      }} catch {{}}
    }}
  }},
  playNotifSound(overrideTone = '') {{
    try {{
      if (!overrideTone && localStorage.getItem('th-chat-dnd') === '1') return;
      const tone = overrideTone || localStorage.getItem('th-chat-notif-sound') || 'chime';
      if (tone === 'mute') return;
      const Ctx = window.AudioContext || window.webkitAudioContext; if (!Ctx) return;
      const ctx = new Ctx();
      const note = (f, s, d, t = 'sine') => {{ const o = ctx.createOscillator(), g = ctx.createGain(); o.type = t; o.frequency.setValueAtTime(f, ctx.currentTime + s); g.gain.setValueAtTime(0.08, ctx.currentTime + s); g.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + s + d); o.connect(g); g.connect(ctx.destination); o.start(ctx.currentTime + s); o.stop(ctx.currentTime + s + d + 0.01); }};
      if (tone === 'bell') {{ note(1318, 0, 0.25, 'triangle'); note(1760, 0.07, 0.28); }}
      else if (tone === 'pop') {{ note(520, 0, 0.08); note(780, 0.05, 0.1); }}
      else if (tone === 'pulse') {{ note(660, 0, 0.1); note(880, 0.14, 0.12); }}
      else {{ note(880, 0, 0.12); note(1175, 0.09, 0.16); }}
    }} catch {{}}
  }},
  async notifyIncoming(msg) {{
    if (this.userPrefs?.mutedChats?.[msg.chatId]) return;
    this.playNotifSound();
    if ('Notification' in window && Notification.permission === 'granted') {{
      try {{ new Notification(msg.senderName || 'TH Connect', {{ body: msg.text || 'New message', icon: LOGO_URI }}); }} catch {{}}
    }}
  }},
  markMessagesAsRead() {{
    if (!this.currentChatId || !this.currentUser) return;
    const myUid = this.currentUser.uid;
    const nowTs = Date.now();
    let markedDeliv = false;
    this.messages.forEach((m) => {{
      if (m.senderId !== myUid && !hasUid(m.deliveredTo, myUid)) {{
        markedDeliv = true;
        m.deliveredTo = {{ ...(m.deliveredTo || {{}}), [myUid]: nowTs }};
        rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{this.currentChatId}}/${{m.id}}/deliveredTo`), {{ [myUid]: nowTs }}).catch(() => {{}});
      }}
    }});
    if (markedDeliv) {{
      rtdbUpdate(rtdbRef(rtdb, `rtChatMeta/${{this.currentChatId}}/lastMessageDeliveredTo`), {{ [myUid]: nowTs }}).catch(() => {{}});
    }}
    if (document.hidden) return;
    let marked = false;
    this.messages.forEach((m) => {{
      if (m.senderId !== myUid && !hasUid(m.readBy, myUid)) {{
        marked = true;
        m.readBy = {{ ...(m.readBy || {{}}), [myUid]: nowTs }};
        rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{this.currentChatId}}/${{m.id}}/readBy`), {{ [myUid]: nowTs }}).catch(() => {{}});
      }}
    }});
    const lastMeta = this._rtMetaByChatId?.[this.currentChatId];
    const needMetaSync = Boolean(lastMeta && lastMeta.lastMessageSender !== myUid && !hasUid(lastMeta.lastMessageReadBy, myUid));
    if (marked || needMetaSync) {{
      if (lastMeta) lastMeta.lastMessageReadBy = {{ ...(lastMeta.lastMessageReadBy || {{}}), [myUid]: nowTs }};
      if (this.currentPeer) this.currentPeer.lastMessageReadBy = {{ ...(this.currentPeer.lastMessageReadBy || {{}}), [myUid]: nowTs }};
      rtdbUpdate(rtdbRef(rtdb, `rtChatMeta/${{this.currentChatId}}/lastMessageReadBy`), {{ [myUid]: nowTs }}).catch(() => {{}});
      this.renderSidebarPeers();
    }}
  }},
  scrollToMessage(id) {{ document.querySelector(`.msg-row[data-id="${{CSS.escape(id)}}"]`)?.scrollIntoView({{ behavior: 'smooth', block: 'center' }}); }},
  updatePinnedBanner() {{
    const banner = document.getElementById('pinned-banner'), txt = document.getElementById('pinned-banner-text');
    if (!banner || !txt) return;
    const pinned = this.messages.filter((m) => m.pinned && !m.deleted);
    banner.classList.toggle('hidden', pinned.length === 0);
    if (pinned.length) txt.textContent = pinned[pinned.length - 1].text || 'Pinned Media';
  }},
  async sendMessage() {{
    const input = document.getElementById('message-input'), text = (input?.value || '').trim();
    if (!text || !this.currentChatId || !this.currentUser) return;
    const myUid = this.currentUser.uid, cid = this.currentChatId;
    input.value = ''; input.style.height = 'auto'; document.getElementById('send-btn').disabled = true;
    this.saveDraft(cid, '');
    if (this.editingMsgId) {{
      const mid = this.editingMsgId; this.clearReplyOrEdit();
      await rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{cid}}/${{mid}}`), {{ text, edited: true }}).catch((e) => showToast(e.message));
      return;
    }}
    const payload = {{ senderId: myUid, senderName: stripThPrefix(this.currentUser.displayName || 'User'), text, type: 'text', timestamp: rtdbServerTimestamp(), clientTime: Date.now(), readBy: {{ [myUid]: true }}, reactions: {{}}, pinned: false, deleted: false, edited: false }};
    if (this.replyTo) {{ payload.replyTo = this.replyTo; this.clearReplyOrEdit(); }}
    try {{
      await Promise.all([
        rtdbPush(rtdbRef(rtdb, `rtMessages/${{cid}}`), payload),
        rtdbSet(rtdbRef(rtdb, `rtChatMeta/${{cid}}`), {{ lastMessage: text, lastMessageSender: myUid, lastMessageReadBy: {{ [myUid]: true }}, lastMessageDeliveredTo: isPeerCurrentlyOnline(this.currentPeer) && this.currentPeer?.uid ? {{ [this.currentPeer.uid]: true }} : {{}}, lastMessageTime: rtdbServerTimestamp() }})
      ]);
      this.sendTyping(false);
    }} catch (e) {{ showToast(`Send failed: ${{e.message}}`); }}
  }},
  async handleMediaSelect(fileOrList) {{
    const files = (fileOrList && typeof fileOrList.length === 'number' && !(fileOrList instanceof File)) ? Array.from(fileOrList) : (fileOrList ? [fileOrList] : []);
    if (!files.length || !this.currentChatId || !this.currentUser) return;
    if (files.length > 1) {{ await this.uploadMultipleFiles(files); return; }}
    const file = files[0];
    if (file.size > MAX_MEDIA_BYTES) {{ showToast('File too large! Max 50 MB.'); return; }}
    this.pendingMediaFile = file; this._mediaEdited = false; this._mediaEditorState = null;
    if (this._pendingObjUrl) URL.revokeObjectURL(this._pendingObjUrl);
    this._pendingObjUrl = URL.createObjectURL(file);
    const isImg = file.type.startsWith('image/'), isVid = file.type.startsWith('video/');
    const pBox = document.getElementById('media-send-preview'), tb = document.getElementById('media-edit-toolbar');
    document.getElementById('media-caption-input').value = '';
    document.getElementById('media-view-once-chk').checked = false;
    const sizeMb = (file.size / (1024 * 1024)).toFixed(2);
    if (!isImg) {{
      tb.classList.add('hidden');
      pBox.innerHTML = isVid ? `<video src="${{this._pendingObjUrl}}" controls></video><span class="media-send-meta">${{escapeHtml(file.name)}} · ${{sizeMb}} MB</span>` : `<div class="msg-doc-card">📄 ${{escapeHtml(file.name)}} · ${{sizeMb}} MB</div>`;
      document.getElementById('media-send-modal')?.showModal(); return;
    }}
    tb.classList.remove('hidden');
    pBox.innerHTML = '<canvas id="media-crop-canvas"></canvas><span class="media-send-meta">Drag to crop · or use Blur Pen</span>';
    const canvas = document.getElementById('media-crop-canvas'), img = new Image();
    img.onload = () => {{
      const scale = Math.min(1, 1400 / Math.max(img.width, img.height)), base = document.createElement('canvas');
      base.width = Math.max(1, Math.round(img.width * scale)); base.height = Math.max(1, Math.round(img.height * scale));
      base.getContext('2d').drawImage(img, 0, 0, base.width, base.height);
      const st = {{ origCanvas: base, workCanvas: document.createElement('canvas'), blurMode: false, sel: null, dragging: false, sx: 0, sy: 0 }};
      st.workCanvas.width = base.width; st.workCanvas.height = base.height; st.workCanvas.getContext('2d').drawImage(base, 0, 0);
      this._mediaEditorState = st;
      const redraw = () => {{
        canvas.width = st.workCanvas.width; canvas.height = st.workCanvas.height;
        const c = canvas.getContext('2d'); c.drawImage(st.workCanvas, 0, 0);
        if (st.sel && st.sel.w > 4 && st.sel.h > 4) {{
          c.fillStyle = 'rgba(0,0,0,0.45)'; c.fillRect(0, 0, canvas.width, canvas.height);
          c.drawImage(st.workCanvas, st.sel.x, st.sel.y, st.sel.w, st.sel.h, st.sel.x, st.sel.y, st.sel.w, st.sel.h);
          c.strokeStyle = '#0891B2'; c.lineWidth = Math.max(2, canvas.width / 250); c.strokeRect(st.sel.x, st.sel.y, st.sel.w, st.sel.h);
        }}
      }};
      st.redraw = redraw; redraw();
      const getPt = (e) => {{ const r = canvas.getBoundingClientRect(); const cx = e.touches ? e.touches[0].clientX : e.clientX, cy = e.touches ? e.touches[0].clientY : e.clientY; return {{ x: Math.max(0, Math.min(canvas.width, ((cx - r.left) / r.width) * canvas.width)), y: Math.max(0, Math.min(canvas.height, ((cy - r.top) / r.height) * canvas.height)) }}; }};
      const paintBlur = (pt) => {{ const wc = st.workCanvas.getContext('2d'), rad = Math.max(14, Math.round(st.workCanvas.width / 28)); wc.save(); wc.beginPath(); wc.arc(pt.x, pt.y, rad, 0, Math.PI * 2); wc.clip(); wc.fillStyle = '#0f172a'; wc.fillRect(pt.x - rad, pt.y - rad, rad * 2, rad * 2); wc.restore(); this._mediaEdited = true; redraw(); }};
      canvas.onmousedown = (e) => {{ const pt = getPt(e); st.dragging = true; st.sx = pt.x; st.sy = pt.y; if (st.blurMode) paintBlur(pt); else {{ st.sel = {{ x: pt.x, y: pt.y, w: 0, h: 0 }}; redraw(); }} }};
      canvas.onmousemove = (e) => {{ if (!st.dragging) return; const pt = getPt(e); if (st.blurMode) paintBlur(pt); else {{ st.sel = {{ x: Math.min(st.sx, pt.x), y: Math.min(st.sy, pt.y), w: Math.abs(pt.x - st.sx), h: Math.abs(pt.y - st.sy) }}; redraw(); }} }};
      window.addEventListener('mouseup', () => {{ st.dragging = false; }});
    }};
    img.src = this._pendingObjUrl;
    document.getElementById('media-send-modal')?.showModal();
  }},
  async uploadPendingMedia(captionText = '') {{
    let file = this.pendingMediaFile; this.pendingMediaFile = null;
    const viewOnce = Boolean(document.getElementById('media-view-once-chk')?.checked), editor = this._mediaEditorState, wasEdited = this._mediaEdited;
    this._mediaEditorState = null; this._mediaEdited = false;
    if (!file || !this.currentChatId || !this.currentUser) return;
    if (wasEdited && editor?.workCanvas && file.type.startsWith('image/')) {{
      const blob = await new Promise((res) => editor.workCanvas.toBlob(res, 'image/jpeg', 0.92));
      if (blob) file = new File([blob], file.name.replace(/\\.\\w+$/, '') + '.jpg', {{ type: 'image/jpeg' }});
    }}
    const cid = this.currentChatId, myUid = this.currentUser.uid, myName = stripThPrefix(this.currentUser.displayName || 'User');
    const pw = document.getElementById('upload-progress'), pl = document.getElementById('upload-label'), pf = document.getElementById('upload-fill');
    pw.classList.remove('hidden');
    const fd = new FormData(); fd.append('file', file); fd.append('upload_preset', cloudinaryConfig.uploadPreset); fd.append('folder', `telecomhub/${{cid}}`);
    const xhr = new XMLHttpRequest();
    xhr.open('POST', `https://api.cloudinary.com/v1_1/${{cloudinaryConfig.cloudName}}/auto/upload`);
    xhr.upload.onprogress = (e) => {{ if (e.lengthComputable) {{ const pct = Math.round((e.loaded / e.total) * 100); pl.textContent = `Uploading... ${{pct}}%`; pf.style.width = `${{pct}}%`; }} }};
    xhr.onload = async () => {{
      pw.classList.add('hidden'); pf.style.width = '0%';
      if (xhr.status < 200 || xhr.status >= 300) {{ showToast(`Upload failed (${{xhr.status}}). Please try again.`); return; }}
      try {{
        const d = JSON.parse(xhr.responseText);
        if (!d.secure_url) {{ showToast('Upload failed: missing file URL.'); return; }}
        const mt = file.type.startsWith('video/') ? 'video' : (file.type.startsWith('image/') ? 'image' : 'file');
        const cap = String(captionText || '').trim();
        await Promise.all([
          rtdbPush(rtdbRef(rtdb, `rtMessages/${{cid}}`), {{ senderId: myUid, senderName: myName, text: cap, mediaUrl: d.secure_url, mediaType: mt, fileName: mt === 'file' ? file.name : '', fileSize: file.size || 0, type: mt, viewOnce: mt === 'image' && viewOnce, timestamp: rtdbServerTimestamp(), clientTime: Date.now(), readBy: {{ [myUid]: true }}, reactions: {{}}, pinned: false, deleted: false, edited: false }}),
          rtdbSet(rtdbRef(rtdb, `rtChatMeta/${{cid}}`), {{ lastMessage: viewOnce ? '1️⃣ View-once photo' : (cap || (mt === 'file' ? `📄 ${{file.name}}` : 'Sent media')), lastMessageSender: myUid, lastMessageReadBy: {{ [myUid]: true }}, lastMessageDeliveredTo: {{}}, lastMessageTime: rtdbServerTimestamp() }})
        ]);
      }} catch (uErr) {{ showToast(`Upload error: ${{uErr?.message || 'failed'}}`); }}
    }};
    xhr.onerror = () => {{ pw.classList.add('hidden'); showToast('Upload error — check connection.'); }};
    xhr.send(fd);
  }},
  async uploadMultipleFiles(files) {{
    const cid = this.currentChatId, me = this.currentUser; if (!cid || !me) return;
    let sentCnt = 0, failCnt = 0;
    for (const file of files) {{
      if (file.size > MAX_MEDIA_BYTES) {{ failCnt++; continue; }}
      try {{
        const fd = new FormData(); fd.append('file', file); fd.append('upload_preset', cloudinaryConfig.uploadPreset); fd.append('folder', `telecomhub/${{cid}}`);
        const res = await fetch(`https://api.cloudinary.com/v1_1/${{cloudinaryConfig.cloudName}}/auto/upload`, {{ method: 'POST', body: fd }});
        const d = await res.json();
        if (!res.ok || !d.secure_url) {{ failCnt++; continue; }}
        const mt = file.type.startsWith('video/') ? 'video' : (file.type.startsWith('image/') ? 'image' : 'file');
        await Promise.all([
          rtdbPush(rtdbRef(rtdb, `rtMessages/${{cid}}`), {{ senderId: me.uid, senderName: stripThPrefix(me.displayName || 'User'), text: '', mediaUrl: d.secure_url, mediaType: mt, fileName: mt === 'file' ? file.name : '', fileSize: file.size || 0, type: mt, timestamp: rtdbServerTimestamp(), clientTime: Date.now(), readBy: {{ [me.uid]: true }}, reactions: {{}}, pinned: false, deleted: false, edited: false }}),
          rtdbSet(rtdbRef(rtdb, `rtChatMeta/${{cid}}`), {{ lastMessage: mt === 'file' ? `📄 ${{file.name}}` : 'Sent media', lastMessageSender: me.uid, lastMessageReadBy: {{ [me.uid]: true }}, lastMessageDeliveredTo: {{}}, lastMessageTime: rtdbServerTimestamp() }})
        ]);
        sentCnt++;
      }} catch {{ failCnt++; }}
    }}
    if (failCnt > 0 && sentCnt === 0) showToast('File upload failed. Check size (<50MB) & connection.');
    else if (failCnt > 0) showToast(`${{sentCnt}} sent, ${{failCnt}} failed.`);
    else showToast('Files sent!');
  }},
  async toggleReaction(msgId, emoji) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg || !this.currentUser || !this.currentChatId) return;
    const myUid = this.currentUser.uid, reactions = {{ ...(msg.reactions || {{}}) }};
    const list = Array.isArray(reactions[emoji]) ? [...reactions[emoji]] : [];
    const idx = list.indexOf(myUid); if (idx >= 0) list.splice(idx, 1); else list.push(myUid);
    if (!list.length) delete reactions[emoji]; else reactions[emoji] = list;
    await rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{this.currentChatId}}/${{msgId}}`), {{ reactions }});
  }},
  async togglePin(msgId) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg || !this.currentChatId) return;
    await rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{this.currentChatId}}/${{msgId}}`), {{ pinned: !msg.pinned }});
    showToast(msg.pinned ? 'Unpinned' : 'Pinned');
  }},
  async deleteMessage(msgId) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg || msg.senderId !== this.currentUser?.uid) return;
    await rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{this.currentChatId}}/${{msgId}}`), {{ deleted: true, text: '', mediaUrl: '', pinned: false }});
  }},
  startReply(msgId) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg) return;
    this.editingMsgId = null; this.replyTo = {{ id: msg.id, senderName: stripThPrefix(msg.senderName || 'User'), text: msg.text || 'Media' }};
    document.getElementById('reply-preview-title').textContent = `Replying to ${{this.replyTo.senderName}}`;
    document.getElementById('reply-preview-text').textContent = this.replyTo.text;
    document.getElementById('reply-preview').classList.remove('hidden'); document.getElementById('message-input').focus();
  }},
  startEdit(msgId) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg || msg.senderId !== this.currentUser?.uid || !msg.text) return;
    this.replyTo = null; this.editingMsgId = msg.id;
    document.getElementById('reply-preview-title').textContent = 'Editing message';
    document.getElementById('reply-preview-text').textContent = msg.text;
    document.getElementById('reply-preview').classList.remove('hidden');
    const inp = document.getElementById('message-input'); inp.value = msg.text; inp.focus(); document.getElementById('send-btn').disabled = false;
  }},
  clearReplyOrEdit() {{ this.replyTo = null; this.editingMsgId = null; document.getElementById('reply-preview').classList.add('hidden'); }},
  openContextMenu(msgId, x, y) {{
    this.activeContextMsgId = msgId;
    const msg = this.messages.find((m) => m.id === msgId), isMine = msg?.senderId === this.currentUser?.uid;
    const menu = document.getElementById('context-menu');
    menu.querySelector('[data-action="copy"]')?.classList.toggle('hidden', !msg?.text);
    menu.querySelector('[data-action="edit"]')?.classList.toggle('hidden', !isMine || !msg?.text);
    menu.querySelector('[data-action="delete"]')?.classList.toggle('hidden', !isMine);
    menu.classList.remove('hidden');
    menu.style.left = `${{Math.max(8, Math.min(x, window.innerWidth - 190))}}px`;
    menu.style.top = `${{Math.max(8, Math.min(y, window.innerHeight - 260))}}px`;
  }},
  openReactionPicker(msgId) {{
    this.activeContextMsgId = msgId;
    const p = document.getElementById('reaction-picker'), m = document.getElementById('context-menu');
    p.classList.remove('hidden');
    p.style.left = `${{Math.max(8, Math.min(parseFloat(m.style.left || 20), window.innerWidth - 250))}}px`;
    p.style.top = `${{Math.max(8, Math.min(parseFloat(m.style.top || 120), window.innerHeight - 56))}}px`;
  }},
  openMediaPreview(url, type, meta = null) {{
    if (!isAllowedMediaUrl(url)) return;
    const modal = document.getElementById('media-modal'), box = document.getElementById('media-container');
    const isVO = Boolean(meta?.viewOnce); this.activeMediaPreview = {{ url, type }};
    document.getElementById('media-copy-btn')?.classList.toggle('hidden', type === 'video' || isVO);
    document.getElementById('media-download-btn')?.classList.toggle('hidden', isVO);
    box.innerHTML = '';
    const el = document.createElement(type === 'video' ? 'video' : 'img'); el.src = url;
    if (type === 'video') {{ el.controls = true; el.autoplay = true; }}
    else {{
      el.crossOrigin = 'anonymous';
      el.onclick = (e) => {{ e.stopPropagation(); el.classList.toggle('zoomed'); }};
    }}
    box.appendChild(el);
    modal.onclick = (e) => {{ if (e.target === modal || e.target === box) modal.close(); }};
    modal.showModal();
    if (isVO && !meta?.isSent && meta?.msgId && this.currentChatId && this.currentUser) {{
      rtdbUpdate(rtdbRef(rtdb, `rtMessages/${{this.currentChatId}}/${{meta.msgId}}/viewedBy`), {{ [this.currentUser.uid]: true }}).catch(() => {{}});
    }}
  }},
  updatePinChatButton() {{
    const btn = document.getElementById('pin-chat-btn');
    if (btn) btn.classList.toggle('active', Boolean(this.currentPeer && this.userPrefs?.pinnedChats?.[this.currentPeer.uid]));
  }},
  async togglePinChat() {{
    const me = this.currentUser, peer = this.currentPeer; if (!me || !peer || peer.isSelf) return;
    const isPin = Boolean(this.userPrefs?.pinnedChats?.[peer.uid]);
    if (isPin) {{ await rtdbRemove(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/pinnedChats/${{peer.uid}}`)); showToast('Unpinned'); }}
    else {{ await rtdbSet(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/pinnedChats/${{peer.uid}}`), true); showToast('Chat pinned!'); }}
  }},
  async markCurrentChatUnread() {{
    const me = this.currentUser, cid = this.currentChatId; if (!me || !cid) return;
    await rtdbSet(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/manualUnread/${{cid}}`), true);
    this.closeChat(); showToast('Marked unread');
  }},
  openSavedMessages() {{
    const me = this.currentUser; if (!me) return;
    this.openChatWith({{ uid: me.uid, username: 'Saved Messages', displayName: 'Saved Messages', chatId: `th_self_${{me.uid}}`, isSelf: true }});
  }},
  async toggleStarMessage(msgId) {{
    const me = this.currentUser, cid = this.currentChatId, msg = this.messages.find((m) => m.id === msgId);
    if (!me || !cid || !msg || msg.deleted) return;
    const key = `${{cid}}_${{msgId}}`, isS = Boolean(this.userPrefs?.starredMessages?.[key]);
    if (isS) {{ await rtdbRemove(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/starredMessages/${{key}}`)); showToast('Unstarred'); }}
    else {{ await rtdbSet(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/starredMessages/${{key}}`), {{ chatId: cid, msgId, senderName: stripThPrefix(msg.senderName || 'User'), text: msg.text || '[Media]', timestamp: Date.now() }}); showToast('Starred!'); }}
  }},
  openStarredModal() {{
    const list = document.getElementById('starred-list'), empty = document.getElementById('starred-empty');
    const items = Object.values(this.userPrefs?.starredMessages || {{}}).sort((a, b) => (b.timestamp || 0) - (a.timestamp || 0));
    list.innerHTML = ''; empty.classList.toggle('hidden', items.length > 0);
    items.forEach((it) => {{
      const li = document.createElement('li'); li.className = 'list-item-card';
      li.innerHTML = `<strong>${{escapeHtml(stripThPrefix(it.senderName || 'User'))}}:</strong> ${{escapeHtml(it.text || '')}}`;
      li.onclick = () => {{
        document.getElementById('starred-modal')?.close();
        const peer = this.peers.find((p) => (p.chatId || getChatId(this.currentUser?.uid, p.uid)) === it.chatId);
        if (peer) this.openChatWith(peer).then(() => setTimeout(() => this.scrollToMessage(it.msgId), 250));
      }};
      list.appendChild(li);
    }});
    document.getElementById('starred-modal')?.showModal();
  }},
  applyChatTheme(chatId) {{
    const view = document.getElementById('chat-active-view'); if (!view) return;
    const shared = (chatId && this.currentChatId === chatId && this._sharedChatTheme) || {{}};
    const color = shared.color || this.userPrefs?.chatThemes?.[chatId]?.color || 'default';
    view.setAttribute('data-chat-color', color);
  }},
  toggleChatInfoPanel(force) {{
    const p = document.getElementById('chat-info-panel'); if (!p) return;
    const open = typeof force === 'boolean' ? force : p.classList.contains('hidden');
    p.classList.toggle('hidden', !open); if (open) this.renderChatInfoPanel();
  }},
  renderChatInfoPanel() {{
    const peer = this.currentPeer, cid = this.currentChatId; if (!peer || !cid) return;
    document.getElementById('info-peer-name').textContent = this.getPeerName(peer);
    const infoStatus = peer.isSelf ? 'Personal Saved Notes' : (peer.isGroup ? 'Private Group' : (isPresenceHiddenForPeer(peer) ? 'Team Member' : (isPeerCurrentlyOnline(peer) ? 'Online' : (peer.lastSeen ? `Last seen ${{this.formatDateLabel(peer.lastSeen)}}, ${{this.formatTime(peer.lastSeen)}}` : 'Offline'))));
    document.getElementById('info-peer-status').textContent = infoStatus;
    const bioEl = document.getElementById('info-peer-bio'), bio = (!peer.isSelf && !peer.isGroup && peer.bio) ? String(peer.bio).trim() : '';
    bioEl.textContent = bio; bioEl.classList.toggle('hidden', !bio);
    const av = document.getElementById('info-peer-avatar'); if (peer.isSelf) av.textContent = '★'; else this.setAvatarContent(av, this.getPeerName(peer), peer.dpUrl, peer.dpPrivacy);
    document.getElementById('chat-mute-chk').checked = Boolean(this.userPrefs?.mutedChats?.[cid]);
    const color = this._sharedChatTheme?.color || this.userPrefs?.chatThemes?.[cid]?.color || 'default';
    document.querySelectorAll('#chat-color-swatches .color-swatch').forEach((b) => b.classList.toggle('active', b.dataset.color === color));
    const grpSec = document.getElementById('group-admin-section'), grpMgr = document.getElementById('group-members-manage');
    grpSec.classList.toggle('hidden', !peer.isGroup);
    if (peer.isGroup && grpMgr) {{
      const meUid = this.currentUser?.uid, isAdm = Boolean(peer.admins?.[meUid]);
      document.getElementById('group-icon-edit-btn')?.classList.toggle('hidden', !isAdm);
      document.getElementById('group-delete-btn')?.classList.toggle('hidden', !isAdm);
      const addWrap = document.getElementById('group-add-member-wrap');
      const addSel = document.getElementById('group-add-member-sel');
      const nonMembers = (this.peers || []).filter((x) => !x.isGroup && !peer.members?.[x.uid]);
      if (addWrap && addSel) {{
        addSel.innerHTML = '';
        nonMembers.forEach((p) => {{
          const opt = document.createElement('option');
          opt.value = p.uid;
          opt.textContent = this.getPeerName(p);
          addSel.appendChild(opt);
        }});
        addWrap.classList.toggle('hidden', !(isAdm && nonMembers.length > 0));
      }}
      grpMgr.innerHTML = '';
      Object.keys(peer.members || {{}}).filter((k) => peer.members[k]).forEach((uid) => {{
        const row = document.createElement('div'); row.style.cssText = 'display:flex;justify-content:space-between;align-items:center;';
        const pObj = uid === meUid ? {{ username: 'You' }} : (this.peers.find((x) => x.uid === uid) || {{ uid, username: uid.slice(0, 8) }});
        row.innerHTML = `<span>${{escapeHtml(this.getPeerName(pObj))}}${{peer.admins?.[uid] ? ' · Admin' : ''}}</span>`;
        if (isAdm && uid !== meUid) {{
          const rb = document.createElement('button'); rb.type = 'button'; rb.className = 'btn btn-secondary btn-sm'; rb.textContent = 'Remove';
          rb.onclick = () => {{ rtdbRemove(rtdbRef(rtdb, `rtGroups/${{peer.uid}}/members/${{uid}}`)); rtdbRemove(rtdbRef(rtdb, `rtUserGroups/${{uid}}/${{peer.uid}}`)); }};
          row.appendChild(rb);
        }}
        grpMgr.appendChild(row);
      }});
    }}
    const grid = document.getElementById('chat-info-media-grid'); grid.innerHTML = '';
    const mm = this.messages.filter((m) => !m.deleted && !m.viewOnce && m.mediaUrl && isAllowedMediaUrl(m.mediaUrl));
    if (!mm.length) grid.innerHTML = '<span class="hint" style="grid-column:1/-1;">No shared media yet</span>';
    else mm.slice(-18).reverse().forEach((m) => {{
      if (m.mediaType === 'image') {{ const i = document.createElement('img'); i.className = 'chat-info-media-thumb'; i.src = m.mediaUrl; i.onclick = () => this.openMediaPreview(m.mediaUrl, 'image'); grid.appendChild(i); }}
      else {{ const a = document.createElement('a'); a.className = 'chat-info-media-thumb'; a.style.cssText = 'display:flex;align-items:center;justify-content:center;font-size:1.2rem;text-decoration:none;'; a.href = m.mediaUrl; a.target = '_blank'; a.textContent = m.mediaType === 'video' ? '🎬' : '📄'; grid.appendChild(a); }}
    }});
  }},
  openMessageInfoModal(msgId) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg) return;
    const myUid = this.currentUser?.uid, peer = this.currentPeer;
    const isLastMsg = this.messages.length > 0 && msg.id === this.messages[this.messages.length - 1].id;
    const fmtTs = (val, fallbackLabel) => {{
      const n = toMillis(val);
      return n > 1000000000 ? `${{this.formatDateLabel(n)}}, ${{this.formatTime(n)}}` : fallbackLabel;
    }};
    const previewTxt = msg.deleted ? 'Message deleted' : (msg.text || (msg.fileName ? `📄 ${{msg.fileName}}` : (msg.mediaUrl ? 'Shared media' : 'Message')));
    const sentLabel = fmtTs(msg.timestamp || msg.clientTime, this.formatTime(msg.timestamp || msg.clientTime));
    const recipients = peer?.isGroup
      ? Object.keys(peer.members || {{}}).filter((u) => u && u !== (msg.senderId || myUid) && peer.members[u]).map((uid) => {{
          const p = this.peers.find((x) => x.uid === uid);
          return {{ uid, name: p ? this.getPeerName(p) : uid.slice(0, 8), online: p ? isPeerCurrentlyOnline(p) : false }};
        }})
      : (peer && !peer.isSelf ? [{{ uid: peer.uid, name: this.getPeerName(peer), online: isPeerCurrentlyOnline(peer) }}] : []);

    const readRows = [], delivRows = [], pendingRows = [];
    recipients.forEach((rc) => {{
      const rVal = msg.readBy?.[rc.uid] || (!peer?.isGroup && isLastMsg ? peer?.lastMessageReadBy?.[rc.uid] : null);
      const dVal = msg.deliveredTo?.[rc.uid] || (!peer?.isGroup && isLastMsg ? peer?.lastMessageDeliveredTo?.[rc.uid] : null);
      if (rVal) readRows.push({{ ...rc, timeLabel: fmtTs(rVal, 'Seen') }});
      else if (dVal || rc.online) delivRows.push({{ ...rc, timeLabel: fmtTs(dVal, 'Delivered') }});
      else pendingRows.push({{ ...rc, timeLabel: 'Pending' }});
    }});
    const renderRow = (r, badgeColor) => `<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding:7px 0;border-bottom:1px solid var(--border-color);"><div style="display:flex;align-items:center;gap:9px;min-width:0;"><div style="width:28px;height:28px;border-radius:50%;background:linear-gradient(135deg,#0E7490,#0891B2);color:#fff;font-weight:700;font-size:0.78rem;display:flex;align-items:center;justify-content:center;flex-shrink:0;">${{escapeHtml((r.name || 'U').charAt(0).toUpperCase())}}</div><span style="font-weight:600;font-size:0.86rem;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${{escapeHtml(r.name)}}</span></div><span style="font-size:0.75rem;color:${{badgeColor}};white-space:nowrap;">${{escapeHtml(r.timeLabel)}}</span></div>`;
    const bodyHtml = `
      <div style="display:flex;flex-direction:column;gap:12px;">
        <div style="background:var(--bg-elevated);border:1px solid var(--border-color);border-radius:12px;padding:10px 12px;">
          <div style="font-size:0.88rem;font-weight:500;word-break:break-word;">${{escapeHtml(previewTxt)}}</div>
          <div style="font-size:0.72rem;color:var(--text-muted);margin-top:4px;">From ${{escapeHtml(stripThPrefix(msg.senderName || 'User'))}} · Sent ${{escapeHtml(sentLabel)}}${{msg.edited ? ' · Edited' : ''}}</div>
        </div>
        <div>
          <div style="display:flex;align-items:center;gap:6px;font-size:0.78rem;font-weight:700;color:#0284C7;text-transform:uppercase;letter-spacing:0.04em;margin-bottom:4px;">${{tickSvg(true, false)}} <span>Read by (${{readRows.length}})</span></div>
          ${{readRows.length ? readRows.map((r) => renderRow(r, '#0284C7')).join('') : '<div class="hint" style="padding:4px 0;">Not seen yet</div>'}}
        </div>
        <div>
          <div style="display:flex;align-items:center;gap:6px;font-size:0.78rem;font-weight:700;color:var(--text-muted);text-transform:uppercase;letter-spacing:0.04em;margin-bottom:4px;">${{tickSvg(true, false)}} <span>Delivered to (${{delivRows.length}})</span></div>
          ${{delivRows.length ? delivRows.map((r) => renderRow(r, 'var(--text-muted)')).join('') : '<div class="hint" style="padding:4px 0;">—</div>'}}
        </div>
        ${{pendingRows.length ? `<div><div style="font-size:0.75rem;font-weight:700;color:var(--text-muted);text-transform:uppercase;letter-spacing:0.04em;margin-bottom:4px;">Pending (${{pendingRows.length}})</div>${{pendingRows.map((r) => renderRow(r, 'var(--text-muted)')).join('')}}</div>` : ''}}
      </div>`;
    document.getElementById('msg-info-body').innerHTML = bodyHtml;
    document.getElementById('msg-info-modal').showModal();
  }},
  openScheduleModal() {{
    document.getElementById('schedule-text-input').value = document.getElementById('message-input')?.value?.trim() || '';
    const d = new Date(Date.now() + 5 * 60000); d.setMinutes(d.getMinutes() - d.getTimezoneOffset());
    document.getElementById('schedule-time-input').value = d.toISOString().slice(0, 16);
    document.getElementById('schedule-modal').showModal();
  }},
  async scheduleCurrentMessage() {{
    const me = this.currentUser, cid = this.currentChatId, text = document.getElementById('schedule-text-input')?.value?.trim(), dt = document.getElementById('schedule-time-input')?.value;
    if (!me || !cid || !text || !dt) return;
    const sendAt = new Date(dt).getTime(); if (Number.isNaN(sendAt)) return;
    await rtdbPush(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/scheduledMessages`), {{ chatId: cid, text, sendAt }});
    document.getElementById('schedule-modal')?.close(); document.getElementById('message-input').value = '';
    showToast(`Scheduled for ${{new Date(sendAt).toLocaleTimeString([], {{ hour: '2-digit', minute: '2-digit' }})}}`);
  }},
  async clearCurrentChat(closeAfter = false) {{
    const me = this.currentUser, cid = this.currentChatId;
    if (!me || !cid) return;
    if (!window.confirm('Clear all messages in this chat for you?')) return;
    const now = Date.now();
    this.userPrefs.clearedChats = {{ ...(this.userPrefs.clearedChats || {{}}), [cid]: now }};
    await rtdbSet(rtdbRef(rtdb, `rtUserPrefs/${{me.uid}}/clearedChats/${{cid}}`), now).catch(() => {{}});
    this.messages = [];
    this.renderMessages();
    this.renderSidebarPeers();
    showToast('Chat cleared!');
    if (closeAfter) {{ this.toggleChatInfoPanel(false); this.closeChat(); }}
  }},
  async addSelectedMemberToGroup() {{
    const peer = this.currentPeer, sel = document.getElementById('group-add-member-sel');
    const uid = sel?.value;
    if (!peer?.isGroup || !uid) return;
    await Promise.all([
      rtdbSet(rtdbRef(rtdb, `rtGroups/${{peer.uid}}/members/${{uid}}`), true),
      rtdbSet(rtdbRef(rtdb, `rtUserGroups/${{uid}}/${{peer.uid}}`), true)
    ]);
    peer.members = {{ ...(peer.members || {{}}), [uid]: true }};
    this.renderChatInfoPanel();
    showToast('Member added!');
  }},
  async deleteCurrentGroup() {{
    const peer = this.currentPeer, me = this.currentUser;
    if (!peer?.isGroup || !me || !peer.admins?.[me.uid]) return;
    if (!window.confirm(`Delete group "${{this.getPeerName(peer)}}" permanently?`)) return;
    const gid = peer.uid;
    const memberUids = Array.from(new Set([me.uid, ...Object.keys(peer.members || {{}}).filter((k) => peer.members[k])]));
    await Promise.all(memberUids.map((u) => rtdbRemove(rtdbRef(rtdb, `rtUserGroups/${{u}}/${{gid}}`)).catch(() => {{}})));
    await rtdbRemove(rtdbRef(rtdb, `rtGroups/${{gid}}`));
    this.groups = (this.groups || []).filter((g) => g.uid !== gid);
    this.toggleChatInfoPanel(false);
    this.closeChat();
    this.renderSidebarPeers();
    showToast('Group deleted!');
  }},
  openNewGroupModal() {{
    const list = document.getElementById('group-members-checklist'); list.innerHTML = '';
    document.getElementById('group-name-input').value = ''; document.getElementById('group-icon-file').value = '';
    (this.peers || []).forEach((p) => {{
      const l = document.createElement('label'); l.style.cssText = 'display:flex;align-items:center;gap:8px;cursor:pointer;font-size:0.88rem;';
      l.innerHTML = `<input type="checkbox" value="${{escapeHtml(p.uid)}}"><span>${{escapeHtml(this.getPeerName(p))}}</span>`;
      list.appendChild(l);
    }});
    document.getElementById('new-group-modal').showModal();
  }},
  async createGroup(name, memberUids, iconFile) {{
    const me = this.currentUser, cleanName = String(name || '').trim(); if (!me || !cleanName) return;
    let iconUrl = '';
    if (iconFile && iconFile.type?.startsWith('image/')) {{
      try {{ const fd = new FormData(); fd.append('file', iconFile); fd.append('upload_preset', cloudinaryConfig.uploadPreset); const r = await fetch(`https://api.cloudinary.com/v1_1/${{cloudinaryConfig.cloudName}}/image/upload`, {{ method: 'POST', body: fd }}); iconUrl = (await r.json()).secure_url || ''; }} catch {{}}
    }}
    const gid = `grp_th_${{Date.now()}}_${{Math.random().toString(36).slice(2, 7)}}`, members = {{ [me.uid]: true }};
    memberUids.forEach((u) => {{ if (u) members[u] = true; }});
    await rtdbSet(rtdbRef(rtdb, `rtGroups/${{gid}}`), {{ name: cleanName, iconUrl, createdBy: me.uid, createdAt: rtdbServerTimestamp(), admins: {{ [me.uid]: true }}, members }});
    await Promise.all(Object.keys(members).map((u) => rtdbSet(rtdbRef(rtdb, `rtUserGroups/${{u}}/${{gid}}`), true)));
    document.getElementById('new-group-modal')?.close(); showToast(`Group "${{cleanName}}" created!`);
  }},
  openForwardModal(msgId) {{
    const msg = this.messages.find((m) => m.id === msgId); if (!msg || msg.deleted || msg.viewOnce) return;
    const list = document.getElementById('forward-peer-list'); list.innerHTML = '';
    (this.peers || []).forEach((p) => {{
      const li = document.createElement('li'); li.textContent = this.getPeerName(p);
      li.onclick = async () => {{
        document.getElementById('forward-modal').close();
        const cid = p.chatId || getChatId(this.currentUser.uid, p.uid), me = this.currentUser;
        const pay = {{ senderId: me.uid, senderName: stripThPrefix(me.displayName || 'User'), text: msg.text || '', type: msg.type || 'text', timestamp: rtdbServerTimestamp(), clientTime: Date.now(), readBy: {{ [me.uid]: true }}, reactions: {{}}, pinned: false, deleted: false, edited: false }};
        if (msg.mediaUrl) {{ pay.mediaUrl = msg.mediaUrl; pay.mediaType = msg.mediaType || 'image'; }}
        await Promise.all([rtdbPush(rtdbRef(rtdb, `rtMessages/${{cid}}`), pay), rtdbSet(rtdbRef(rtdb, `rtChatMeta/${{cid}}`), {{ lastMessage: pay.text || 'Forwarded media', lastMessageSender: me.uid, lastMessageReadBy: {{ [me.uid]: true }}, lastMessageDeliveredTo: {{}}, lastMessageTime: rtdbServerTimestamp() }})]);
        showToast(`Forwarded to ${{this.getPeerName(p)}}`);
      }};
      list.appendChild(li);
    }});
    document.getElementById('forward-modal').showModal();
  }},
  renderEmojiGrid(category) {{
    const grid = document.getElementById('emoji-grid'); if (!grid) return; grid.innerHTML = '';
    if (category === 'stickers') {{
      grid.style.gridTemplateColumns = 'repeat(3, 1fr)';
      STICKER_PACK.forEach((stk) => {{
        const b = document.createElement('button'); b.type = 'button'; b.className = 'sticker-cell';
        b.innerHTML = `${{stk.art}}<span>${{escapeHtml(stk.label)}}</span>`;
        b.onclick = async () => {{
          document.getElementById('emoji-picker').classList.add('hidden');
          const me = this.currentUser, cid = this.currentChatId; if (!me || !cid) return;
          await Promise.all([rtdbPush(rtdbRef(rtdb, `rtMessages/${{cid}}`), {{ senderId: me.uid, senderName: stripThPrefix(me.displayName || 'User'), text: `${{stk.art}} ${{stk.label}}`, type: 'sticker', stickerId: stk.id, timestamp: rtdbServerTimestamp(), clientTime: Date.now(), readBy: {{ [me.uid]: true }}, reactions: {{}}, pinned: false, deleted: false, edited: false }}), rtdbSet(rtdbRef(rtdb, `rtChatMeta/${{cid}}`), {{ lastMessage: `${{stk.art}} ${{stk.label}}`, lastMessageSender: me.uid, lastMessageReadBy: {{ [me.uid]: true }}, lastMessageDeliveredTo: {{}}, lastMessageTime: rtdbServerTimestamp() }})]);
        }};
        grid.appendChild(b);
      }}); return;
    }}
    grid.style.gridTemplateColumns = '';
    (EMOJI_DATA[category] || EMOJI_DATA.smileys).forEach((em) => {{
      const b = document.createElement('button'); b.type = 'button'; b.className = 'emoji-cell'; b.textContent = em;
      b.onclick = () => {{ const inp = document.getElementById('message-input'); inp.value += em; document.getElementById('send-btn').disabled = !inp.value.trim(); inp.focus(); }};
      grid.appendChild(b);
    }});
  }},
  sendPresence(isP) {{
    if (!this.currentChatId || !this.currentUser) return;
    const ref = rtdbRef(rtdb, `chatSignals/${{this.currentChatId}}/${{this.currentUser.uid}}`);
    if (isP) rtdbOnDisconnect(ref).update({{ inChat: false, presence: 0, typing: 0 }}).catch(() => {{}});
    rtdbUpdate(ref, {{ inChat: Boolean(isP), presence: isP ? Date.now() : 0 }}).catch(() => {{}});
  }},
  sendTyping(isT) {{
    if (!this.currentChatId || !this.currentUser) return;
    const now = Date.now(); if (isT && this._lastTyp && now - this._lastTyp < 2500) return; this._lastTyp = isT ? now : 0;
    rtdbUpdate(rtdbRef(rtdb, `chatSignals/${{this.currentChatId}}/${{this.currentUser.uid}}`), {{ typing: isT ? now : 0 }}).catch(() => {{}});
  }},
  openPinnedModal() {{
    const l = document.getElementById('pinned-list'), e = document.getElementById('pinned-empty');
    const p = this.messages.filter((m) => m.pinned && !m.deleted); l.innerHTML = ''; e.classList.toggle('hidden', p.length > 0);
    p.forEach((m) => {{ const li = document.createElement('li'); li.className = 'list-item-card'; li.innerHTML = `<div>${{escapeHtml(m.text || 'Media')}}</div><div class="list-item-meta">${{escapeHtml(stripThPrefix(m.senderName || ''))}} · ${{this.formatTime(m.timestamp)}}</div>`; li.onclick = () => {{ document.getElementById('pinned-modal').close(); this.scrollToMessage(m.id); }}; l.appendChild(li); }});
    document.getElementById('pinned-modal').showModal();
  }},
  renderSearchResults(term) {{
    const l = document.getElementById('search-results'), e = document.getElementById('search-empty'), g = Boolean(document.getElementById('search-scope-global')?.checked), q = term.trim().toLowerCase();
    const flt = this.searchFilter || 'all';
    l.innerHTML = ''; if (!q && flt === 'all') {{ e.classList.add('hidden'); return; }}
    const matches = this.messages.filter((m) => {{
      if (m.deleted) return false;
      if (flt === 'docs' && m.mediaType !== 'file') return false;
      if (flt === 'images' && m.mediaType !== 'image') return false;
      if (flt === 'text' && (m.mediaType === 'file' || m.mediaType === 'image' || m.mediaType === 'video' || !m.text)) return false;
      if (!q) return true;
      return (m.text || '').toLowerCase().includes(q) || (m.fileName || '').toLowerCase().includes(q);
    }}).map((m) => ({{ text: m.text || (m.fileName ? `📄 ${{m.fileName}}` : (m.mediaType === 'image' ? '🖼️ Photo' : 'Media')), meta: `${{stripThPrefix(m.senderName || '')}} · ${{this.formatTime(m.timestamp)}}`, fn: () => {{ document.getElementById('search-modal').close(); this.scrollToMessage(m.id); }} }}));
    if (g && flt === 'all') (this.peers || []).forEach((p) => {{ if ((p.lastMessage || '').toLowerCase().includes(q) || this.getPeerName(p).toLowerCase().includes(q)) matches.push({{ text: `${{this.getPeerName(p)}}: ${{p.lastMessage || ''}}`, meta: 'Chat Preview', fn: () => {{ document.getElementById('search-modal').close(); this.openChatWith(p); }} }}); }});
    e.classList.toggle('hidden', matches.length > 0);
    matches.forEach((m) => {{ const li = document.createElement('li'); li.className = 'list-item-card'; li.innerHTML = `<div>${{escapeHtml(m.text)}}</div><div class="list-item-meta">${{escapeHtml(m.meta)}}</div>`; li.onclick = m.fn; l.appendChild(li); }});
  }},
  openQuickSwitchModal() {{
    const modal = document.getElementById('quick-switch-modal'), inp = document.getElementById('quick-switch-input');
    if (!modal || !inp) return;
    inp.value = '';
    this.renderQuickSwitchList('');
    modal.showModal();
    setTimeout(() => inp.focus(), 20);
  }},
  renderQuickSwitchList(term) {{
    const ul = document.getElementById('quick-switch-list'); if (!ul) return;
    const q = String(term || '').trim().toLowerCase();
    ul.innerHTML = '';
    const targets = [];
    [...(this.peers || []), ...(this.groups || [])].forEach((p) => {{
      const nm = this.getPeerName(p);
      if (!q || nm.toLowerCase().includes(q) || (p.username || '').toLowerCase().includes(q)) {{
        targets.push({{ label: nm, sub: p.isGroup ? 'Group' : (p.lastMessage || 'Open chat'), run: () => this.openChatWith(p) }});
      }}
    }});
    const existingHandles = new Set((this.peers || []).map((p) => toFbHandle(p.username || p.usernameLower || '')));
    (TEAM_ROSTER || []).forEach((tm) => {{
      if (existingHandles.has(toFbHandle(tm.username))) return;
      if (!q || tm.name.toLowerCase().includes(q) || tm.username.toLowerCase().includes(q)) {{
        targets.push({{ label: tm.name, sub: `@${{tm.username}} · Start chat`, run: () => this.startChatByUsername(tm.username) }});
      }}
    }});
    if (!targets.length) {{
      ul.innerHTML = '<p class="empty-state">No matching teammate or group</p>';
      return;
    }}
    targets.slice(0, 14).forEach((t, idx) => {{
      const li = document.createElement('li');
      li.tabIndex = 0;
      if (idx === 0) li.style.borderColor = 'var(--accent)';
      li.innerHTML = `<strong>${{escapeHtml(t.label)}}</strong><div class="list-item-meta">${{escapeHtml(t.sub)}}</div>`;
      li.onclick = () => {{ document.getElementById('quick-switch-modal')?.close(); t.run(); }};
      li.onkeydown = (e) => {{ if (e.key === 'Enter') li.click(); }};
      ul.appendChild(li);
    }});
  }},
  exportChat() {{
    if (!this.messages.length) {{ showToast('Nothing to export.'); return; }}
    const txt = this.messages.map((m) => `[${{this.formatTime(m.timestamp)}}] ${{stripThPrefix(m.senderName || 'User')}}: ${{m.deleted ? '[Deleted]' : (m.text || '[Media]')}}`).join('\\n');
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([txt], {{ type: 'text/plain;charset=utf-8' }})); a.download = `telecomhub-chat-${{new Date().toISOString().slice(0,10)}}.txt`; a.click(); URL.revokeObjectURL(a.href);
  }},
  toggleDrawer(open) {{ document.getElementById('drawer')?.classList.toggle('hidden', !open); }},
  togglePrivacyShield() {{
    const s = document.getElementById('chat-screen'), on = s.classList.toggle('privacy-on');
    document.getElementById('privacy-btn')?.classList.toggle('privacy-active', on);
    localStorage.setItem('th-chat-privacy', on ? '1' : '0');
    showToast(on ? 'Privacy Shield ON (hover to read)' : 'Privacy Shield OFF');
  }},
  formatDateLabel(ts) {{
    if (!ts) return 'Today';
    const d = new Date(ts?.toDate ? ts.toDate() : ts);
    if (Number.isNaN(d.getTime())) return 'Today';
    const now = new Date();
    const d0 = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const t0 = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
    const diff = Math.round((d0 - t0) / 86400000);
    if (diff === 0) return 'Today';
    if (diff === 1) return 'Yesterday';
    return d.toLocaleDateString([], d.getFullYear() === now.getFullYear() ? {{ day: 'numeric', month: 'short' }} : {{ day: 'numeric', month: 'short', year: 'numeric' }});
  }},
  formatTime(ts) {{ return ts ? new Date(ts?.toDate ? ts.toDate() : ts).toLocaleTimeString([], {{ hour: '2-digit', minute: '2-digit' }}) : '...'; }},
  formatSidebarTime(ts) {{
    if (!ts) return ''; const d = new Date(ts?.toDate ? ts.toDate() : ts); if (Number.isNaN(d.getTime())) return '';
    const now = new Date(), d0 = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime(), t0 = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
    const diff = Math.round((d0 - t0) / 86400000);
    if (diff === 0) return d.toLocaleTimeString([], {{ hour: '2-digit', minute: '2-digit' }});
    if (diff === 1) return 'Yesterday';
    return d.toLocaleDateString([], {{ day: 'numeric', month: 'short' }});
  }},
  bindUIEvents() {{
    document.getElementById('show-register')?.addEventListener('click', () => this.showScreen('register-screen'));
    document.getElementById('show-login')?.addEventListener('click', () => this.showScreen('auth-screen'));
    document.getElementById('auth-form')?.addEventListener('submit', async (e) => {{
      e.preventDefault(); const err = document.getElementById('auth-error'), b = document.getElementById('auth-submit'); err.textContent = ''; b.disabled = true; b.textContent = 'Signing in...';
      try {{ await customAuth.signIn(document.getElementById('username').value, document.getElementById('password').value); }}
      catch (ex) {{ err.textContent = ex.message; }} finally {{ b.disabled = false; b.textContent = 'Sign In'; }}
    }});
    document.getElementById('register-form')?.addEventListener('submit', async (e) => {{
      e.preventDefault(); const err = document.getElementById('reg-error'), b = document.getElementById('register-submit'); err.textContent = '';
      if (document.getElementById('reg-password').value !== document.getElementById('reg-confirm').value) {{ err.textContent = 'Passwords do not match.'; return; }}
      b.disabled = true; b.textContent = 'Creating...';
      try {{ await customAuth.signUp(document.getElementById('reg-username').value, document.getElementById('reg-password').value, document.getElementById('reg-invite').value); }}
      catch (ex) {{ err.textContent = ex.message; }} finally {{ b.disabled = false; b.textContent = 'Create Account'; }}
    }});
    const mi = document.getElementById('message-input'), sb = document.getElementById('send-btn');
    mi?.addEventListener('input', () => {{ sb.disabled = !mi.value.trim(); mi.style.height = 'auto'; mi.style.height = `${{Math.min(mi.scrollHeight, 110)}}px`; if (this.currentChatId) this.saveDraft(this.currentChatId, mi.value); this.sendTyping(true); clearTimeout(this.typingTimer); this.typingTimer = setTimeout(() => this.sendTyping(false), 2500); }});
    mi?.addEventListener('keydown', (e) => {{ if (e.key === 'Enter' && !e.shiftKey) {{ e.preventDefault(); this.sendMessage(); }} }});
    sb?.addEventListener('click', () => this.sendMessage());
    const mediaIn = document.getElementById('media-input');
    document.getElementById('attach-btn')?.addEventListener('click', () => mediaIn?.click());
    mediaIn?.addEventListener('change', (e) => {{ if (e.target.files?.length) this.handleMediaSelect(e.target.files); mediaIn.value = ''; }});
    document.addEventListener('paste', (e) => {{ if (!this.currentChatId || document.querySelector('dialog[open]')) return; for (const it of (e.clipboardData?.items || [])) {{ if (it.type.startsWith('image/') || it.type.startsWith('video/')) {{ const f = it.getAsFile(); if (f) {{ e.preventDefault(); this.handleMediaSelect(f); return; }} }} }} }});
    document.getElementById('cancel-reply-btn')?.addEventListener('click', () => this.clearReplyOrEdit());
    document.getElementById('sidebar-search-input')?.addEventListener('input', (e) => {{ this.sidebarSearch = e.target.value; this.renderSidebarPeers(); }});
    const closeMS = () => {{ this.pendingMediaFile = null; this._mediaEditorState = null; document.getElementById('media-send-modal')?.close(); }};
    document.getElementById('media-send-cancel')?.addEventListener('click', closeMS);
    document.getElementById('media-send-cancel-x')?.addEventListener('click', closeMS);
    document.getElementById('media-send-confirm')?.addEventListener('click', () => {{ const c = document.getElementById('media-caption-input')?.value || ''; document.getElementById('media-send-modal')?.close(); this.uploadPendingMedia(c); }});
    document.getElementById('media-rotate-btn')?.addEventListener('click', () => {{ const st = this._mediaEditorState; if (!st?.workCanvas) return; const t = document.createElement('canvas'); t.width = st.workCanvas.height; t.height = st.workCanvas.width; const ctx = t.getContext('2d'); ctx.translate(t.width/2, t.height/2); ctx.rotate(Math.PI/2); ctx.drawImage(st.workCanvas, -st.workCanvas.width/2, -st.workCanvas.height/2); st.workCanvas = t; st.sel = null; this._mediaEdited = true; st.redraw?.(); }});
    document.getElementById('media-blur-btn')?.addEventListener('click', (e) => {{ const st = this._mediaEditorState; if (!st) return; st.blurMode = !st.blurMode; e.currentTarget.classList.toggle('active', st.blurMode); }});
    document.getElementById('media-crop-apply-btn')?.addEventListener('click', () => {{ const st = this._mediaEditorState; if (!st?.sel || st.sel.w < 12) return; const t = document.createElement('canvas'); t.width = Math.round(st.sel.w); t.height = Math.round(st.sel.h); t.getContext('2d').drawImage(st.workCanvas, st.sel.x, st.sel.y, st.sel.w, st.sel.h, 0, 0, t.width, t.height); st.workCanvas = t; st.sel = null; this._mediaEdited = true; st.redraw?.(); }});
    document.getElementById('media-crop-reset-btn')?.addEventListener('click', () => {{ const st = this._mediaEditorState; if (!st?.origCanvas) return; st.workCanvas.width = st.origCanvas.width; st.workCanvas.height = st.origCanvas.height; st.workCanvas.getContext('2d').drawImage(st.origCanvas, 0, 0); st.sel = null; this._mediaEdited = false; st.redraw?.(); }});
    document.getElementById('sidebar-menu-btn')?.addEventListener('click', () => this.toggleDrawer(true));
    document.getElementById('close-drawer')?.addEventListener('click', () => this.toggleDrawer(false));
    document.getElementById('drawer-backdrop')?.addEventListener('click', () => this.toggleDrawer(false));
    document.getElementById('close-chat-btn')?.addEventListener('click', () => this.closeChat());
    document.getElementById('menu-close-chat-btn')?.addEventListener('click', () => this.closeChat());
    try {{
      const syncParentLayout = () => {{
        const pWin = window.parent;
        const pDoc = pWin && pWin.document;
        const fr = window.frameElement && window.frameElement.getBoundingClientRect ? window.frameElement.getBoundingClientRect() : null;
        if (pWin && fr) {{
          const avail = Math.max(320, Math.floor(pWin.innerHeight - Math.max(0, fr.top)));
          document.documentElement.style.height = avail + 'px';
          document.body.style.height = avail + 'px';
          const appEl = document.getElementById('app');
          if (appEl) appEl.style.height = avail + 'px';
        }}
        if (!pDoc) return;
        const sb = pDoc.querySelector('[data-testid="stSidebar"]');
        const expBtn = pDoc.querySelector('[data-testid="stExpandSidebarButton"]');
        const expVisible = Boolean(expBtn && expBtn.getBoundingClientRect().width > 0 && getComputedStyle(expBtn).visibility !== 'hidden');
        const frameAtLeftEdge = Boolean(pWin.innerWidth > 768 && fr && fr.left < 60);
        const isCollapsed = frameAtLeftEdge || (sb ? (sb.getAttribute('aria-expanded') === 'false' || sb.getBoundingClientRect().width < 40 || expVisible) : expVisible);
        document.body.classList.toggle('st-sb-collapsed', isCollapsed);
      }};
      syncParentLayout();
      if (window.parent?.document?.body && typeof MutationObserver !== 'undefined') {{
        new MutationObserver(syncParentLayout).observe(window.parent.document.body, {{
          attributes: true, subtree: true, childList: true, attributeFilter: ['aria-expanded', 'class', 'style']
        }});
      }}
      window.addEventListener('resize', syncParentLayout);
      try {{ window.parent?.addEventListener('resize', syncParentLayout); }} catch {{}}
      setInterval(syncParentLayout, 450);
    }} catch {{}}
    document.getElementById('logout-btn')?.addEventListener('click', () => {{ this.toggleDrawer(false); customAuth.signOut(); }});
    document.getElementById('privacy-btn')?.addEventListener('click', () => this.togglePrivacyShield());
    document.getElementById('dnd-toggle-btn')?.addEventListener('click', () => {{
      const next = localStorage.getItem('th-chat-dnd') !== '1';
      localStorage.setItem('th-chat-dnd', next ? '1' : '0');
      this.syncDndButtonUi();
      showToast(next ? 'Sound muted (DND ON)' : 'Notification sound ON');
    }});
    document.getElementById('quick-switch-btn')?.addEventListener('click', () => this.openQuickSwitchModal());
    document.getElementById('quick-switch-input')?.addEventListener('input', (e) => this.renderQuickSwitchList(e.target.value));
    document.getElementById('quick-switch-input')?.addEventListener('keydown', (e) => {{
      if (e.key === 'Enter') {{ e.preventDefault(); document.querySelector('#quick-switch-list li')?.click(); }}
    }});
    document.querySelectorAll('#search-filter-pills .search-filter-pill').forEach((pill) => pill.addEventListener('click', () => {{
      document.querySelectorAll('#search-filter-pills .search-filter-pill').forEach((x) => x.classList.remove('active'));
      pill.classList.add('active');
      this.searchFilter = pill.dataset.filter || 'all';
      this.renderSearchResults(document.getElementById('search-input')?.value || '');
    }}));
    document.addEventListener('keydown', (e) => {{
      if (e.altKey && e.key.toLowerCase() === 'p') {{ e.preventDefault(); this.togglePrivacyShield(); return; }}
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {{ e.preventDefault(); this.openQuickSwitchModal(); return; }}
      if (e.key === 'Escape') {{
        const openDlg = document.querySelector('dialog[open]');
        if (openDlg) return;
        const cMenu = document.getElementById('context-menu'), mMenu = document.getElementById('chat-more-menu'), ePick = document.getElementById('emoji-picker');
        if (cMenu && !cMenu.classList.contains('hidden')) {{ cMenu.classList.add('hidden'); return; }}
        if (mMenu && !mMenu.classList.contains('hidden')) {{ mMenu.classList.add('hidden'); return; }}
        if (ePick && !ePick.classList.contains('hidden')) {{ ePick.classList.add('hidden'); return; }}
        if (this.currentChatId) this.closeChat();
      }}
    }});
    document.querySelectorAll('.drawer-item[data-screen]').forEach((b) => b.addEventListener('click', () => {{ this.toggleDrawer(false); const t = b.dataset.screen; if (t === 'starred') this.openStarredModal(); if (t === 'pinned') this.openPinnedModal(); if (t === 'search') document.getElementById('search-modal').showModal(); if (t === 'settings') document.getElementById('settings-modal').showModal(); }}));
    document.getElementById('saved-messages-btn')?.addEventListener('click', () => this.openSavedMessages());
    document.getElementById('drawer-saved-btn')?.addEventListener('click', () => {{ this.toggleDrawer(false); this.openSavedMessages(); }});
    document.getElementById('welcome-saved-btn')?.addEventListener('click', () => this.openSavedMessages());
    document.getElementById('pin-chat-btn')?.addEventListener('click', () => this.togglePinChat());
    document.getElementById('mark-unread-btn')?.addEventListener('click', () => this.markCurrentChatUnread());
    document.getElementById('export-chat-btn')?.addEventListener('click', () => this.exportChat());
    document.querySelectorAll('#sidebar-tabs .sidebar-tab').forEach((tb) => tb.addEventListener('click', () => {{ document.querySelectorAll('#sidebar-tabs .sidebar-tab').forEach((x) => x.classList.remove('active')); tb.classList.add('active'); this.sidebarTab = tb.dataset.tab || 'all'; this.renderSidebarPeers(); }}));
    ['welcome-new-chat-btn','new-chat-btn','drawer-new-chat-btn'].forEach((id) => document.getElementById(id)?.addEventListener('click', () => {{
      this.toggleDrawer(false);
      document.getElementById('new-chat-error').textContent = '';
      const chipsBox = document.getElementById('team-roster-chips');
      if (chipsBox) {{
        chipsBox.innerHTML = '';
        (TEAM_ROSTER || []).forEach((tm) => {{
          const b = document.createElement('button');
          b.type = 'button';
          b.className = 'btn btn-secondary btn-sm';
          b.style.cssText = 'border-radius:999px;font-size:0.78rem;padding:4px 10px;';
          b.textContent = `${{tm.name}} (@${{tm.username}})`;
          b.onclick = () => {{ document.getElementById('partner-username-input').value = tm.username; this.startChatByUsername(tm.username); }};
          chipsBox.appendChild(b);
        }});
      }}
      document.getElementById('new-chat-modal').showModal();
      document.getElementById('partner-username-input').focus();
    }}));
    document.getElementById('new-chat-form')?.addEventListener('submit', (e) => {{ e.preventDefault(); this.startChatByUsername(document.getElementById('partner-username-input').value); }});
    ['new-group-btn','drawer-new-group-btn'].forEach((id) => document.getElementById(id)?.addEventListener('click', () => {{ this.toggleDrawer(false); this.openNewGroupModal(); }}));
    document.getElementById('new-group-form')?.addEventListener('submit', (e) => {{ e.preventDefault(); const m = Array.from(document.querySelectorAll('#group-members-checklist input:checked')).map((c) => c.value); this.createGroup(document.getElementById('group-name-input').value, m, document.getElementById('group-icon-file')?.files?.[0] || null); }});
    document.getElementById('pinned-banner')?.addEventListener('click', () => this.openPinnedModal());
    document.getElementById('search-open-btn')?.addEventListener('click', () => {{ document.getElementById('search-modal').showModal(); document.getElementById('search-input').focus(); }});
    document.getElementById('search-input')?.addEventListener('input', (e) => this.renderSearchResults(e.target.value));
    document.getElementById('search-scope-global')?.addEventListener('change', () => this.renderSearchResults(document.getElementById('search-input')?.value || ''));
    document.getElementById('chat-more-btn')?.addEventListener('click', (e) => {{ e.stopPropagation(); document.getElementById('chat-more-menu')?.classList.toggle('hidden'); }});
    document.getElementById('chat-more-menu')?.addEventListener('click', () => document.getElementById('chat-more-menu')?.classList.add('hidden'));
    document.getElementById('chat-info-btn')?.addEventListener('click', () => this.toggleChatInfoPanel());
    document.getElementById('chat-info-close-btn')?.addEventListener('click', () => this.toggleChatInfoPanel(false));
    document.getElementById('chat-mute-chk')?.addEventListener('change', (e) => {{ if (this.currentUser && this.currentChatId) rtdbSet(rtdbRef(rtdb, `rtUserPrefs/${{this.currentUser.uid}}/mutedChats/${{this.currentChatId}}`), Boolean(e.target.checked)); }});
    document.querySelectorAll('#chat-color-swatches .color-swatch').forEach((sw) => sw.addEventListener('click', () => {{ if (this.currentUser && this.currentChatId) rtdbUpdate(rtdbRef(rtdb, `rtUserPrefs/${{this.currentUser.uid}}/thChatThemes/${{this.currentChatId}}`), {{ color: sw.dataset.color || 'default' }}).then(() => showToast('Bubble theme updated!')); }}));
    document.getElementById('schedule-open-btn')?.addEventListener('click', () => this.openScheduleModal());
    document.getElementById('schedule-form')?.addEventListener('submit', (e) => {{ e.preventDefault(); this.scheduleCurrentMessage(); }});
    document.querySelectorAll('.modal-close-btn').forEach((b) => b.addEventListener('click', () => document.getElementById(b.dataset.close)?.close()));
    document.getElementById('emoji-btn')?.addEventListener('click', (e) => {{ e.stopPropagation(); document.getElementById('emoji-picker').classList.toggle('hidden'); }});
    document.querySelectorAll('.emoji-categories button').forEach((tb) => tb.addEventListener('click', () => {{ document.querySelectorAll('.emoji-categories button').forEach((x) => x.setAttribute('aria-selected','false')); tb.setAttribute('aria-selected','true'); this.renderEmojiGrid(tb.dataset.category); }}));
    document.querySelectorAll('#context-menu .context-menu-item').forEach((it) => it.addEventListener('click', () => {{
      const mid = this.activeContextMsgId, act = it.dataset.action; document.getElementById('context-menu').classList.add('hidden');
      if (!mid) return;
      if (act === 'reply') this.startReply(mid); if (act === 'forward') this.openForwardModal(mid);
      if (act === 'copy') {{ const m = this.messages.find((x) => x.id === mid); if (m?.text) navigator.clipboard?.writeText(m.text).then(() => showToast('Copied!')); }}
      if (act === 'react') this.openReactionPicker(mid); if (act === 'star') this.toggleStarMessage(mid);
      if (act === 'pin') this.togglePin(mid); if (act === 'info') this.openMessageInfoModal(mid);
      if (act === 'edit') this.startEdit(mid); if (act === 'delete') this.deleteMessage(mid);
    }}));
    document.querySelectorAll('#reaction-picker .reaction-btn').forEach((b) => b.addEventListener('click', () => {{ document.getElementById('reaction-picker').classList.add('hidden'); if (this.activeContextMsgId) this.toggleReaction(this.activeContextMsgId, b.dataset.reaction); }}));
    document.addEventListener('click', (e) => {{
      if (!e.target.closest('#context-menu')) document.getElementById('context-menu')?.classList.add('hidden');
      if (!e.target.closest('#reaction-picker') && !e.target.closest('#context-menu')) document.getElementById('reaction-picker')?.classList.add('hidden');
      if (!e.target.closest('#emoji-picker') && !e.target.closest('#emoji-btn')) document.getElementById('emoji-picker')?.classList.add('hidden');
      if (!e.target.closest('#chat-more-menu') && !e.target.closest('#chat-more-btn')) document.getElementById('chat-more-menu')?.classList.add('hidden');
    }});
    document.getElementById('edit-peer-name-btn')?.addEventListener('click', () => {{ if (!this.currentPeer) return; document.getElementById('rename-peer-input').value = this.peerAliases?.[this.currentPeer.uid] || ''; document.getElementById('rename-peer-modal').showModal(); }});
    document.getElementById('rename-peer-form')?.addEventListener('submit', async (e) => {{ e.preventDefault(); const v = document.getElementById('rename-peer-input').value.trim(); const ref = rtdbRef(rtdb, `rtAliases/${{this.currentUser.uid}}/${{this.currentPeer.uid}}`); if (v) await rtdbSet(ref, v); else await rtdbRemove(ref); document.getElementById('rename-peer-modal').close(); }});
    document.getElementById('rename-peer-reset')?.addEventListener('click', async () => {{ await rtdbRemove(rtdbRef(rtdb, `rtAliases/${{this.currentUser.uid}}/${{this.currentPeer.uid}}`)); document.getElementById('rename-peer-modal').close(); }});
    document.getElementById('force-logout-all-btn')?.addEventListener('click', () => customAuth.forceLogoutAllDevices());
    document.getElementById('change-pass-btn')?.addEventListener('click', async () => {{ try {{ await customAuth.changePassword(document.getElementById('curr-pass-input').value, document.getElementById('new-pass-input').value); showToast('Password updated!'); }} catch (ex) {{ showToast(ex.message); }} }});
    document.getElementById('my-dp-upload-btn')?.addEventListener('click', () => document.getElementById('my-dp-file')?.click());
    document.getElementById('my-dp-file')?.addEventListener('change', async (e) => {{
      const f = e.target.files?.[0]; if (!f || !this.currentUser) return;
      const fd = new FormData(); fd.append('file', f); fd.append('upload_preset', cloudinaryConfig.uploadPreset);
      const r = await fetch(`https://api.cloudinary.com/v1_1/${{cloudinaryConfig.cloudName}}/image/upload`, {{ method: 'POST', body: fd }});
      const d = await r.json(); if (d.secure_url) await rtdbUpdate(rtdbRef(rtdb, `rtProfiles/${{this.currentUser.uid}}`), {{ dpUrl: d.secure_url }});
      e.target.value = '';
    }});
    document.getElementById('my-dp-remove-btn')?.addEventListener('click', () => {{ if (this.currentUser) rtdbUpdate(rtdbRef(rtdb, `rtProfiles/${{this.currentUser.uid}}`), {{ dpUrl: '' }}); }});
    document.getElementById('dp-privacy-select')?.addEventListener('change', (e) => {{ if (this.currentUser) rtdbUpdate(rtdbRef(rtdb, `rtProfiles/${{this.currentUser.uid}}`), {{ dpPrivacy: e.target.value }}); }});
    document.getElementById('my-bio-save-btn')?.addEventListener('click', () => {{ if (this.currentUser) rtdbUpdate(rtdbRef(rtdb, `rtProfiles/${{this.currentUser.uid}}`), {{ bio: document.getElementById('my-bio-input').value.trim().slice(0, 50) }}).then(() => showToast('Bio saved!')); }});
    document.getElementById('notif-btn')?.addEventListener('click', async () => {{ if ('Notification' in window) {{ const p = await Notification.requestPermission(); showToast(p === 'granted' ? 'Notifications ON' : 'Blocked in browser'); }} }});
    document.getElementById('notif-sound-select')?.addEventListener('change', (e) => {{ localStorage.setItem('th-chat-notif-sound', e.target.value); this.playNotifSound(e.target.value); }});
    document.getElementById('notif-sound-test-btn')?.addEventListener('click', () => this.playNotifSound(document.getElementById('notif-sound-select')?.value || 'chime'));
    document.getElementById('auto-clear-clipboard-chk')?.addEventListener('change', (e) => {{ if (this.currentUser) rtdbSet(rtdbRef(rtdb, `rtUserPrefs/${{this.currentUser.uid}}/autoClearClipboard`), Boolean(e.target.checked)); }});
    document.getElementById('media-download-btn')?.addEventListener('click', () => {{ const u = this.activeMediaPreview?.url; if (u) window.open(u, '_blank', 'noopener'); }});
    document.getElementById('media-copy-btn')?.addEventListener('click', async () => {{
      try {{ const r = await fetch(this.activeMediaPreview.url), b = await r.blob(), bmp = await createImageBitmap(b), c = document.createElement('canvas'); c.width = bmp.width; c.height = bmp.height; c.getContext('2d').drawImage(bmp, 0, 0); const pb = await new Promise((res) => c.toBlob(res, 'image/png')); await navigator.clipboard.write([new ClipboardItem({{ 'image/png': pb }})]); showToast('Copied!'); }} catch {{ showToast('Use Download'); }}
    }});
    document.getElementById('group-leave-btn')?.addEventListener('click', async () => {{ if (this.currentPeer?.isGroup && this.currentUser) {{ await rtdbRemove(rtdbRef(rtdb, `rtUserGroups/${{this.currentUser.uid}}/${{this.currentPeer.uid}}`)); this.closeChat(); this.toggleChatInfoPanel(false); }} }});
    document.getElementById('group-delete-btn')?.addEventListener('click', () => this.deleteCurrentGroup());
    document.getElementById('group-add-member-btn')?.addEventListener('click', () => this.addSelectedMemberToGroup());
    document.getElementById('clear-chat-btn')?.addEventListener('click', () => this.clearCurrentChat(true));
    document.getElementById('info-clear-chat-btn')?.addEventListener('click', () => this.clearCurrentChat(true));
    document.getElementById('group-icon-edit-btn')?.addEventListener('click', () => document.getElementById('group-icon-edit-file')?.click());
    document.getElementById('group-icon-edit-file')?.addEventListener('change', async (e) => {{
      const f = e.target.files?.[0]; if (!f || !this.currentPeer?.isGroup) return;
      const fd = new FormData(); fd.append('file', f); fd.append('upload_preset', cloudinaryConfig.uploadPreset);
      const r = await fetch(`https://api.cloudinary.com/v1_1/${{cloudinaryConfig.cloudName}}/image/upload`, {{ method: 'POST', body: fd }});
      const d = await r.json(); if (d.secure_url) await rtdbUpdate(rtdbRef(rtdb, `rtGroups/${{this.currentPeer.uid}}`), {{ iconUrl: d.secure_url }});
    }});
  }}
}};

document.addEventListener('DOMContentLoaded', () => {{
  document.documentElement.setAttribute('data-theme', '{theme_attr}');
  try {{
    const cachedSess = JSON.parse(localStorage.getItem(SESSION_META_KEY) || 'null');
    if (cachedSess && cachedSess.uid) {{
      chatEngine.showScreen('chat-screen');
    }}
  }} catch {{}}
  chatEngine.init();
  rtdbOnValue(rtdbRef(rtdb, '.info/serverTimeOffset'), (s) => {{ const v = Number(s.val() || 0); if (Number.isFinite(v)) SERVER_TIME_OFFSET_MS = v; }});
  const ssoHandle = toFbHandle(PORTAL_USER);
  onAuthStateChanged(auth, async (user) => {{
    if (user) {{
      const curHandle = String(user.email || '').split('@')[0].toLowerCase();
      if (ssoHandle && curHandle !== ssoHandle) {{
        await fbSignOut(auth).catch(() => {{}});
        return;
      }}
      const now = Date.now();
      localStorage.setItem(SESSION_META_KEY, JSON.stringify({{ uid: user.uid, issuedAt: now, lastActive: now, ua: getUaFingerprint() }}));
      try {{
        const mSnap = await rtdbGet(rtdbRef(rtdb, `members/${{user.uid}}`));
        if (!mSnap.exists()) await rtdbSet(rtdbRef(rtdb, `members/${{user.uid}}`), INVITE_SHA256);
      }} catch {{}}
      const disp = stripThPrefix(PORTAL_DISPLAY || PORTAL_USER || user.displayName || 'User');
      if (user.displayName !== disp) await updateProfile(user, {{ displayName: disp }}).catch(() => {{}});
      setDoc(doc(db, 'usernames', curHandle || ssoHandle), {{ uid: user.uid, username: stripThPrefix(PORTAL_USER || curHandle), createdAt: serverTimestamp() }}, {{ merge: true }}).catch(() => {{}});
      setDoc(doc(db, 'users', user.uid), {{ uid: user.uid, username: disp, usernameLower: curHandle || ssoHandle, isOnline: true, notBefore: 0, lastSeen: serverTimestamp() }}, {{ merge: true }}).catch(() => {{}});
      chatEngine.onUserSignedIn(user);
    }} else {{
      try {{
        await customAuth.ensurePortalSso(PORTAL_USER, PORTAL_DISPLAY, PORTAL_SSO_KEY);
      }} catch (ssoErr) {{
        document.getElementById('username').value = PORTAL_USER || '';
        const errBox = document.getElementById('auth-error');
        if (errBox) errBox.textContent = ssoErr?.message || 'Enter your existing chat password once to link.';
        chatEngine.onUserSignedOut();
      }}
    }}
  }});
  const syncNet = () => {{
    const on = navigator.onLine;
    document.getElementById('offline-banner')?.classList.toggle('hidden', on);
    if (on && !document.hidden) customAuth.updateOnlineStatus(true, true);
    else if (!on) customAuth.updateOnlineStatus(false);
  }};
  window.addEventListener('online', syncNet); window.addEventListener('offline', syncNet);
  document.addEventListener('visibilitychange', () => {{
    if (!document.hidden && navigator.onLine) customAuth.updateOnlineStatus(true, true);
  }});
  window.addEventListener('beforeunload', () => customAuth.updateOnlineStatus(false));
  window.addEventListener('pagehide', () => customAuth.updateOnlineStatus(false));
  ['pointerdown','keydown'].forEach((ev) => document.addEventListener(ev, () => {{ if (auth.currentUser) customAuth.touchSessionActivity(); }}, {{ passive: true }}));
}});
</script>
</body>
</html>"""


def render_team_chat_view(current_user=None, dark_mode=False):
    """Renders TH Connect seamlessly inside Telecom Hub."""
    components.html(build_team_chat_html(current_user, dark_mode=dark_mode), height=760, scrolling=False)
