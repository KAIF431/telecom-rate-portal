"""
Strict Base Rate Manager for Telecom Rate Portal.
- Stores custom admin-managed Base Rates atomically in templates/base_rates.json (initial 50 destinations).
- Falls back automatically to live CC sheet's MCM column (cached by CC SHA256; CLI fallback if missing).
- Enforces strict role control: only 'admin' and 'super_admin' can create/update/delete base rates.
"""

import json
import os
import re
import threading
from datetime import datetime, timezone

import pandas as pd
import billing_manager as bm

APP_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(APP_DIR, "templates")
BASE_RATES_JSON = os.path.join(TEMPLATES_DIR, "base_rates.json")

_LOCK = threading.RLock()
_CUSTOM_CACHE = None
_CUSTOM_SIG = None
_CC_MCM_CACHE = None
_CC_MCM_SIG = None

DEFAULT_CUSTOM_BASE_RATES = {
    "Australia Fix": "0.009",
    "Australia Mobile": "0.018",
    "Bangladesh": "0.008",
    "Belgium": "0.018",
    "Brazil": "0.0035",
    "Cambodia": "0.06",
    "Chile": "0.0035",
    "China": "0.35",
    "Colombia": "0.0018",
    "France": "0.01",
    "Germany Fixed": "0.01",
    "Germany Mobile": "0.014",
    "Hong kong": "0.16",
    "Hungary": "0.017",
    "India": "0.009",
    "Indonesia": "0.028",
    "Ireland": "0.017",
    "Italy": "0.009",
    "Japan Fix": "0.01",
    "Japan Mobile": "0.02",
    "Malaysia": "0.006",
    "Mexico": "0.0013",
    "Myanmar": "0.03",
    "New Zealand fixed": "0.015",
    "New Zealand Mobile": "0.018",
    "Oman": "0.06",
    "Pakistan": "0.035",
    "Peru": "0.002",
    "Phili": "0.04",
    "Poland": "0.006",
    "Romania": "0.007",
    "Russia": "0.175",
    "Singapore": "0.05",
    "South korea": "0.0165",
    "Spain": "0.008",
    "Switzerland Fixed": "0.035",
    "Switzerland Mobile": "0.05",
    "Tanzania": "0.12",
    "Thailand": "0.0145",
    "Turkey": "0.16",
    "UAE": "0.115",
    "UK Fixed": "0.005",
    "UK Mobile": "0.016",
    "Vietnam": "0.03",
    "Taiwan": "0.065",
    "Afghanistan": "0.135",
    "Afghanistan (AWCC)": "0.135",
    "Macao": "0.3",
    "Argentina": "0.098",
    "Sweden": "0.02",
}

_ALIASES = {
    "phili": "philippines",
    "philippines": "phili",
    "uk": "united kingdom",
    "united kingdom": "uk",
    "uae": "united arab emirates",
    "united arab emirates": "uae",
    "south korea": "korea republic of",
    "macao": "macau",
    "macau": "macao",
}


def invalidate_base_rate_cache():
    global _CUSTOM_CACHE, _CUSTOM_SIG, _CC_MCM_CACHE, _CC_MCM_SIG
    with _LOCK:
        _CUSTOM_CACHE = None
        _CUSTOM_SIG = None
        _CC_MCM_CACHE = None
        _CC_MCM_SIG = None


bm.register_cache_clearer(invalidate_base_rate_cache)


def can_edit_base_rates(user_or_role) -> bool:
    """Strict permission guard: ONLY 'admin' and 'super_admin' may modify base rates."""
    if isinstance(user_or_role, dict):
        role = str(user_or_role.get("role", "")).strip().lower()
    else:
        role = str(user_or_role or "").strip().lower()
    return role in ("admin", "super_admin")


def _fmt_rate(val) -> str:
    try:
        s = str(val).replace("$", "").replace(",", ".").strip()
        if not s or s.lower() in ("nan", "none", "null", "-", "blocked", "n/a"):
            return ""
        f = float(s)
        if f <= 0:
            return ""
        out = f"{round(f, 6):.6f}".rstrip("0").rstrip(".")
        return out or "0"
    except Exception:
        return ""


def _norm_key(text: str) -> str:
    s = re.sub(r"[^a-z0-9]+", " ", str(text or "").strip().lower()).strip()
    return s


def _now_iso():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def ensure_base_rates_file():
    with _LOCK:
        if os.path.exists(BASE_RATES_JSON):
            return
        payload = {
            "version": 1,
            "updated_at": _now_iso(),
            "updated_by": "system_seed",
            "rates": dict(DEFAULT_CUSTOM_BASE_RATES),
        }
        bm._atomic_write_json(BASE_RATES_JSON, payload)


def load_custom_base_rates() -> dict:
    """Returns {DestinationLabel: rate_str}, auto-reloading if base_rates.json changed on disk."""
    global _CUSTOM_CACHE, _CUSTOM_SIG
    ensure_base_rates_file()
    sig = bm.file_signature(BASE_RATES_JSON)["sha256"]
    with _LOCK:
        if _CUSTOM_CACHE is not None and _CUSTOM_SIG == sig:
            return dict(_CUSTOM_CACHE)
        try:
            with open(BASE_RATES_JSON, "r", encoding="utf-8") as f:
                raw = json.load(f)
            rates = raw.get("rates", {}) if isinstance(raw, dict) else {}
            clean = {str(k).strip(): str(v).strip() for k, v in rates.items() if str(k).strip() and _fmt_rate(v)}
            _CUSTOM_CACHE = clean
            _CUSTOM_SIG = sig
            return dict(clean)
        except Exception:
            return dict(DEFAULT_CUSTOM_BASE_RATES)


def load_cc_mcm_fallback_rows():
    """
    Reads Summary + MCM (+ Dial Code) from live Master CC sheet (falling back to CLI if missing).
    Automatically reloads whenever CC_Rates_Sheet_2026_02_01.xlsx SHA256 changes!
    Returns list of dicts: [{"destination", "dial_code", "rate", "source"}]
    """
    global _CC_MCM_CACHE, _CC_MCM_SIG
    cc_path = bm.path_for("cc_rates")
    cli_path = bm.path_for("cli_rates")
    cc_sig = bm.file_signature(cc_path)["sha256"]
    cli_sig = bm.file_signature(cli_path)["sha256"]
    comb_sig = f"{cc_sig}|{cli_sig}"

    with _LOCK:
        if _CC_MCM_CACHE is not None and _CC_MCM_SIG == comb_sig:
            return _CC_MCM_CACHE

        rows = []
        seen_dests = set()
        for src_label, p_ref in (("CC (MCM)", cc_path), ("CLI (MCM)", cli_path)):
            if not os.path.exists(p_ref):
                continue
            try:
                try:
                    df = pd.read_excel(p_ref, dtype=str, engine="calamine")
                except Exception:
                    df = pd.read_excel(p_ref, dtype=str)
            except Exception:
                continue
            cols_l = {str(c).strip().lower(): c for c in df.columns}
            sum_c = next((cols_l[k] for k in ("summary", "destination", "country") if k in cols_l), None)
            code_c = next((cols_l[k] for k in ("dial code", "dialcode", "code") if k in cols_l), None)
            mcm_c = next((cols_l[k] for k in ("mcm", "new rate", "rate") if k in cols_l), None)
            if sum_c is None or mcm_c is None:
                continue

            code_vals = df[code_c].tolist() if code_c is not None else [None] * len(df)
            for d_raw, r_raw, c_raw in zip(df[sum_c].tolist(), df[mcm_c].tolist(), code_vals):
                d_str = str(d_raw).strip()
                if not d_str or d_str.lower() in ("nan", "none", ""):
                    continue
                r_str = _fmt_rate(r_raw)
                if not r_str:
                    continue
                c_str = str(c_raw).split(".")[0].strip() if code_c is not None and pd.notna(c_raw) else ""
                dk = _norm_key(d_str)
                if dk in seen_dests:
                    continue
                seen_dests.add(dk)
                rows.append({
                    "destination": d_str,
                    "dial_code": c_str,
                    "rate": r_str,
                    "source": src_label,
                })

        _CC_MCM_CACHE = rows
        _CC_MCM_SIG = comb_sig
        return rows


def _word_in(needle: str, hay: str) -> bool:
    """True when needle appears in hay as whole word(s) ('oman' is never found inside 'romania')."""
    if not needle or not hay:
        return False
    return re.search(r"(?<![a-z0-9])" + re.escape(needle) + r"(?![a-z0-9])", hay) is not None


def _word_prefix_in(needle: str, hay: str) -> bool:
    """True when a word in hay starts with needle ('kazak' -> 'kazakhstan')."""
    if not needle or not hay:
        return False
    return re.search(r"(?<![a-z0-9])" + re.escape(needle), hay) is not None


def lookup_base_rate(query: str, scope: str = "All", top_n: int = 8, include_fallback: bool = True):
    """
    Finds matching Base Rate entries for a destination query or dial code.
    Custom list takes priority; when include_fallback=True, missing destinations fall back to CC/CLI (MCM).
    Returns list of dicts: [{"destination", "rate", "source", "dial_code"}]
    """
    q_raw = str(query or "").strip()
    if not q_raw:
        return []
    q_norm = _norm_key(q_raw)
    q_digits = re.sub(r"\D", "", q_raw)
    sc_low = str(scope or "All").lower()

    custom = load_custom_base_rates()
    matches = []
    seen_norm = set()

    terms = [q_norm]
    if q_norm in _ALIASES:
        terms.append(_ALIASES[q_norm])
    elif q_norm.startswith("uk ") and "uk " in q_norm:
        terms.append(q_norm.replace("uk ", "united kingdom "))

    # 1. Search custom base rate store first
    for dest_lbl, rate_v in custom.items():
        dk = _norm_key(dest_lbl)
        if any(t and (t == dk or _word_in(t, dk) or _word_in(dk, t)) for t in terms):
            score = 0 if dk in terms else (1 if dk.startswith(q_norm) else 2)
            if "fix" in sc_low and "fix" in dk:
                score -= 0.5
            elif "mob" in sc_low and "mob" in dk:
                score -= 0.5
            matches.append((score, dest_lbl, {
                "destination": dest_lbl,
                "rate": rate_v,
                "source": "Custom Base",
                "dial_code": "-",
            }))
            seen_norm.add(dk)

    # Narrow custom matches when an exact destination name matched (e.g. 'Afghanistan' vs 'Afghanistan (AWCC)')
    exact_custom = [m for m in matches if m[0] <= 0 and _norm_key(m[1]) in terms]
    if exact_custom:
        matches = exact_custom
    elif "fix" in sc_low:
        fix_only = [m for m in matches if "fix" in _norm_key(m[1])]
        if fix_only:
            matches = fix_only
    elif "mob" in sc_low:
        mob_only = [m for m in matches if "mob" in _norm_key(m[1])]
        if mob_only:
            matches = mob_only

    # 2. Fall back to live CC (MCM) only when requested and NO custom base rate exists for this country
    if not matches and include_fallback:
        cc_rows = load_cc_mcm_fallback_rows()
        # Whole-word match first; word-prefix shorthand (e.g. 'kazak') only when nothing matched
        for word_test in (_word_in, _word_prefix_in):
            for row in cc_rows:
                dk = _norm_key(row["destination"])
                dc = str(row.get("dial_code", "")).strip()
                if dk in seen_norm:
                    continue
                is_hit = False
                score = 4
                if q_digits and dc and (dc == q_digits or dc.startswith(q_digits)):
                    is_hit = True
                    score = 2.5 if dc == q_digits else 3.5
                elif any(t and (t == dk or word_test(t, dk)) for t in terms):
                    is_hit = True
                    score = 2.5 if dk == q_norm else (3.0 if dk.startswith(q_norm) else 4.0)
                if is_hit:
                    if "fix" in sc_low and "fix" in dk:
                        score -= 0.3
                    elif "mob" in sc_low and "mob" in dk:
                        score -= 0.3
                    matches.append((score, row["destination"], row))
                    seen_norm.add(dk)
            if matches:
                break

    matches.sort(key=lambda x: (x[0], x[1]))
    return [m[2] for m in matches[:top_n]]


def get_all_base_rate_rows(include_cc_fallback: bool = True) -> list:
    """Returns clean sorted Country + Base Rate list (custom first, CC fallback only for missing countries)."""
    custom = load_custom_base_rates()
    out = []
    seen = set()
    for d in sorted(custom.keys(), key=str.lower):
        out.append({
            "Country": d,
            "Base Rate": custom[d],
        })
        seen.add(_norm_key(d))
    if include_cc_fallback:
        for row in load_cc_mcm_fallback_rows():
            dk = _norm_key(row["destination"])
            if dk not in seen:
                out.append({
                    "Country": row["destination"],
                    "Base Rate": row["rate"],
                })
                seen.add(dk)
    return out


def upsert_base_rate(destination: str, rate_val, user_or_role, updated_by: str = ""):
    """
    Strictly guarded: creates or updates a custom base rate ONLY if user is 'admin' or 'super_admin'.
    """
    if not can_edit_base_rates(user_or_role):
        raise PermissionError("Access denied: Only Admin or Super Admin can modify Base Rates.")

    clean_d = str(destination or "").strip()
    if not clean_d:
        raise ValueError("Destination name cannot be empty.")
    clean_r = _fmt_rate(rate_val)
    if not clean_r:
        raise ValueError("Please enter a valid positive numeric Base Rate (e.g. 0.015).")

    actor = updated_by or (user_or_role.get("username") if isinstance(user_or_role, dict) else "admin")
    with _LOCK:
        ensure_base_rates_file()
        try:
            with open(BASE_RATES_JSON, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            data = {"version": 1, "rates": dict(DEFAULT_CUSTOM_BASE_RATES)}

        rates = data.get("rates", {})
        # Match case-insensitively if destination already exists
        existing_key = next((k for k in rates if k.strip().lower() == clean_d.lower()), clean_d)
        rates[existing_key] = clean_r
        data["rates"] = rates
        data["version"] = int(data.get("version", 0)) + 1
        data["updated_at"] = _now_iso()
        data["updated_by"] = str(actor)
        bm._atomic_write_json(BASE_RATES_JSON, data)
        invalidate_base_rate_cache()
        return existing_key, clean_r


def delete_base_rate(destination: str, user_or_role):
    """
    Strictly guarded: removes a custom base rate override (so it falls back to CC MCM).
    """
    if not can_edit_base_rates(user_or_role):
        raise PermissionError("Access denied: Only Admin or Super Admin can delete Base Rates.")

    clean_d = str(destination or "").strip()
    with _LOCK:
        ensure_base_rates_file()
        with open(BASE_RATES_JSON, "r", encoding="utf-8") as f:
            data = json.load(f)
        rates = data.get("rates", {})
        target_k = next((k for k in rates if k.strip().lower() == clean_d.lower()), None)
        if not target_k:
            raise ValueError(f"Custom Base Rate '{clean_d}' not found.")
        del rates[target_k]
        data["rates"] = rates
        data["version"] = int(data.get("version", 0)) + 1
        data["updated_at"] = _now_iso()
        bm._atomic_write_json(BASE_RATES_JSON, data)
        invalidate_base_rate_cache()
        return target_k
