import os
import io
import json
import re
import hashlib
import tempfile
import threading
from datetime import datetime, timedelta, timezone
import pandas as pd
from collections import Counter
import logging

_log = logging.getLogger(__name__)

# Core file paths
APP_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATES_DIR = os.path.join(APP_DIR, "templates")
CC_RATES_EXCEL_PATH = os.path.join(TEMPLATES_DIR, "CC_Rates_Sheet_2026_02_01.xlsx")
CLI_RATES_EXCEL_PATH = os.path.join(TEMPLATES_DIR, "CLI_Rate_sheet_2026_02_01.xlsx")
MASTER_EXCEL_PATH = os.path.join(APP_DIR, "billing_master.xlsx")
TEMPLATE_EXCEL_PATH = os.path.join(TEMPLATES_DIR, "Country Billing.xlsx")
COUNTRY_BILLING_PATH = TEMPLATE_EXCEL_PATH
VENDOR_RATES_EXCEL_PATH = r"C:\vendor Rates\Country Billing.xlsx"
MASTER_JSON_PATH = os.path.join(APP_DIR, "billing_master.json")
BILLING_MASTER_JSON = MASTER_JSON_PATH
MASTER_DEST_JSON = os.path.join(TEMPLATES_DIR, "master_destinations.json")
MASTER_CODE_MAP_JSON = os.path.join(TEMPLATES_DIR, "master_code_map.json")
BASE_RATES_JSON = os.path.join(TEMPLATES_DIR, "base_rates.json")
MANIFEST_PATH = os.path.join(TEMPLATES_DIR, "templates_manifest.json")

# Official 6-sheet registry: key -> {file, label, group}
SHEET_REGISTRY = {
    "country_billing": {"file": "Country Billing.xlsx", "label": "Country Billing", "group": "vendor"},
    "qc_exception": {"file": "QC exception Vlookup.xlsx", "label": "QC Exception Vlookup", "group": "vendor"},
    "vendor_sample": {"file": "Vendor Sample sheet.xlsx", "label": "Vendor Sample", "group": "vendor"},
    "separate_codes": {"file": "Separate_codes_sample_ratesheet.xls", "label": "Separate Codes", "group": "vendor"},
    "cc_rates": {"file": "CC_Rates_Sheet_2026_02_01.xlsx", "label": "CC Rates", "group": "customer"},
    "cli_rates": {"file": "CLI_Rate_sheet_2026_02_01.xlsx", "label": "CLI Rates", "group": "customer"},
}

_LOCK = threading.RLock()
_SHA_CACHE = {}           # (path, mtime_ns, size) -> sha256
_MASTER_CACHE_SIG = None  # sha256 token of Country Billing.xlsx matching _MASTER_CACHE
_MASTER_CACHE = None
_BYTES_CACHE = {}         # path -> (sha256, bytes)
_EXTRA_CLEARERS = []      # external module cache clear callbacks
_RECONCILED_STAT_KEY = None  # (mtime_ns, size) tuple of sheets + derived JSONs for <0.1ms rerun guard


class BillingParseError(ValueError):
    """Raised when an uploaded Country Billing workbook fails strict rule parsing."""


def path_for(key):
    return os.path.join(TEMPLATES_DIR, SHEET_REGISTRY[key]["file"])


def file_signature(path):
    """Returns {mtime, size, sha256} for path; sha256 cached per (mtime_ns, size)."""
    try:
        st = os.stat(path)
    except OSError:
        return {"mtime": 0, "size": 0, "sha256": ""}
    ck = (path, st.st_mtime_ns, st.st_size)
    with _LOCK:
        sha = _SHA_CACHE.get(ck)
        if sha is None:
            h = hashlib.sha256()
            with open(path, "rb") as f:
                for chunk in iter(lambda: f.read(1 << 20), b""):
                    h.update(chunk)
            sha = h.hexdigest()
            for k in [k for k in _SHA_CACHE if k[0] == path]:
                _SHA_CACHE.pop(k, None)
            _SHA_CACHE[ck] = sha
    return {"mtime": st.st_mtime_ns, "size": st.st_size, "sha256": sha}


def sig_token(sig, n=12):
    return (sig.get("sha256") or "missing")[:n]


def live_fingerprints():
    return {k: file_signature(path_for(k)) for k in SHEET_REGISTRY}


def global_token():
    """Short token that changes whenever any official sheet or derived JSON changes."""
    parts = {k: v["sha256"] for k, v in live_fingerprints().items()}
    parts["_billing_json"] = file_signature(MASTER_JSON_PATH)["sha256"]
    parts["_dest_json"] = file_signature(MASTER_DEST_JSON)["sha256"]
    parts["_code_map_json"] = file_signature(MASTER_CODE_MAP_JSON)["sha256"]
    parts["_base_rates_json"] = file_signature(BASE_RATES_JSON)["sha256"]
    return hashlib.sha256(json.dumps(parts, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def _atomic_write_bytes(path, data: bytes):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=os.path.dirname(path), prefix=".tmp_")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(tmp, path)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise


def _atomic_write_json(path, obj):
    _atomic_write_bytes(path, json.dumps(obj, indent=2, ensure_ascii=False).encode("utf-8"))


def _read_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def _now_iso():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def register_cache_clearer(fn):
    if fn not in _EXTRA_CLEARERS:
        _EXTRA_CLEARERS.append(fn)


def clear_all_module_caches():
    """Clears all in-memory billing, file-bytes, SHA, and registered external caches."""
    global _MASTER_CACHE, _MASTER_CACHE_SIG, _cached_master_excel_bytes, _RECONCILED_STAT_KEY
    with _LOCK:
        _MASTER_CACHE = None
        _MASTER_CACHE_SIG = None
        _cached_master_excel_bytes = None
        _RECONCILED_STAT_KEY = None
        _BYTES_CACHE.clear()
        _SHA_CACHE.clear()
    for fn in list(_EXTRA_CLEARERS):
        try:
            fn()
        except Exception:
            pass


def invalidate_cache():
    clear_all_module_caches()


def _open_excel_safe(data: bytes, ext: str):
    """Opens .xlsx/.xls bytes cleanly using calamine/openpyxl/xlrd fallbacks."""
    buf = io.BytesIO(data)
    engines = ["calamine", "xlrd"] if ext == ".xls" else ["calamine", "openpyxl"]
    last_err = None
    for eng in engines:
        buf.seek(0)
        try:
            return pd.ExcelFile(buf, engine=eng)
        except Exception as e:
            last_err = e
    buf.seek(0)
    try:
        return pd.ExcelFile(buf)
    except Exception as e:
        raise ValueError(f"Workbook could not be opened: {e or last_err}")


def validate_sheet_bytes(data: bytes, filename: str, expected_filename: str):
    """Validates non-empty bytes, matching extension (.xlsx/.xls), magic bytes, and readable sheets."""
    if not data or len(data) < 64:
        raise ValueError("Uploaded file is empty or corrupted.")
    ext = os.path.splitext(filename or "")[1].lower()
    exp_ext = os.path.splitext(expected_filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        raise ValueError("Only .xlsx and .xls files are accepted.")
    if ext != exp_ext:
        raise ValueError(
            f"This slot requires a {exp_ext} file (got {ext}). "
            f"Please convert it so the format matches '{expected_filename}'."
        )
    is_zip = data[:4] == b"PK\x03\x04"
    is_ole = data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    if (ext == ".xlsx" and not is_zip) or (ext == ".xls" and not is_ole):
        raise ValueError(f"File content is not a valid {ext} workbook (extension/content mismatch).")
    xl = _open_excel_safe(data, ext)
    if not xl.sheet_names:
        raise ValueError("Workbook has no readable sheets.")
    return xl


def normalize_dest_key(text):
    if not text:
        return ""
    s = re.sub(r'[^a-z0-9]+', ' ', str(text).lower()).strip()
    return re.sub(r'\s+', ' ', s)


def clean_dial_code_str(code):
    if code is None:
        return ""
    if isinstance(code, int):
        return str(code) if code >= 0 else str(-code)
    s = str(code).strip()
    if not s or s in ("nan", "NaN", "None", "null"):
        return ""
    if "." in s:
        s = s.split(".", 1)[0].strip()
    if s.isdigit():
        return s
    return re.sub(r'[^\d]', '', s)


def _norm_hdr(cell):
    if cell is None or (isinstance(cell, float) and pd.isna(cell)):
        return ""
    return re.sub(r"\s+", " ", re.sub(r"[_\-/\.]+", " ", str(cell))).strip().lower()


_HDR_PAT = {
    "dial": re.compile(r"\b(dial ?codes?|dialing ?codes?|dial|country ?codes?|prefix(?:es)?|codes?)\b"),
    "dest": re.compile(r"\b(summary|destinations?|country|region|zone)\b"),
    "min": re.compile(r"\b(min|minimum|mc|initial)\b"),
    "inc": re.compile(r"\b(inc|incr|increment|ci|step|subsequent)\b"),
}


def _match_header_row(values):
    """Matches a header row with word boundaries so 'admin'/'since' never false-match."""
    found = {}
    for idx, v in enumerate(values):
        t = _norm_hdr(v)
        if not t:
            continue
        for field in ("dial", "dest", "min", "inc"):
            if field not in found and _HDR_PAT[field].search(t):
                if field == "dial" and _HDR_PAT["dest"].search(t):
                    continue
                found[field] = idx
                break
    return found if ("min" in found and "inc" in found and ("dial" in found or "dest" in found)) else {}


def _to_int_pulse(v):
    try:
        if v is None or pd.isna(v):
            return None
        x = float(str(v).strip())
        if x != x or x <= 0:
            return None
        return int(round(x)) if abs(x - round(x)) < 1e-6 else int(x)
    except (TypeError, ValueError):
        return None


def parse_billing_bytes(data: bytes, ext: str = ".xlsx"):
    """
    Scans every sheet and the top 25 rows with word-boundary header detection.
    Returns {sheet, header_row, code_rules, dest_rules, country_fallbacks, raw_list}.
    Raises BillingParseError if no valid rule is found.
    """
    xl = _open_excel_safe(data, ext)
    best = None
    for sheet in xl.sheet_names:
        try:
            df = xl.parse(sheet, header=None, dtype=object)
        except Exception:
            continue
        if df is None or len(df) == 0:
            continue
        for r in range(min(25, len(df))):
            cols = _match_header_row(list(df.iloc[r].values))
            if not cols:
                continue
            code_rules = {}
            dest_rules = {}
            c_counts = {}
            raw_list = []
            has_dial = "dial" in cols
            has_dest = "dest" in cols
            for i in range(r + 1, len(df)):
                row = df.iloc[i].values
                m = _to_int_pulse(row[cols["min"]])
                inc = _to_int_pulse(row[cols["inc"]])
                if m is None or inc is None:
                    continue
                c_clean = clean_dial_code_str(row[cols["dial"]]) if has_dial else ""
                d_val = row[cols["dest"]] if has_dest else None
                d_orig = "" if (d_val is None or pd.isna(d_val)) else str(d_val).strip()
                if d_orig.lower() in ("nan", "none", "null"):
                    d_orig = ""
                if not c_clean and not d_orig:
                    continue
                norm_k = normalize_dest_key(d_orig)
                if norm_k:
                    dest_rules[norm_k] = (m, inc)
                    first_w = norm_k.split()[0] if norm_k.split() else ""
                    if first_w:
                        c_counts.setdefault(first_w, []).append((m, inc))
                if c_clean:
                    code_rules[c_clean] = (m, inc, d_orig)
                raw_list.append({
                    "dial_code": c_clean,
                    "destination": d_orig,
                    "minimum": m,
                    "increment": inc,
                })
            if len(raw_list) > 0:
                cand = {
                    "sheet": sheet,
                    "header_row": r,
                    "code_rules": code_rules,
                    "dest_rules": dest_rules,
                    "country_fallbacks": {
                        c_w: Counter(p_list).most_common(1)[0][0]
                        for c_w, p_list in c_counts.items() if p_list
                    },
                    "raw_list": raw_list,
                }
                if best is None or len(raw_list) > len(best["raw_list"]):
                    best = cand
            break  # first matching header row in this sheet
    try:
        xl.close()
    except Exception:
        pass
    if best is None or (not best["code_rules"] and not best["dest_rules"]):
        raise BillingParseError(
            "No valid billing rules found. Need a header row (within top 25 rows) containing "
            "Dial Code / Summary and Minimum / Increment columns with at least 1 valid row (> 0)."
        )
    return best


def _build_master_payload(data: bytes, sig: dict, ext: str = ".xlsx"):
    parsed = parse_billing_bytes(data, ext=ext)
    code_rules = parsed["code_rules"]
    dest_rules = parsed["dest_rules"]
    countries = parsed["country_fallbacks"]
    raw_list = parsed["raw_list"]
    mem_obj = {
        "source_file": SHEET_REGISTRY["country_billing"]["file"],
        "source_sig": sig,
        "built_at": _now_iso(),
        "sheet": parsed["sheet"],
        "header_row": parsed["header_row"],
        "code_rules": code_rules,
        "primary_rules": code_rules,
        "secondary_rules": {},
        "primary_source": "country_billing",
        "dest_rules": dest_rules,
        "countries": countries,
        "raw_list": raw_list,
    }
    json_obj = {
        "source_file": SHEET_REGISTRY["country_billing"]["file"],
        "source_sig": sig,
        "built_at": mem_obj["built_at"],
        "sheet": parsed["sheet"],
        "header_row": parsed["header_row"],
        "primary_source": "country_billing",
        "code_rules": {k: [v[0], v[1], v[2]] for k, v in code_rules.items()},
        "dest_rules": {k: [v[0], v[1]] for k, v in dest_rules.items()},
        "countries": {k: [v[0], v[1]] for k, v in countries.items()},
        "raw_list": raw_list,
    }
    return mem_obj, json_obj, parsed


def rebuild_master_from_disk():
    """Force-rebuilds billing_master.json strictly from templates/Country Billing.xlsx."""
    global _MASTER_CACHE, _MASTER_CACHE_SIG
    cb_path = COUNTRY_BILLING_PATH if os.path.exists(COUNTRY_BILLING_PATH) else (
        MASTER_EXCEL_PATH if os.path.exists(MASTER_EXCEL_PATH) else VENDOR_RATES_EXCEL_PATH
    )
    if not cb_path or not os.path.exists(cb_path):
        return {
            "code_rules": {}, "primary_rules": {}, "secondary_rules": {},
            "primary_source": "country_billing", "dest_rules": {}, "countries": {}, "raw_list": []
        }
    with _LOCK:
        with open(cb_path, "rb") as f:
            data = f.read()
        sig = file_signature(cb_path)
        mem_obj, json_obj, _ = _build_master_payload(data, sig, ext=os.path.splitext(cb_path)[1].lower() or ".xlsx")
        _atomic_write_json(MASTER_JSON_PATH, json_obj)
        _MASTER_CACHE = mem_obj
        _MASTER_CACHE_SIG = sig["sha256"]
        return mem_obj


def rebuild_master_destinations_json():
    """Rebuilds templates/master_destinations.json and templates/master_code_map.json from CC & CLI sheets."""
    cc_path = path_for("cc_rates")
    cli_path = path_for("cli_rates")
    cc_sig = file_signature(cc_path)["sha256"]
    cli_sig = file_signature(cli_path)["sha256"]
    dests_set = set()
    details_map = {}
    code_map = {}
    for p_ref in (cc_path, cli_path):
        if not os.path.exists(p_ref):
            continue
        try:
            df_ref = pd.read_excel(
                p_ref,
                usecols=lambda c: str(c).strip().lower() in ["summary", "destination", "dial code", "dialcode", "code"],
                dtype=str,
            )
            sum_col = next((c for c in df_ref.columns if str(c).strip().lower() in ["summary", "destination"]), None)
            code_col = next((c for c in df_ref.columns if str(c).strip().lower() in ["dial code", "dialcode", "code"]), None)
            if sum_col is not None:
                for _, rr in df_ref.iterrows():
                    d_v = str(rr[sum_col]).strip()
                    if d_v and d_v.lower() not in ("nan", "none", ""):
                        dests_set.add(d_v)
                        if code_col is not None and pd.notna(rr[code_col]):
                            c_val = str(rr[code_col]).split(".")[0].strip()
                            if c_val and c_val.lower() not in ("nan", "none", ""):
                                details_map.setdefault(d_v, []).append(c_val)
                                code_map.setdefault(c_val, d_v)
        except Exception:
            _log.warning("Could not read destinations from %s", p_ref, exc_info=True)
    payload = {
        "cc_sig": cc_sig,
        "cli_sig": cli_sig,
        "built_at": _now_iso(),
        "destinations": sorted(dests_set),
        "details": details_map,
    }
    _atomic_write_json(MASTER_DEST_JSON, payload)
    _atomic_write_json(MASTER_CODE_MAP_JSON, code_map)
    return payload


def load_master_billing(force_reload=False, primary_source=None):
    """
    Loads master billing rules STRICTLY from templates/Country Billing.xlsx,
    verifying sha256 against billing_master.json so stale JSON is rebuilt automatically.
    """
    global _MASTER_CACHE, _MASTER_CACHE_SIG
    cb_path = COUNTRY_BILLING_PATH if os.path.exists(COUNTRY_BILLING_PATH) else (
        MASTER_EXCEL_PATH if os.path.exists(MASTER_EXCEL_PATH) else VENDOR_RATES_EXCEL_PATH
    )
    sig = file_signature(cb_path) if (cb_path and os.path.exists(cb_path)) else {"sha256": ""}
    token = sig["sha256"]

    with _LOCK:
        if not force_reload and _MASTER_CACHE is not None and _MASTER_CACHE_SIG == token:
            return _MASTER_CACHE

        if not force_reload and os.path.exists(MASTER_JSON_PATH):
            data = _read_json(MASTER_JSON_PATH)
            json_sha = (data or {}).get("source_sig", {}).get("sha256") if isinstance(data, dict) else None
            # Accept JSON only when disk file sha256 matches (or when no xlsx exists on disk)
            if data and ((not token and data.get("code_rules")) or (token and json_sha == token)):
                code_rules = {
                    str(k): (v[0], v[1], v[2] if len(v) > 2 else "")
                    for k, v in data.get("code_rules", {}).items()
                }
                _MASTER_CACHE = {
                    "code_rules": code_rules,
                    "primary_rules": code_rules,
                    "secondary_rules": {},
                    "primary_source": "country_billing",
                    "dest_rules": {k: (v[0], v[1]) for k, v in data.get("dest_rules", {}).items()},
                    "countries": {k: (v[0], v[1]) for k, v in data.get("countries", {}).items()},
                    "raw_list": data.get("raw_list", []),
                    "source_sig": data.get("source_sig", sig),
                }
                _MASTER_CACHE_SIG = token
                return _MASTER_CACHE

        try:
            return rebuild_master_from_disk()
        except Exception as e:
            return {
                "code_rules": {}, "primary_rules": {}, "secondary_rules": {},
                "primary_source": "country_billing", "dest_rules": {}, "countries": {},
                "raw_list": [], "error": str(e), "source_sig": sig,
            }


def _resolve_standard_billing_fast(c_clean, dest_str, data):
    """Core billing resolver operating directly on pre-loaded master billing dict."""
    prim_rules = data.get("primary_rules") or data["code_rules"]
    sec_rules = data.get("secondary_rules") or {}
    dest_rules = data["dest_rules"]
    countries = data["countries"]

    if c_clean:
        r = prim_rules.get(c_clean)
        if r is not None:
            return (r[0], r[1]), f"code_exact({c_clean})", (r[2] if len(r) > 2 else "")
        for l in range(len(c_clean) - 1, 0, -1):
            pref = c_clean[:l]
            r = prim_rules.get(pref)
            if r is not None:
                return (r[0], r[1]), f"code_lpm({pref})", (r[2] if len(r) > 2 else "")

        if sec_rules:
            r = sec_rules.get(c_clean)
            if r is not None:
                return (r[0], r[1]), f"sec_code_exact({c_clean})", (r[2] if len(r) > 2 else "")
            for l in range(len(c_clean) - 1, 0, -1):
                pref = c_clean[:l]
                r = sec_rules.get(pref)
                if r is not None:
                    return (r[0], r[1]), f"sec_code_lpm({pref})", (r[2] if len(r) > 2 else "")

    norm = normalize_dest_key(dest_str)
    if norm:
        r = dest_rules.get(norm)
        if r is not None:
            return (r[0], r[1]), "dest_exact", dest_str

    if norm and len(norm) >= 4:
        # Memoize dest_rules longest-prefix lookup inside data dict so 65k rows never scan all keys repeatedly
        norm_cache = data.get("_norm_prefix_cache")
        if norm_cache is None:
            norm_cache = {}
            data["_norm_prefix_cache"] = norm_cache
        hit = norm_cache.get(norm)
        if hit is not None:
            return hit if hit is not False else (None, "none", "")

        sorted_keys = data.get("_sorted_dest_keys")
        if sorted_keys is None:
            sorted_keys = sorted((k for k in dest_rules.keys() if len(k) >= 4), key=len, reverse=True)
            data["_sorted_dest_keys"] = sorted_keys

        best_k = next((k for k in sorted_keys if (k in norm or norm.startswith(k))), None)
        if best_k:
            r = dest_rules[best_k]
            res_hit = ((r[0], r[1]), f"dest_prefix({best_k})", best_k.title())
            if len(norm_cache) < 8192:
                norm_cache[norm] = res_hit
            return res_hit

        first_w = norm.split(" ", 1)[0]
        if len(first_w) >= 4 and first_w in countries:
            r = countries[first_w]
            res_hit = ((r[0], r[1]), f"country({first_w})", first_w.title())
            if len(norm_cache) < 8192:
                norm_cache[norm] = res_hit
            return res_hit

        if len(norm_cache) < 8192:
            norm_cache[norm] = False

    return None, "none", ""


def resolve_standard_billing(dial_code=None, dest_str=""):
    """
    Intelligently resolves standard (minimum, increment, canonical_dest) for any rate sheet row:
    1. Primary Master Exact Dial Code + LPM (whichever of CC Ratesheet or Country Billing was uploaded last)
    2. Secondary Master Exact Dial Code + LPM (only if Primary has zero prefix match)
    3. Exact normalized destination match
    4. Safe master destination prefix match (len >= 4)
    5. Safe country fallback (len >= 4)
    """
    data = load_master_billing()
    c_clean = clean_dial_code_str(dial_code)
    return _resolve_standard_billing_fast(c_clean, dest_str, data)

def learn_new_dial_codes(*args, **kwargs):
    """
    DISABLED: Vendor/customer audits must NEVER mutate billing_master.json or Country Billing.xlsx.
    Kept as a zero-return no-op for caller compatibility.
    """
    return 0

def audit_dataframe_billing(df_clean, include_missing=False):
    """
    Audits a standardized DataFrame against Kaif's master billing database.
    Matches primarily by Dial Code (with LPM), with fallback to Destination name.
    When include_missing=False (Vendor/Customer review), rows with NO billing/pulse
    provided (Minimum=None and Increment=None) are NOT flagged as fake mismatches.
    """
    if df_clean is None or len(df_clean) == 0:
        return False, [], {}, 0

    mismatches = []
    summary_map = {}
    new_candidates_to_learn = []

    dest_list = df_clean['Summary'].tolist() if 'Summary' in df_clean.columns else []
    code_list = df_clean['Dial Code'].tolist() if 'Dial Code' in df_clean.columns else []
    min_list = df_clean['Minimum'].tolist() if 'Minimum' in df_clean.columns else [None] * len(df_clean)
    inc_list = df_clean['Increment'].tolist() if 'Increment' in df_clean.columns else [None] * len(df_clean)

    data = load_master_billing()
    code_rules = data["code_rules"]
    _std_cache = {}

    for i in range(len(df_clean)):
        d_name = dest_list[i] if i < len(dest_list) else ""
        c_code = code_list[i] if i < len(code_list) else ""
        v_m = min_list[i] if i < len(min_list) else None
        v_inc = inc_list[i] if i < len(inc_list) else None

        c_clean = clean_dial_code_str(c_code)
        if pd.notna(v_m):
            v_m_s = str(v_m).strip()
            v_m_val = int(v_m_s) if v_m_s.isdigit() else v_m
        else:
            v_m_val = None
        if pd.notna(v_inc):
            v_i_s = str(v_inc).strip()
            v_i_val = int(v_i_s) if v_i_s.isdigit() else v_inc
        else:
            v_i_val = None

        if not include_missing and v_m_val is None and v_i_val is None:
            continue

        # Telecommunication custom deal exemption: Colombia, Philippines, Indonesia, Russia, China
        # Keep these destinations' billing exactly as in the uploaded file and never change it (they are mostly given 1/1).
        d_lower = str(d_name).lower()
        c_str = str(c_clean)
        is_protected = (
            'colombia' in d_lower or 'philippine' in d_lower or 'phili' in d_lower or
            'indonesia' in d_lower or 'russia' in d_lower or 'china' in d_lower or
            c_str.startswith(('57', '63', '62', '86')) or
            (c_str.startswith('7') and not c_str.startswith(('76', '77')))  # Russia (excluding Kazakhstan 76/77)
        )
        if is_protected:
            continue

        # Resolve expected standard billing (memoized per code + destination inside this pass, zero repeat load_master_billing)
        cache_k = (c_str, d_lower)
        res_std = _std_cache.get(cache_k)
        if res_std is None:
            res_std = _resolve_standard_billing_fast(c_clean, d_name, data)
            _std_cache[cache_k] = res_std
        if len(res_std) == 3:
            std_pulse, match_method, canonical_dest = res_std
        else:
            std_pulse, match_method = res_std[0], res_std[1]
            canonical_dest = ""

        # Check if dial code is completely unknown in master (NO exact match AND NO prefix match)
        if c_clean and std_pulse is None:
            # If not in master, queue for auto-learning if vendor provided valid pulse
            if v_m_val is not None and v_i_val is not None and v_m_val > 0 and v_i_val > 0 and d_name:
                new_candidates_to_learn.append({
                    "dial_code": c_clean,
                    "destination": str(d_name),
                    "minimum": v_m_val,
                    "increment": v_i_val
                })

        if std_pulse is not None:
            std_m, std_inc = std_pulse
            if (v_m_val != std_m) or (v_i_val != std_inc):
                v_pulse_str = f"{v_m_val}/{v_i_val}" if v_m_val is not None else "None"
                std_pulse_str = f"{std_m}/{std_inc}"
                mismatches.append({
                    "row_idx": i,
                    "destination": str(d_name),
                    "canonical_destination": str(canonical_dest) if canonical_dest else str(d_name),
                    "dial_code": str(c_code),
                    "vendor_min": v_m_val,
                    "vendor_inc": v_i_val,
                    "vendor_pulse": v_pulse_str,
                    "standard_min": std_m,
                    "standard_inc": std_inc,
                    "standard_pulse": std_pulse_str,
                    "match_method": match_method
                })
                key = (v_pulse_str, std_pulse_str)
                summary_map[key] = summary_map.get(key, 0) + 1

    # Auto-learn newly discovered dial codes
    learned_count = 0
    if new_candidates_to_learn:
        learned_count = learn_new_dial_codes(new_candidates_to_learn)

    return (len(mismatches) > 0), mismatches, summary_map, learned_count

def apply_standard_billing_to_dataframe(df_clean, mismatch_list=None, new_effective_date=None):
    """
    Applies master standard billing to all mismatched rows in df_clean in-place.
    Also updates Effective Date / Eff. Date / _dt_obj ONLY for modified rows if new_effective_date is provided.
    Returns the updated df_clean.
    """
    if df_clean is None or len(df_clean) == 0:
        return df_clean

    df_copy = df_clean.copy()
    if mismatch_list is None:
        _, mismatch_list, _, _ = audit_dataframe_billing(df_copy)

    if not mismatch_list:
        return df_copy

    # Parse new_effective_date once into date object + Vendor MM/DD/YYYY string + Customer string
    new_dt_obj = None
    new_eff_slash = None
    new_eff_raw_str = None
    if new_effective_date is not None and str(new_effective_date).strip():
        import datetime as _dt
        if isinstance(new_effective_date, _dt.datetime):
            new_dt_obj = new_effective_date.date()
        elif isinstance(new_effective_date, _dt.date):
            new_dt_obj = new_effective_date
        else:
            try:
                raw_s = str(new_effective_date).strip()
                if re.match(r'^\d{4}[-/]', raw_s):
                    parsed = pd.to_datetime(raw_s, dayfirst=False, errors='coerce')
                elif re.match(r'^\d{1,2}\.\d{1,2}\.\d{2,4}', raw_s):
                    parsed = pd.to_datetime(raw_s, dayfirst=True, errors='coerce')
                else:
                    p_df = pd.to_datetime(raw_s, format='mixed', dayfirst=True, errors='coerce')
                    p_us = pd.to_datetime(raw_s, format='mixed', dayfirst=False, errors='coerce')
                    ist_today = (_dt.datetime.utcnow() + _dt.timedelta(hours=5, minutes=30)).date()
                    if pd.notna(p_df) and pd.notna(p_us) and p_df.date() != p_us.date():
                        d_df = (p_df.date() - ist_today).days
                        d_us = (p_us.date() - ist_today).days
                        if (d_us >= 0) != (d_df >= 0):
                            parsed = p_us if d_us >= 0 else p_df
                        else:
                            parsed = p_us if abs(d_us) + 15 < abs(d_df) else p_df
                    else:
                        parsed = p_df if pd.notna(p_df) else p_us
                if pd.notna(parsed):
                    new_dt_obj = parsed.date()
            except Exception:
                new_dt_obj = None
        new_eff_slash = new_dt_obj.strftime('%m/%d/%Y') if new_dt_obj is not None else str(new_effective_date).strip()
        new_eff_raw_str = str(new_effective_date).strip()

    mins = df_copy['Minimum'].tolist() if 'Minimum' in df_copy.columns else [None] * len(df_copy)
    incs = df_copy['Increment'].tolist() if 'Increment' in df_copy.columns else [None] * len(df_copy)
    dates_cust = df_copy['Effective Date'].tolist() if 'Effective Date' in df_copy.columns else None
    dates_vend = df_copy['Eff. Date'].tolist() if 'Eff. Date' in df_copy.columns else None
    dt_objs = df_copy['_dt_obj'].tolist() if '_dt_obj' in df_copy.columns else None

    for item in mismatch_list:
        idx = item["row_idx"]
        dest_val = str(item.get("destination", "")).lower()
        code_val = str(item.get("dial_code", ""))
        is_protected = (
            any(k in dest_val for k in ['colombia', 'philippine', 'phili', 'indonesia', 'russia', 'china']) or
            code_val.startswith('57') or code_val.startswith('63') or code_val.startswith('62') or code_val.startswith('86') or
            (code_val.startswith('7') and not code_val.startswith('76') and not code_val.startswith('77'))
        )
        if is_protected:
            continue
        if idx < len(mins):
            mins[idx] = item["standard_min"]
            incs[idx] = item["standard_inc"]
            # New date only where the vendor's own billing was changed. Rows where the sheet had
            # no billing get the standard billing filled in but keep the vendor's date.
            vendor_had_billing = item.get("vendor_min") is not None or item.get("vendor_inc") is not None
            if new_effective_date is not None and vendor_had_billing:
                if dates_cust is not None and idx < len(dates_cust):
                    dates_cust[idx] = new_eff_raw_str
                if dates_vend is not None and idx < len(dates_vend):
                    dates_vend[idx] = new_eff_slash
                if dt_objs is not None and idx < len(dt_objs) and new_dt_obj is not None:
                    dt_objs[idx] = new_dt_obj

    df_copy['Minimum'] = mins
    df_copy['Increment'] = incs
    if new_effective_date is not None:
        if dates_cust is not None:
            df_copy['Effective Date'] = dates_cust
        if dates_vend is not None:
            df_copy['Eff. Date'] = dates_vend
        if dt_objs is not None:
            df_copy['_dt_obj'] = dt_objs
    return df_copy

_cached_master_excel_bytes = None


def get_master_excel_bytes():
    """
    Returns exact binary content of templates/Country Billing.xlsx keyed by live disk sha256.
    Automatically reloads if the file changed on disk (no stale cache).
    """
    global _cached_master_excel_bytes
    for p in (COUNTRY_BILLING_PATH, MASTER_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH):
        if os.path.exists(p):
            sig = file_signature(p)
            token = sig["sha256"]
            with _LOCK:
                hit = _BYTES_CACHE.get(p)
                if hit and hit[0] == token:
                    return hit[1]
                try:
                    with open(p, "rb") as f:
                        content = f.read()
                    if content and len(content) > 64:
                        _BYTES_CACHE[p] = (token, content)
                        _cached_master_excel_bytes = content
                        return content
                except Exception:
                    pass

    try:
        data = load_master_billing()
        raw_list = data.get("raw_list", [])
        if raw_list:
            df = pd.DataFrame(raw_list).rename(
                columns={"dial_code": "Dial Code", "destination": "Summary", "minimum": "Minimum", "increment": "Increment"}
            )
            cols = [c for c in ["Dial Code", "Summary", "Minimum", "Increment"] if c in df.columns]
            df = df[cols]
            buf = io.BytesIO()
            df.to_excel(buf, index=False, engine="openpyxl")
            return buf.getvalue()
    except Exception:
        _log.warning("Could not build master billing Excel from JSON", exc_info=True)
    return b""


def _write_exact_rules_sheet_and_rebuild(raw_list):
    """Shared atomic writer for manual single-rule add/edit/delete operations."""
    df_new = pd.DataFrame(raw_list)[["dial_code", "destination", "minimum", "increment"]]
    df_new.columns = ["Dial Code", "Summary", "Minimum", "Increment"]
    buf = io.BytesIO()
    df_new.to_excel(buf, index=False, engine="openpyxl")
    _atomic_write_bytes(COUNTRY_BILLING_PATH, buf.getvalue())
    rebuild_master_from_disk()
    bump_manifest("country_billing", "admin")
    clear_all_module_caches()


def update_or_add_master_rule(dial_code, destination, minimum, increment):
    """Updates or adds a single rule by Dial Code or Destination."""
    d_clean = str(destination).strip()
    c_clean = clean_dial_code_str(dial_code)
    try:
        m = int(minimum)
        inc = int(increment)
    except Exception:
        return False, "Minimum and Increment must be positive integers."

    if not d_clean and not c_clean:
        return False, "Dial Code or Destination cannot be empty."

    data = load_master_billing()
    raw_list = list(data["raw_list"])
    found = False
    for r in raw_list:
        if c_clean and clean_dial_code_str(r.get("dial_code")) == c_clean:
            r["minimum"] = m
            r["increment"] = inc
            if d_clean:
                r["destination"] = d_clean
            found = True
            break
        elif not c_clean and normalize_dest_key(r.get("destination")) == normalize_dest_key(d_clean):
            r["minimum"] = m
            r["increment"] = inc
            found = True
            break

    if not found:
        raw_list.append({"dial_code": c_clean, "destination": d_clean, "minimum": m, "increment": inc})

    _write_exact_rules_sheet_and_rebuild(raw_list)
    return True, f"Rule for '{c_clean or d_clean}' updated to {m}/{inc} successfully."


def delete_master_rule(dial_code_or_dest):
    """Deletes a rule from master billing by dial code or destination."""
    q = str(dial_code_or_dest).strip()
    q_digits = clean_dial_code_str(q)
    q_norm = normalize_dest_key(q)

    data = load_master_billing()
    raw_list = [
        r for r in data["raw_list"]
        if (q_digits and clean_dial_code_str(r.get("dial_code")) != q_digits)
        or (not q_digits and normalize_dest_key(r.get("destination")) != q_norm)
    ]
    _write_exact_rules_sheet_and_rebuild(raw_list)
    return True, f"Rule for '{dial_code_or_dest}' deleted."


def _coerce_bytes(data_or_file):
    if isinstance(data_or_file, (bytes, bytearray)):
        return bytes(data_or_file)
    if hasattr(data_or_file, "getvalue"):
        return data_or_file.getvalue()
    if hasattr(data_or_file, "read"):
        if hasattr(data_or_file, "seek"):
            data_or_file.seek(0)
        return data_or_file.read()
    raise ValueError("Unsupported file input type.")


def save_new_master_excel(file_content, filename: str = "Country Billing.xlsx", updated_by: str = "system"):
    """
    Validates uploaded Country Billing workbook, scans top 25 rows of every sheet for
    valid billing rules, writes EXACT uploaded bytes atomically, rebuilds billing_master.json,
    and bumps templates_manifest.json (rolling back cleanly on error).
    Returns info dict {rules_count, sheet, header_row}.
    """
    uploaded_bytes = _coerce_bytes(file_content)
    expected = SHEET_REGISTRY["country_billing"]["file"]
    validate_sheet_bytes(uploaded_bytes, filename, expected)
    ext = os.path.splitext(filename or expected)[1].lower() or ".xlsx"
    parsed = parse_billing_bytes(uploaded_bytes, ext=ext)

    with _LOCK:
        prev = None
        if os.path.exists(COUNTRY_BILLING_PATH):
            with open(COUNTRY_BILLING_PATH, "rb") as f:
                prev = f.read()
        try:
            _atomic_write_bytes(COUNTRY_BILLING_PATH, uploaded_bytes)
            rebuild_master_from_disk()
            bump_manifest("country_billing", updated_by, filename=filename)
        except Exception:
            if prev is not None:
                _atomic_write_bytes(COUNTRY_BILLING_PATH, prev)
                try:
                    rebuild_master_from_disk()
                except Exception:
                    pass
            raise
        clear_all_module_caches()

    return {
        "rules_count": len(parsed["raw_list"]),
        "sheet": parsed["sheet"],
        "header_row": parsed["header_row"] + 1,
    }


def read_manifest():
    return _read_json(MANIFEST_PATH, {}) or {}


def bump_manifest(changed_key, updated_by, filename=None):
    with _LOCK:
        old = read_manifest()
        events = (old.get("events") or [])[-19:]
        ev = {
            "key": changed_key,
            "label": SHEET_REGISTRY.get(changed_key, {}).get("label", changed_key),
            "by": updated_by,
            "at": _now_iso(),
        }
        if filename:
            ev["filename"] = os.path.basename(str(filename).replace("\\", "/"))
        events.append(ev)
        manifest = {
            "version": int(old.get("version", 0)) + 1,
            "updated_at": ev["at"],
            "updated_by": updated_by,
            "last_changed": changed_key,
            "last_changed_label": ev["label"],
            "files": live_fingerprints(),
            "events": events,
        }
        _atomic_write_json(MANIFEST_PATH, manifest)
        return manifest


_IST = timezone(timedelta(hours=5, minutes=30))


def last_update_text(key, manifest=None):
    """
    One line for an official sheet's card, from its newest manifest event, e.g.
    'Last updated: CC_Rates_Sheet_2026_12_08.xlsx · by kaif · 08-Dec-2026 04:21 PM IST'.
    Returns '' when the sheet has no recorded event.
    """
    man = manifest if manifest is not None else read_manifest()
    ev = next((e for e in reversed(man.get("events") or []) if isinstance(e, dict) and e.get("key") == key), None)
    if not ev:
        return ""
    when = ""
    try:
        dt = datetime.fromisoformat(str(ev.get("at", "")).replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        when = dt.astimezone(_IST).strftime("%d-%b-%Y %I:%M %p IST")
    except Exception:
        pass
    by = str(ev.get("by") or "").strip()
    if not by or by.lower().startswith("system"):
        parts = ["Synced from GitHub"]
    else:
        parts = ([str(ev["filename"])] if ev.get("filename") else []) + [f"by {by}"]
    if when:
        parts.append(when)
    return "Last updated: " + " · ".join(parts)


def display_filename(key, manifest=None):
    """
    Name to SHOW for an official sheet: the original file name of its newest upload (from the
    manifest), else the fixed system name. Display only: the file on disk keeps its fixed name.
    """
    fixed = SHEET_REGISTRY[key]["file"]
    man = manifest if manifest is not None else read_manifest()
    for ev in reversed(man.get("events") or []):
        if isinstance(ev, dict) and ev.get("key") == key and ev.get("filename"):
            name = os.path.basename(str(ev["filename"]).replace("\\", "/")).strip()
            if name and os.path.splitext(name)[1].lower() == os.path.splitext(fixed)[1].lower():
                return name
            break
    return fixed


def _current_reconcile_stat_key():
    """Fast stat-only fingerprint across official sheets & derived JSONs to skip heavy JSON parsing on unchanged reruns."""
    paths = [path_for(k) for k in SHEET_REGISTRY] + [
        MASTER_JSON_PATH, MASTER_DEST_JSON, MASTER_CODE_MAP_JSON, MANIFEST_PATH
    ]
    out = []
    for p in paths:
        try:
            st = os.stat(p)
            out.append((p, st.st_mtime_ns, st.st_size))
        except OSError:
            out.append((p, 0, 0))
    return tuple(out)


def reconcile_if_needed():
    """
    Lightweight per-rerun check: if any template file changed on disk outside the app
    (e.g., GitHub deploy or manual edit), rebuilds derived JSONs and bumps manifest.
    """
    global _RECONCILED_STAT_KEY
    with _LOCK:
        stat_key = _current_reconcile_stat_key()
        if (
            _RECONCILED_STAT_KEY == stat_key
            and os.path.exists(MASTER_JSON_PATH)
            and os.path.exists(MASTER_DEST_JSON)
            and os.path.exists(MASTER_CODE_MAP_JSON)
        ):
            return False

        live = live_fingerprints()
        changed = False
        changed_key = None

        master = _read_json(MASTER_JSON_PATH)
        cb_sha = live["country_billing"]["sha256"]
        if cb_sha and ((not master) or (master.get("source_sig") or {}).get("sha256") != cb_sha):
            try:
                rebuild_master_from_disk()
                changed = True
                changed_key = "country_billing"
            except Exception:
                _log.warning("Could not rebuild master billing from disk", exc_info=True)

        dest_data = _read_json(MASTER_DEST_JSON)
        cc_sha = live["cc_rates"]["sha256"]
        cli_sha = live["cli_rates"]["sha256"]
        if (cc_sha or cli_sha) and (
            not isinstance(dest_data, dict)
            or dest_data.get("cc_sig") != cc_sha
            or dest_data.get("cli_sig") != cli_sha
            or "destinations" not in dest_data
            or not os.path.exists(MASTER_CODE_MAP_JSON)
        ):
            try:
                rebuild_master_destinations_json()
                changed = True
                changed_key = changed_key or "cc_rates"
            except Exception:
                _log.warning("Could not rebuild master destinations JSON", exc_info=True)

        man = read_manifest()
        recorded = {k: (v or {}).get("sha256") for k, v in (man.get("files") or {}).items()}
        diff = [k for k, v in live.items() if recorded.get(k) != v["sha256"]]
        if diff:
            bump_manifest(diff[0], "system (disk sync)")
            changed = True
        elif changed and changed_key:
            bump_manifest(changed_key, "system (derived rebuild)")

        if changed:
            clear_all_module_caches()
        _RECONCILED_STAT_KEY = _current_reconcile_stat_key()
        return changed


def install_official_sheet(key, data: bytes, filename: str, updated_by: str):
    """
    Strict backend sheet replacement for ANY of the 6 official sheets.
    Preserves exact uploaded bytes, rebuilds derived JSONs atomically, bumps manifest,
    and returns {info, paths}.
    """
    if key not in SHEET_REGISTRY:
        raise ValueError(f"Unknown sheet key: {key}")

    if key == "country_billing":
        info = save_new_master_excel(data, filename=filename, updated_by=updated_by)
        paths = [COUNTRY_BILLING_PATH, MASTER_JSON_PATH, MANIFEST_PATH]
        return {"info": info, "paths": paths}

    expected = SHEET_REGISTRY[key]["file"]
    validate_sheet_bytes(data, filename, expected)
    target_path = path_for(key)
    changed_paths = [target_path, MANIFEST_PATH]

    with _LOCK:
        prev = open(target_path, "rb").read() if os.path.exists(target_path) else None
        try:
            _atomic_write_bytes(target_path, data)
            if key in ("cc_rates", "cli_rates"):
                dest_payload = rebuild_master_destinations_json()
                changed_paths.extend([MASTER_DEST_JSON, MASTER_CODE_MAP_JSON])
                info = {"destinations_count": len(dest_payload.get("destinations", []))}
            else:
                info = {}
            bump_manifest(key, updated_by, filename=filename)
        except Exception:
            if prev is not None:
                _atomic_write_bytes(target_path, prev)
            raise
        clear_all_module_caches()

    return {"info": info, "paths": changed_paths}
