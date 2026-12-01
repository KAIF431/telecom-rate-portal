import os
import io
import json
import re
import threading
import pandas as pd
from collections import Counter

# Core file paths
APP_DIR = os.path.dirname(__file__)
CC_RATES_EXCEL_PATH = os.path.join(APP_DIR, "templates", "CC_Rates_Sheet_2026_02_01.xlsx")
MASTER_EXCEL_PATH = os.path.join(APP_DIR, "billing_master.xlsx")
TEMPLATE_EXCEL_PATH = os.path.join(APP_DIR, "templates", "Country Billing.xlsx")
VENDOR_RATES_EXCEL_PATH = r"C:\vendor Rates\Country Billing.xlsx"
MASTER_JSON_PATH = os.path.join(APP_DIR, "billing_master.json")

_MASTER_CACHE = None

def normalize_dest_key(text):
    if not text:
        return ""
    s = re.sub(r'[^a-z0-9]+', ' ', str(text).lower()).strip()
    return re.sub(r'\s+', ' ', s)

def clean_dial_code_str(code):
    if code is None or pd.isna(code):
        return ""
    s = str(code).split('.')[0].strip()
    return re.sub(r'[^\d]', '', s)

def _read_code_rules_from_excel(excel_path):
    """Helper to parse Dial Code, Summary, Minimum, Increment from any billing/rates Excel sheet."""
    rules = {}
    d_rules = {}
    c_counts = {}
    r_list = []
    if not excel_path or not os.path.exists(excel_path):
        return rules, d_rules, c_counts, r_list
    try:
        df = pd.read_excel(excel_path)
        if df is None or len(df) == 0:
            return rules, d_rules, c_counts, r_list
        cols_lower = [str(c).lower().strip() for c in df.columns]
        code_col = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['dial code', 'dialcode', 'prefix', 'code'])), None)
        dest_col = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['summary', 'destination', 'country', 'region'])), None)
        min_col = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['minimum', 'min', 'initial'])), None)
        inc_col = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['increment', 'inc', 'step', 'subsequent'])), None)

        has_dial_code = code_col is not None
        if dest_col is None:
            dest_col = df.columns[1] if has_dial_code and len(df.columns) > 1 else df.columns[0]
        if min_col is None:
            min_col = df.columns[2] if has_dial_code and len(df.columns) > 2 else (df.columns[1] if len(df.columns) > 1 else None)
        if inc_col is None:
            inc_col = df.columns[3] if has_dial_code and len(df.columns) > 3 else (df.columns[2] if len(df.columns) > 2 else None)

        for _, r in df.iterrows():
            d_orig = str(r[dest_col]).strip() if dest_col is not None and pd.notna(r[dest_col]) else ""
            if not d_orig or d_orig.lower() in ['nan', 'none', 'null', '']:
                continue
            try:
                m = int(float(r[min_col])) if min_col is not None and pd.notna(r[min_col]) else 1
                inc = int(float(r[inc_col])) if inc_col is not None and pd.notna(r[inc_col]) else 1
                c_clean = clean_dial_code_str(r[code_col]) if code_col is not None else ""
                norm_k = normalize_dest_key(d_orig)
                if norm_k:
                    d_rules[norm_k] = (m, inc)
                if c_clean:
                    rules[c_clean] = (m, inc, d_orig)
                r_list.append({"dial_code": c_clean, "destination": d_orig, "minimum": m, "increment": inc})
                first_w = norm_k.split()[0] if norm_k.split() else ""
                if first_w:
                    c_counts.setdefault(first_w, []).append((m, inc))
            except Exception:
                pass
    except Exception as e:
        print(f"Error loading billing Excel ({excel_path}):", e)
    return rules, d_rules, c_counts, r_list

def load_master_billing(force_reload=False, primary_source=None):
    """
    Loads master billing rules from fast JSON cache or Excel files with automatic caching.
    Supports dual-tier priority: CC Ratesheet ("cc", default) or Country Billing ("cb").
    """
    global _MASTER_CACHE
    if _MASTER_CACHE is not None and not force_reload:
        return _MASTER_CACHE

    # Check persisted priority preference if caller did not explicitly specify
    if primary_source is None and os.path.exists(MASTER_JSON_PATH):
        try:
            with open(MASTER_JSON_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if not force_reload:
                    code_rules = {str(k): (v[0], v[1], v[2] if len(v) > 2 else "") for k, v in data.get("code_rules", {}).items()}
                    prim_rules = {str(k): (v[0], v[1], v[2] if len(v) > 2 else "") for k, v in data.get("primary_rules", {}).items()}
                    sec_rules = {str(k): (v[0], v[1], v[2] if len(v) > 2 else "") for k, v in data.get("secondary_rules", {}).items()}
                    if not prim_rules:
                        prim_rules = code_rules
                    _MASTER_CACHE = {
                        "code_rules": code_rules,
                        "primary_rules": prim_rules,
                        "secondary_rules": sec_rules,
                        "primary_source": data.get("primary_source", "cc"),
                        "dest_rules": {k: (v[0], v[1]) for k, v in data.get("dest_rules", {}).items()},
                        "countries": {k: (v[0], v[1]) for k, v in data.get("countries", {}).items()},
                        "raw_list": data.get("raw_list", [])
                    }
                    return _MASTER_CACHE
                else:
                    primary_source = data.get("primary_source", "cc")
        except Exception:
            pass

    if primary_source not in ("cc", "cb"):
        primary_source = "cc"

    # 2. Load CC Ratesheet and Country Billing independently
    cc_rules, cc_dest, cc_cnt, cc_raw = _read_code_rules_from_excel(CC_RATES_EXCEL_PATH)
    cb_path = next((p for p in [TEMPLATE_EXCEL_PATH, MASTER_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH] if os.path.exists(p)), None)
    cb_rules, cb_dest, cb_cnt, cb_raw = _read_code_rules_from_excel(cb_path)

    cb_is_primary = bool(primary_source == "cb" and cb_rules) or (not cc_rules and bool(cb_rules))

    if cb_is_primary:
        primary_rules, secondary_rules = cb_rules, cc_rules
        prim_dest, sec_dest = cb_dest, cc_dest
        prim_raw, sec_raw = cb_raw, cc_raw
        eff_source = "cb"
    else:
        primary_rules, secondary_rules = cc_rules, cb_rules
        prim_dest, sec_dest = cc_dest, cb_dest
        prim_raw, sec_raw = cc_raw, cb_raw
        eff_source = "cc"

    code_rules = dict(secondary_rules)
    code_rules.update(primary_rules)

    dest_rules = dict(sec_dest)
    dest_rules.update(prim_dest)

    seen_codes = {r["dial_code"] for r in prim_raw if r.get("dial_code")}
    raw_list = list(prim_raw) + [r for r in sec_raw if not r.get("dial_code") or r["dial_code"] not in seen_codes]

    country_counts = {}
    for src_cnt in ((cb_cnt, cc_cnt) if not cb_is_primary else (cc_cnt, cb_cnt)):
        for k_w, lst in src_cnt.items():
            country_counts.setdefault(k_w, []).extend(lst)

    country_fallbacks = {}
    for c_w, p_list in country_counts.items():
        if p_list:
            country_fallbacks[c_w] = Counter(p_list).most_common(1)[0][0]

    _MASTER_CACHE = {
        "code_rules": code_rules,
        "primary_rules": primary_rules,
        "secondary_rules": secondary_rules,
        "primary_source": eff_source,
        "dest_rules": dest_rules,
        "countries": country_fallbacks,
        "raw_list": raw_list
    }

    # Save fast JSON cache
    try:
        with open(MASTER_JSON_PATH, "w", encoding="utf-8") as f:
            json.dump({
                "primary_source": eff_source,
                "code_rules": {k: [v[0], v[1], v[2]] for k, v in code_rules.items()},
                "primary_rules": {k: [v[0], v[1], v[2]] for k, v in primary_rules.items()},
                "secondary_rules": {k: [v[0], v[1], v[2]] for k, v in secondary_rules.items()},
                "dest_rules": {k: [v[0], v[1]] for k, v in dest_rules.items()},
                "countries": {k: [v[0], v[1]] for k, v in country_fallbacks.items()},
                "raw_list": raw_list
            }, f, indent=2)
    except Exception:
        pass

    return _MASTER_CACHE

def invalidate_cache():
    global _MASTER_CACHE, _cached_master_excel_bytes
    _MASTER_CACHE = None
    _cached_master_excel_bytes = None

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
    prim_rules = data.get("primary_rules") or data["code_rules"]
    sec_rules = data.get("secondary_rules") or {}
    dest_rules = data["dest_rules"]
    countries = data["countries"]

    c_clean = clean_dial_code_str(dial_code)

    # 1. Primary Exact Dial Code Match & Primary LPM
    if c_clean:
        if c_clean in prim_rules:
            r = prim_rules[c_clean]
            return (r[0], r[1]), f"code_exact({c_clean})", (r[2] if len(r) > 2 else "")
        for l in range(len(c_clean) - 1, 0, -1):
            pref = c_clean[:l]
            if pref in prim_rules:
                r = prim_rules[pref]
                return (r[0], r[1]), f"code_lpm({pref})", (r[2] if len(r) > 2 else "")

        # 2. Secondary Exact Dial Code Match & Secondary LPM (only if Primary had NO match)
        if c_clean in sec_rules:
            r = sec_rules[c_clean]
            return (r[0], r[1]), f"sec_code_exact({c_clean})", (r[2] if len(r) > 2 else "")
        for l in range(len(c_clean) - 1, 0, -1):
            pref = c_clean[:l]
            if pref in sec_rules:
                r = sec_rules[pref]
                return (r[0], r[1]), f"sec_code_lpm({pref})", (r[2] if len(r) > 2 else "")

    # STRICT CODE-FIRST: If dial code was provided but not found, only then try destination
    norm = normalize_dest_key(dest_str)

    # 3. Exact Destination Match
    if norm and norm in dest_rules:
        r = dest_rules[norm]
        return (r[0], r[1]), "dest_exact", dest_str

    # 4. Longest master key matching prefix or contained in destination
    # GUARDED: Require len >= 4 to prevent 2-3 letter abbreviations like 'sk' from matching 'slovakia' or 'minsk'
    if norm and len(norm) >= 4:
        best_k = None
        best_len = 0
        for k in dest_rules.keys():
            if len(k) >= 4 and (k in norm or norm.startswith(k)):
                if len(k) > best_len:
                    best_len = len(k)
                    best_k = k

        if best_k:
            r = dest_rules[best_k]
            return (r[0], r[1]), f"dest_prefix({best_k})", best_k.title()

        # 5. Country fallback (GUARDED: len >= 4)
        first_w = norm.split()[0] if norm.split() else ""
        if len(first_w) >= 4 and first_w in countries:
            r = countries[first_w]
            return (r[0], r[1]), f"country({first_w})", first_w.title()

    return None, "none", ""

def learn_new_dial_codes(new_entries):
    """
    Auto-learning engine:
    Permanently learns and registers newly discovered dial codes into the Master Billing Database.
    Syncs across memory cache, JSON cache, and Excel files.
    """
    if not new_entries:
        return 0

    data = load_master_billing()
    code_rules = data["code_rules"]
    dest_rules = data["dest_rules"]
    raw_list = data["raw_list"]

    new_added = 0
    new_rows_for_df = []

    for item in new_entries:
        c_code = clean_dial_code_str(item.get("dial_code"))
        d_name = str(item.get("destination", "")).strip()
        v_m = item.get("minimum")
        v_i = item.get("increment")

        if not c_code or not d_name or v_m is None or v_i is None:
            continue
        try:
            m = int(v_m)
            inc = int(v_i)
            if m <= 0 or inc <= 0:
                continue
        except Exception:
            continue

        if c_code not in code_rules:
            code_rules[c_code] = (m, inc, d_name)
            norm_k = normalize_dest_key(d_name)
            if norm_k and norm_k not in dest_rules:
                dest_rules[norm_k] = (m, inc)

            raw_list.append({
                "dial_code": c_code,
                "destination": d_name,
                "minimum": m,
                "increment": inc
            })
            new_rows_for_df.append({
                "Dial Code": int(c_code) if c_code.isdigit() else c_code,
                "Summary": d_name,
                "Minimum": m,
                "Increment": inc
            })
            new_added += 1

    if new_added > 0:
        # Update JSON cache
        try:
            with open(MASTER_JSON_PATH, "w", encoding="utf-8") as f:
                json.dump({
                    "code_rules": {k: [v[0], v[1], v[2]] for k, v in code_rules.items()},
                    "dest_rules": {k: [v[0], v[1]] for k, v in dest_rules.items()},
                    "countries": {k: [v[0], v[1]] for k, v in data["countries"].items()},
                    "raw_list": raw_list
                }, f, indent=2)
        except Exception as e:
            print("Error writing updated master JSON:", e)

        # Append to Excel files in background thread so web UI remains instant (< 0.5s)
        def _bg_excel_sync(rows):
            try:
                df_append = pd.DataFrame(rows)
                for path in [MASTER_EXCEL_PATH, TEMPLATE_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH]:
                    try:
                        if os.path.exists(path):
                            df_ex = pd.read_excel(path)
                            df_comb = pd.concat([df_ex, df_append], ignore_index=True).drop_duplicates(subset=['Dial Code'], keep='first')
                            df_comb.to_excel(path, index=False)
                        else:
                            os.makedirs(os.path.dirname(path), exist_ok=True)
                            df_append.to_excel(path, index=False)
                    except Exception:
                        pass
            except Exception as e:
                print("Error in background Excel sync:", e)

        threading.Thread(target=_bg_excel_sync, args=(new_rows_for_df,), daemon=True).start()

    return new_added

def audit_dataframe_billing(df_clean):
    """
    Audits a standardized DataFrame against Kaif's master billing database.
    Matches primarily by Dial Code (with LPM), with fallback to Destination name.
    Automatically discovers and learns brand-new dial codes into the Master Database!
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

    for i in range(len(df_clean)):
        d_name = dest_list[i] if i < len(dest_list) else ""
        c_code = code_list[i] if i < len(code_list) else ""
        v_m = min_list[i] if i < len(min_list) else None
        v_inc = inc_list[i] if i < len(inc_list) else None

        c_clean = clean_dial_code_str(c_code)
        v_m_val = int(v_m) if pd.notna(v_m) and str(v_m).isdigit() else (None if pd.isna(v_m) else v_m)
        v_i_val = int(v_inc) if pd.notna(v_inc) and str(v_inc).isdigit() else (None if pd.isna(v_inc) else v_inc)

        # Telecommunication custom deal exemption: Colombia, Philippines, Indonesia, Russia, China
        # "inn destinations ki billing agar jis file me jaise hi waise hi rehne dena hai in me changes nahi karna hai kyuki mostly inko hi 1/1 dete hai"
        d_lower = str(d_name).lower()
        c_str = str(c_clean)
        is_protected = (
            any(k in d_lower for k in ['colombia', 'philippine', 'phili', 'indonesia', 'russia', 'china']) or
            c_str.startswith('57') or  # Colombia
            c_str.startswith('63') or  # Philippines
            c_str.startswith('62') or  # Indonesia
            c_str.startswith('86') or  # China
            (c_str.startswith('7') and not c_str.startswith('76') and not c_str.startswith('77'))  # Russia (excluding Kazakhstan 76/77)
        )
        if is_protected:
            continue

        # Resolve expected standard billing (Strict Code-First LPM, then safe Destination)
        res_std = resolve_standard_billing(c_code, d_name)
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
                parsed = pd.to_datetime(str(new_effective_date).strip(), errors='coerce')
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
            if new_effective_date is not None:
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
    Returns live binary content of the Master Country Billing Excel sheet.
    Can be downloaded by any user or administrator.
    If on-disk files are not found, dynamically generates the Excel sheet from master rules in memory.
    Caches the binary in memory for instant (<0.01s) download on subsequent clicks.
    """
    global _cached_master_excel_bytes
    if _cached_master_excel_bytes and len(_cached_master_excel_bytes) > 1000:
        return _cached_master_excel_bytes

    for p in [TEMPLATE_EXCEL_PATH, MASTER_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH]:
        if os.path.exists(p):
            try:
                with open(p, "rb") as f:
                    content = f.read()
                    if content and len(content) > 1000:
                        _cached_master_excel_bytes = content
                        return content
            except Exception:
                pass
    
    # In-memory generation fallback from JSON rules
    try:
        data = load_master_billing()
        raw_list = data.get("raw_list", [])
        if raw_list:
            df = pd.DataFrame(raw_list)
            df = df.rename(columns={"dial_code": "Dial Code", "destination": "Summary", "minimum": "Minimum", "increment": "Increment"})
            cols = ["Dial Code", "Summary", "Minimum", "Increment"]
            df = df[[c for c in cols if c in df.columns]]
            buf = io.BytesIO()
            df.to_excel(buf, index=False, engine="openpyxl")
            _cached_master_excel_bytes = buf.getvalue()
            return _cached_master_excel_bytes
    except Exception:
        pass
    return b""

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
    raw_list = data["raw_list"]
    code_rules = data["code_rules"]
    dest_rules = data["dest_rules"]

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
        raw_list.append({
            "dial_code": c_clean,
            "destination": d_clean,
            "minimum": m,
            "increment": inc
        })

    # Update in memory
    if c_clean:
        code_rules[c_clean] = (m, inc, d_clean)
    if d_clean:
        dest_rules[normalize_dest_key(d_clean)] = (m, inc)

    # Save to Excel & JSON
    df_new = pd.DataFrame(raw_list)
    cols = ["Dial Code", "Summary", "Minimum", "Increment"]
    df_new = df_new[["dial_code", "destination", "minimum", "increment"]]
    df_new.columns = cols
    for p in [MASTER_EXCEL_PATH, TEMPLATE_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH]:
        try:
            df_new.to_excel(p, index=False)
        except Exception:
            pass

    invalidate_cache()
    load_master_billing(force_reload=True)
    return True, f"Rule for '{c_clean or d_clean}' updated to {m}/{inc} successfully."

def delete_master_rule(dial_code_or_dest):
    """Deletes a rule from master billing by dial code or destination."""
    q = str(dial_code_or_dest).strip()
    q_digits = clean_dial_code_str(q)
    q_norm = normalize_dest_key(q)

    data = load_master_billing()
    raw_list = [
        r for r in data["raw_list"]
        if (q_digits and clean_dial_code_str(r.get("dial_code")) != q_digits) and
           (not q_digits and normalize_dest_key(r.get("destination")) != q_norm)
    ]

    df_new = pd.DataFrame(raw_list)
    cols = ["Dial Code", "Summary", "Minimum", "Increment"]
    df_new = df_new[["dial_code", "destination", "minimum", "increment"]]
    df_new.columns = cols
    for p in [MASTER_EXCEL_PATH, TEMPLATE_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH]:
        try:
            df_new.to_excel(p, index=False)
        except Exception:
            pass

    invalidate_cache()
    load_master_billing(force_reload=True)
    return True, f"Rule for '{dial_code_or_dest}' deleted."

def save_new_master_excel(file_content):
    """Replaces master billing with an uploaded Excel file (supports 3, 4, or multi-column sheets)."""
    try:
        df = pd.read_excel(file_content)
        if df is None or len(df) == 0 or len(df.columns) < 3:
            return False, "Excel file must have at least 3 columns (Dial Code optional, Summary/Destination, Minimum, Increment) and at least 1 row."

        cols_lower = [str(c).lower().strip() for c in df.columns]
        c_code = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['dial code', 'dialcode', 'prefix', 'code'])), None)
        c_dest = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['summary', 'destination', 'country', 'region'])), None)
        c_min = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['minimum', 'min', 'initial'])), None)
        c_inc = next((df.columns[i] for i, c in enumerate(cols_lower) if any(k in c for k in ['increment', 'inc', 'step', 'subsequent'])), None)

        if c_dest is not None and c_min is not None and c_inc is not None:
            if c_code is not None:
                df_clean = df[[c_code, c_dest, c_min, c_inc]].copy()
                df_clean.columns = ["Dial Code", "Summary", "Minimum", "Increment"]
            else:
                df_clean = df[[c_dest, c_min, c_inc]].copy()
                df_clean.columns = ["Summary", "Minimum", "Increment"]
        elif len(df.columns) >= 4:
            df_clean = df.iloc[:, :4].copy()
            df_clean.columns = ["Dial Code", "Summary", "Minimum", "Increment"]
        else:
            df_clean = df.iloc[:, :3].copy()
            df_clean.columns = ["Summary", "Minimum", "Increment"]

        for p in [MASTER_EXCEL_PATH, TEMPLATE_EXCEL_PATH, VENDOR_RATES_EXCEL_PATH]:
            try:
                os.makedirs(os.path.dirname(p), exist_ok=True)
                df_clean.to_excel(p, index=False)
            except Exception:
                pass

        invalidate_cache()
        load_master_billing(force_reload=True, primary_source="cb")
        return True, f"✅ Country Billing updated & synced live with {len(df_clean):,} rows!"
    except Exception as e:
        return False, str(e)
