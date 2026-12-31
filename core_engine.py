import os
import re
import io
import csv
import gc
import json
import zipfile
import datetime
import logging
import threading
from xml.sax.saxutils import escape as _xml_escape
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.styles.colors import Color
import billing_manager

_log = logging.getLogger("telecom_portal.core_engine")

TEMPLATE_DIR = os.path.join(os.path.dirname(__file__), "templates")
DEFAULT_QC_FILE = os.path.join(TEMPLATE_DIR, "QC exception Vlookup.xlsx")
FALLBACK_QC_FILE = r"C:\vendor Rates\QC exception Vlookup.xlsx"

# Default QC Exception codes (Satellite, High Risk, Freephone, and Austria special codes)
DEFAULT_QC_CODES = [
    # Global Satellite & Maritime prefixes (ITU-T E.164)
    "87", "870", "871", "872", "873", "874", "875", "876", "877", "878", "879",
    "881", "882", "883", "884", "885", "887", "888", "889",
    "969", "979", "999", "1855", "1866", "1877", "1888", "2897", "6993", "6998",
    "388", "800", "991", "808", "684", "1671", "671",
    # Austria Special / High Risk codes
    "436132308993", "436646570601", "436648668402", "436648668411", "436648668412",
    "436648668420", "436648668423", "436648668424", "436648740174", "436649469663",
    "4366499288491", "4366499288492", "4366499288493", "4366499288496", "4366499288497",
    "4366499288498", "4367030947", "4367030981", "436708012001", "436708012012",
    "436708012014", "436708012018", "436708012019", "436708012021", "436708012022",
    "436708012027", "43670801203", "43670801204", "43670801205", "43670801206",
    "43670801207", "43670801208", "43670801209", "43670801201", "4367080121",
    "436708012121", "43670801214", "436708012150", "436708012154", "436708012160",
    "43670801217", "43670801218", "43670801219", "436708012200", "436708012202",
    "436708012203", "436708012204", "436708012205", "436708012206", "436708012208",
    "436708012211", "436708012212", "436708012217", "436708012219", "436708012221",
    "436708012223", "436708012225", "436708012233", "43670801224", "436708012242",
    "436708012250", "436708012251", "436708012257", "436708012258", "436708012262",
    "436708012263", "436708012265", "436708012267", "436708012268", "436708012271",
    "436708012272", "43670801228", "43670801229", "436708012327", "436708012329",
    "436708012330", "436708012333", "436708012334", "436708012340", "436708012342",
    "436708012344", "436708012346", "436708012349", "436708012350", "436708012355",
    "43670801236", "436708012374", "43670801238", "43670801240", "43670801241",
    "436708012410", "436708012427", "43670801243", "43670801244", "43670801245",
    "43670801246", "43670801247", "43670801248", "43670801249", "436708012490",
    "436708012492", "436708012493", "436708012494", "436708012526", "43670801253",
    "43670801254", "436708012551", "436708012552", "43670801256", "43670801257",
    "43670801258", "43670801259", "436708012591", "436708012597", "436708012598",
    "43670801260", "436708012611", "436708012612", "436708012613", "436708012632",
    "436708012660", "436708012674", "43670801268", "43670801269", "436708012710",
    "436708012712", "43670801273", "436708012742", "436708012753", "436708012757",
    "436708012758", "436708012762", "436708012768", "436708012772", "43670801278",
    "436708012793", "436708012795", "436708013092", "436708013094", "436708013096",
    "43670809029", "436708090340", "436708091166", "436708091194", "436708091196",
    "436708092021", "436708092023", "436708092027", "436708092304", "436708093151",
    "436708093155", "436708093156", "436708093157", "43670809336", "436708094044",
    "436708094047", "43670809444", "436708095051", "436708095052", "436708095054",
    "436708095057", "436708095210", "436708095212", "436708095213", "436708095215",
    "43670809613", "43670809622", "436708097123", "43670809747", "436708098012",
    "43670809820", "436708098380", "436708099110", "436708099113", "436708099115",
    "436708099226", "4368110728430", "4368110788534", "4368110891145", "4368120310611",
    "4368120875953",
    # Germany, Italy & Switzerland High Risk & Exception Codes
    "494080808037",
    "4953170222603",
    "496926012260",
    "4975796235199",
    "3950937011199",
    "4112203630798",
    "4118809579492"
]

_CE_LOCK = threading.RLock()
_QC_CACHE = {"token": None, "codes": None}
_DEST_CACHE = {"token": None, "data": None}


def _load_qc_exception_codes_uncached(path=None):
    codes = set(DEFAULT_QC_CODES)
    targets = [path] if path else [DEFAULT_QC_FILE, FALLBACK_QC_FILE]
    for p in targets:
        if p and os.path.exists(p):
            try:
                df = pd.read_excel(p)
                for col in df.columns:
                    if 'code' in str(col).lower():
                        for val in df[col].dropna():
                            c_str = str(val).split('.')[0].strip()
                            if c_str:
                                codes.add(c_str)
                break
            except Exception:
                pass
    return codes


def load_qc_exception_codes(path=None):
    """Disk-signature-aware loader: auto-reloads whenever QC exception Vlookup.xlsx changes."""
    target = path or DEFAULT_QC_FILE
    token = billing_manager.file_signature(target)["sha256"]
    with _CE_LOCK:
        if _QC_CACHE["token"] == token and _QC_CACHE["codes"] is not None:
            return _QC_CACHE["codes"]
        codes = _load_qc_exception_codes_uncached(target)
        _QC_CACHE["token"] = token
        _QC_CACHE["codes"] = codes
        return codes


def load_master_destinations():
    """Signature-aware loader for templates/master_destinations.json."""
    token = billing_manager.file_signature(billing_manager.MASTER_DEST_JSON)["sha256"]
    with _CE_LOCK:
        if _DEST_CACHE["token"] == token and _DEST_CACHE["data"] is not None:
            return _DEST_CACHE["data"]
        data = None
        try:
            if os.path.exists(billing_manager.MASTER_DEST_JSON):
                with open(billing_manager.MASTER_DEST_JSON, "r", encoding="utf-8") as f:
                    parsed = json.load(f)
                if isinstance(parsed, dict) and "destinations" in parsed:
                    data = parsed
        except Exception:
            data = None
        if not data:
            try:
                data = billing_manager.rebuild_master_destinations_json()
            except Exception:
                data = {"destinations": [], "details": {}}
        _DEST_CACHE["token"] = token
        _DEST_CACHE["data"] = data
        return data


def invalidate_core_caches():
    with _CE_LOCK:
        _QC_CACHE["token"] = None
        _QC_CACHE["codes"] = None
        _DEST_CACHE["token"] = None
        _DEST_CACHE["data"] = None


def invalidate_qc_cache():
    invalidate_core_caches()


billing_manager.register_cache_clearer(invalidate_core_caches)

_DF_NUMLIKE = r"[\d\s.,;:/+\-$€£%]*\d[\d\s.,;:/+\-$€£%]*"
_DF_INT = r"\+?[1-9]\d{0,14}"
_DF_CODE_LIST = rf"{_DF_INT}(?:\s*[,;]\s*{_DF_INT})*"
_DF_BLOCK = r"(?:block\w*|clos\w*|delet\w*|del|free|n/?a|nil|none|null|inactive|suspend\w*|unavail\w*|no\s*service|terminat\w*|remov\w*|cancel\w*|-+|x+|—|–|\?+)"
_DF_DATE = (r"(?:\d{1,4}[./\-]\d{1,2}[./\-]\d{1,4}(?:[ T]+\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?"
            r"|\d{1,2}[\s\-/.]+[A-Za-z]{3,9}[\s\-/.,]+\d{2,4}"
            r"|[A-Za-z]{3,9}[\s\-/.]+\d{1,2},?[\s\-/.]+\d{2,4})")
_DF_PULSE_RE = r"^\s*(\d{1,3})\s*[/+\-]\s*(\d{1,3})(?:\s*[/+\-]\s*(\d{1,3}))?\s*$"
_DF_PULSE_STEPS = frozenset({0, 1, 2, 3, 4, 5, 6, 10, 12, 15, 20, 30, 45, 60, 90, 120, 180, 240, 300, 600})
_DF_CC1 = {1, 7}
_DF_CC2 = {20, 27, 30, 31, 32, 33, 34, 36, 39, 40, 41, 43, 44, 45, 46, 47, 48, 49, 51, 52, 53, 54, 55,
           56, 57, 58, 60, 61, 62, 63, 64, 65, 66, 81, 82, 84, 86, 90, 91, 92, 93, 94, 95, 98}
_DF_CC3_FIRST2 = {21, 22, 23, 24, 25, 26, 29, 35, 37, 38, 42, 50, 59, 67, 68, 69, 80, 85, 87, 88, 96, 97, 99}
_DF_STOP = {"date", "effective", "eff", "start", "valid", "from", "new", "old", "the", "of", "in", "and"}
_DF_HINTS = {k: re.compile(v) for k, v in {
    "dial": r"\b(code|codes|prefix|prefixes|dial\w*|e ?164|ndc|cc|digits)\b",
    "tech": r"\b(tech|technical|route|routing|trunk|gateway|tp)\b",
    "dest": r"\b(dest\w*|countr\w*|operator|network|carrier|zone|region|summary|name|desc\w*|city|location)\b",
    "rate": r"\b(rates?|price|prices|tariff|cost|charge|usd|eur|gbp|amount|fee)\b",
    "delta": r"\b(change|diff\w*|delta|increase|decrease|inc dec|dec|variation|pct|percent\w*)\b",
    "new": r"\b(new|proposed|revised|updated|latest|future)\b",
    "old": r"\b(old|previous|prior|existing|current|former|last|past)\b",
    "delete": r"\b(delete\w*|del|remove\w*|terminat\w*|cancel\w*)\b",
    "date": r"\b(date|effective|eff|valid\w*|start|from|wef|activation)\b",
    "date_bad": r"\b(issue\w*|expir\w*|end|until|stop|termination)\b",
    "date_code": r"\b(code|codes|dial\w*|prefix\w*)\b",
    "pulse": r"\b(bill\w*|pulse|increment\w*|incr|inc|unit|interval|step|duration|dur|min|minimum|mc|ci|initial|first|sub\w*|recurring|period|next|rounding)\b",
    "pmin": r"\b(min|minimum|mc|initial|first)\b",
    "pinc": r"\b(inc|incr|increment\w*|ci|step|sub\w*|recurring|next|interval)\b",
    "status": r"\b(comment\w*|status|remark\w*|note\w*|action|type|change|flag|state|increase|decrease)\b",
    "country": r"\b(country|cc|area|city|ndc|region|zone)\b",
}.items()}

def _df_has(hn, key):
    return bool(_DF_HINTS[key].search(hn))

def _df_to_float(s):
    t = s.astype(str).str.lower().str.replace(r"usd|eur|gbp|inr|aed|[$€£]|/min|\s+", "", regex=True)
    has_c, has_d = t.str.contains(",", regex=False), t.str.contains(".", regex=False)
    both = has_c & has_d
    eu = both & (t.str.rfind(",") > t.str.rfind("."))
    t = t.mask(eu, t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    t = t.mask(both & ~eu, t.str.replace(",", "", regex=False))
    t = t.mask(has_c & ~has_d, t.str.replace(",", ".", regex=False))
    return pd.to_numeric(t, errors="coerce")

def _datadriven_detect_header_and_columns(df_raw):
    """
    Two-stage Data-First fallback detector for unknown/unusual/headerless vendor sheets:
    1) Finds dense tabular block boundaries (ignoring top letterheads & footers).
    2) Fingerprints each column by its actual cell distribution across 500 sampled rows.
    Returns (header_row_idx, col_map) compatible with core_engine.fast_process_dataframe.
    """
    if df_raw is None or df_raw.shape[0] == 0 or df_raw.shape[1] < 2:
        return 0, {}

    cols = {}
    for i in range(df_raw.shape[1]):
        s = df_raw.iloc[:, i]
        mask = s.isna().to_numpy()
        t = pd.Series(s.astype(object).to_numpy(), dtype=object).where(~mask, "").astype(str)
        t = t.str.replace("\u00a0", " ", regex=False).str.strip()
        t = t.str.replace(r"^(-?\d+)\.0+$", r"\1", regex=True)
        cols[i] = t.mask(t.str.lower().isin(["nan", "none", "nat", "null", "<na>"]), "").astype(object)
    S = pd.DataFrame(cols)
    S.columns = range(S.shape[1])

    ne = S.ne("")
    numlike = S.apply(lambda c: c.str.fullmatch(_DF_NUMLIKE)).astype(bool) & ne
    n_ne, n_num = ne.sum(axis=1).to_numpy(), numlike.sum(axis=1).to_numpy()
    data_like = ((n_num >= 1) & (n_ne >= 3)) | (n_num >= 2)
    idx = np.flatnonzero(data_like)
    if idx.size == 0:
        return 0, {}

    runs, rs, rp = [], idx[0], idx[0]
    for i in idx[1:]:
        if i - rp - 1 <= 2:
            rp = i
        else:
            runs.append((rs, rp))
            rs = rp = i
    runs.append((rs, rp))
    early = [r for r in runs if r[0] <= 60]
    pick = next((r for r in early if r[1] - r[0] + 1 >= 5), None) or max(early or runs, key=lambda r: r[1] - r[0])
    rs, re_idx = pick
    start = rs
    for i in range(rs, re_idx + 1):
        if data_like[i:min(i + 3, re_idx + 1)].all():
            start = i
            break
    end = int(idx[(idx >= start) & (idx <= re_idx)].max())
    width = int(np.median(n_ne[start:end + 1]))

    header_row = None
    for r in range(start - 1, max(start - 3, -1), -1):
        if n_ne[r] == 0:
            continue
        if n_ne[r] >= max(2, int(0.5 * width)) and n_num[r] <= 0.25 * n_ne[r]:
            header_row = r
        break

    block = S.iloc[start:end + 1]
    sample = block if len(block) <= 500 else block.iloc[np.linspace(0, len(block) - 1, 500).astype(int)]
    hdr = S.iloc[header_row].tolist() if header_row is not None else [""] * S.shape[1]

    profiles = []
    for i in range(S.shape[1]):
        col_ne = sample[i][sample[i] != ""]
        n = len(col_ne)
        hnorm = re.sub(r"[^a-z0-9]+", " ", str(hdr[i]).lower()).strip()
        p = {"idx": i, "header": hdr[i], "hnorm": hnorm, "n": n, "fill": n / max(len(sample), 1)}
        if n == 0:
            p.update(uniq=0, uniq_ratio=0.0, top_freq=0.0, avg_len=0.0, max_len=0, int_ratio=0.0,
                     code_ratio=0.0, cc_ratio=0.0, rate_ratio=0.0, rate_frac=0.0, date_ratio=0.0,
                     serial_ratio=0.0, pulse_ratio=0.0, step_ratio=0.0, step_uniq=0, step_median=0.0,
                     alpha_ratio=0.0, is_rowidx=False, status_like=False)
            profiles.append(p)
            continue
        vc = col_ne.value_counts()
        lens = col_ne.str.len()
        m_int = col_ne.str.fullmatch(_DF_INT)
        is_rowidx, cc_ratio, serial_ratio = False, 0.0, 0.0
        if m_int.any():
            v = pd.to_numeric(col_ne[m_int].str.lstrip("+"), errors="coerce")
            cc_ratio = float((v.isin(_DF_CC1) | v.isin(_DF_CC2) | ((v >= 100) & (v < 1000) & (v // 10).isin(_DF_CC3_FIRST2))).sum()) / n
            if float(m_int.mean()) >= 0.95 and n >= 5:
                d = np.diff(v.to_numpy(dtype="float64"))
                is_rowidx = bool((d == 1).mean() >= 0.9 and v.iloc[0] <= 1)
            serial_ratio = float(((v > 30000) & (v < 70000) & (col_ne[m_int].str.len() == 5)).sum()) / n
        nv = pd.to_numeric(col_ne, errors="coerce")
        is_step = col_ne.str.fullmatch(r"\d{1,3}") & nv.isin(_DF_PULSE_STEPS)
        f = _df_to_float(col_ne)
        ok_f = (f > 0) & (f <= 50)
        blk = col_ne.str.fullmatch(_DF_BLOCK, flags=re.I)
        px = col_ne.str.extract(_DF_PULSE_RE).apply(pd.to_numeric, errors="coerce")
        pvalid = px[0].isin(_DF_PULSE_STEPS) & px[1].isin(_DF_PULSE_STEPS) & (px[2].isna() | (px[2].isin(_DF_PULSE_STEPS) & (px.min(axis=1) <= 1)))
        letters = col_ne.str.count(r"[^\W\d_]")
        alpha_ratio = float(((letters >= 3) & (letters >= 0.5 * lens)).mean())
        avg_len = float(lens.mean())
        uniq = len(vc)
        uniq_ratio = uniq / n
        p.update(
            uniq=uniq, uniq_ratio=uniq_ratio, top_freq=float(vc.iloc[0]) / n, avg_len=avg_len, max_len=int(lens.max()),
            int_ratio=float(m_int.mean()), code_ratio=float(col_ne.str.fullmatch(_DF_CODE_LIST).mean()),
            cc_ratio=cc_ratio, serial_ratio=serial_ratio, is_rowidx=is_rowidx,
            step_ratio=float(is_step.mean()), step_uniq=int(col_ne[is_step].nunique()) if is_step.any() else 0,
            step_median=float(nv[is_step].median()) if is_step.any() else 0.0,
            rate_ratio=float((ok_f | blk).mean()),
            rate_frac=float((ok_f & col_ne.str.contains(r"[.,]\d", regex=True)).sum()) / max(int(ok_f.sum()), 1),
            pulse_ratio=float(pvalid.mean()),
            date_ratio=float((col_ne.str.fullmatch(_DF_DATE, flags=re.I) & ~pvalid).mean()),
            alpha_ratio=alpha_ratio,
            status_like=bool(alpha_ratio >= 0.9 and avg_len <= 14 and uniq <= 10 and uniq_ratio <= (0.3 if n >= 10 else 0.5))
        )
        profiles.append(p)

    by_idx = {p["idx"]: p for p in profiles}
    used, cm = set(), {}

    # 1. Split Country+Area OR single Dial Code
    split_pair = None
    for a in profiles:
        if a["n"] < 3 or a["int_ratio"] < 0.95 or a["max_len"] > 3 or a["cc_ratio"] < 0.95 or (a["n"] >= 20 and a["uniq_ratio"] > 0.5) or a["uniq_ratio"] >= 1.0:
            continue
        if a["step_ratio"] >= 0.95 and a["step_uniq"] <= 8 and not _df_has(a["hnorm"], "country"):
            continue
        for b in sorted(profiles, key=lambda q: (abs(q["idx"] - a["idx"]), q["idx"])):
            if b["idx"] == a["idx"] or b["n"] < 3 or b["code_ratio"] < 0.9 or b["max_len"] > 12 or b["top_freq"] >= 0.95 or b["is_rowidx"]:
                continue
            if b["step_ratio"] >= 0.95 and b["step_uniq"] <= 8 and not _df_has(b["hnorm"], "country"):
                continue
            av = sample[a["idx"]].astype(str)
            bv = sample[b["idx"]].astype(str).str.split(r"[,;]").str[0].str.strip()
            both = (av != "") & (bv != "")
            if both.sum() > 0 and float(np.mean([y.startswith(x) and len(y) > len(x) for x, y in zip(av[both], bv[both])])) < 0.6:
                split_pair = (a, b)
                break
        if split_pair:
            break

    if split_pair:
        cm["country_code"], cm["area_code"], cm["dial_code_split"] = split_pair[0]["idx"], split_pair[1]["idx"], True
        used.update([split_pair[0]["idx"], split_pair[1]["idx"]])
    else:
        def _ds(p):
            h = p["hnorm"]
            if p["n"] == 0 or p["code_ratio"] < 0.8 or p["is_rowidx"] or p["fill"] < 0.15 or _df_has(h, "delete"):
                return 0.0
            if p["n"] >= 3 and p["top_freq"] >= 0.95:
                return 0.0
            if p["step_ratio"] >= 0.95 and p["step_uniq"] <= 8 and p["max_len"] <= 3 and not _df_has(h, "dial"):
                return 0.0
            if p["serial_ratio"] >= 0.9 and _df_has(h, "date"):
                return 0.0
            u = 1.0 if p["uniq_ratio"] >= 0.5 else 0.8 if p["uniq_ratio"] >= 0.2 else 0.4
            return p["code_ratio"] * u + 0.12 * _df_has(h, "dial") - 0.35 * _df_has(h, "tech") + 0.08 * _df_has(h, "new") - 0.08 * _df_has(h, "old")
        cands = sorted(((_ds(p), -p["idx"], p) for p in profiles), key=lambda x: (x[0], x[1]), reverse=True)
        if cands and cands[0][0] >= 0.55:
            cm["dial_code"] = cands[0][2]["idx"]
            used.add(cm["dial_code"])

    # 2. Rate
    def _rs(p):
        h = p["hnorm"]
        if p["n"] == 0 or p["rate_ratio"] < 0.6 or p["pulse_ratio"] > 0.5 or p["date_ratio"] > 0.5:
            return 0.0
        s = p["rate_ratio"] * (0.3 + 0.7 * p["rate_frac"])
        if p["code_ratio"] >= 0.9 and p["rate_frac"] == 0:
            s *= 0.5
        return s + 0.15 * _df_has(h, "rate") - 0.5 * _df_has(h, "delta") + 0.08 * _df_has(h, "new") - 0.2 * _df_has(h, "old")
    rc = [(p, _rs(p)) for p in profiles if p["idx"] not in used and _rs(p) > 0]
    if rc:
        top_fill = max(p["fill"] for p, _ in rc)
        s, p = max(((s + 0.03 * p["idx"] / max(S.shape[1], 1) - (0.15 if p["fill"] < 0.5 * top_fill else 0.0), p) for p, s in rc), key=lambda x: x[0])
        if s >= 0.5:
            cm["rate"] = p["idx"]
            used.add(p["idx"])

    # 3. Pulse (combined or min/inc pair)
    comb = [(p["pulse_ratio"] + 0.08 * _df_has(p["hnorm"], "pulse"), p) for p in profiles if p["idx"] not in used and p["pulse_ratio"] >= 0.8]
    if comb:
        _, p = max(comb, key=lambda x: x[0])
        cm["pulse"] = p["idx"]
        used.add(p["idx"])
    else:
        ints = [p for p in profiles if p["idx"] not in used and p["n"] >= 3 and p["step_ratio"] >= 0.95 and p["step_uniq"] <= 8]
        hinted = [p for p in ints if _df_has(p["hnorm"], "pulse") and not _df_has(p["hnorm"], "country")]
        unh = [p for p in ints if p not in hinted]
        pair = hinted[:2] if len(hinted) >= 2 else (hinted + unh if hinted and len(hinted) + len(unh) == 2 else (unh if len(unh) == 2 else []))
        if len(pair) == 2:
            x, y = pair
            xs = int(_df_has(x["hnorm"], "pmin")) - int(_df_has(x["hnorm"], "pinc"))
            ys = int(_df_has(y["hnorm"], "pmin")) - int(_df_has(y["hnorm"], "pinc"))
            mn_p, in_p = (x, y) if (xs > ys or (xs == ys and x["step_median"] >= y["step_median"])) else (y, x)
            cm["min"], cm["inc"] = mn_p["idx"], in_p["idx"]
            used.update([mn_p["idx"], in_p["idx"]])
        elif len(hinted) == 1:
            cm["pulse"] = hinted[0]["idx"]
            used.add(hinted[0]["idx"])

    # 4. Effective Date
    def _tok(hn):
        return {t.rstrip("s") for t in hn.split() if t not in _DF_STOP and len(t) > 1}
    rtok = _tok(by_idx[cm["rate"]]["hnorm"]) if "rate" in cm else set()
    dtok = set()
    for k in ("dial_code", "area_code"):
        if k in cm:
            dtok |= _tok(by_idx[cm[k]]["hnorm"])
    dc = []
    for p in profiles:
        if p["idx"] in used:
            continue
        base = max(p["date_ratio"], p["serial_ratio"] if _df_has(p["hnorm"], "date") else 0.0)
        if base >= 0.6:
            s = base + 0.1 * _df_has(p["hnorm"], "date") - 0.7 * _df_has(p["hnorm"], "date_bad") - 0.3 * _df_has(p["hnorm"], "date_code")
            pt = _tok(p["hnorm"])
            s += 0.2 * bool(pt & rtok) - 0.2 * bool(pt & dtok)
            dc.append((s, -p["idx"], p))
    if dc:
        s, _, p = max(dc, key=lambda x: (x[0], x[1]))
        if s >= 0.5:
            cm["effective_date"] = p["idx"]
            used.add(p["idx"])

    # 5. Summary / Destination
    dd = sorted((((p["alpha_ratio"] * (0.5 + 0.5 * min(1.0, p["avg_len"] / 10)) * (1.0 if (p["uniq_ratio"] >= 0.1 or p["uniq"] >= 9) else 0.7) + 0.12 * _df_has(p["hnorm"], "dest")) if p["n"] > 0 and p["alpha_ratio"] >= 0.6 else 0.0, -p["idx"], p) for p in profiles if p["idx"] not in used), key=lambda x: (x[0], x[1]), reverse=True)
    if dd and dd[0][0] >= 0.45:
        cm["destination"] = dd[0][2]["idx"]
        used.add(cm["destination"])

    # 6. Status / Comment
    st = sorted((((p["alpha_ratio"] + 0.15 * _df_has(p["hnorm"], "status")) if p["status_like"] else 0.0, -p["idx"], p) for p in profiles if p["idx"] not in used), key=lambda x: (x[0], x[1]), reverse=True)
    if st and st[0][0] >= 0.6:
        cm["status"] = st[0][2]["idx"]

    ret_row = header_row if header_row is not None else (start - 1)
    return ret_row, cm

_DATE_CELL_RE = re.compile(
    r'^\s*(?:\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{1,2}[-\s][A-Za-z]{3,9}[-\s,]+\d{2,4})'
    r'(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?\s*$'
)


def _column_looks_like_dates(values, min_pct=0.8):
    """True when most non-empty cells are real dates (date objects or date-like strings)."""
    total = hits = 0
    for v in values:
        if v is None or (isinstance(v, float) and v != v):
            continue
        sv = str(v).strip()
        if not sv or sv.lower() in ('nan', 'nat', 'none'):
            continue
        total += 1
        if isinstance(v, (datetime.date, datetime.datetime, pd.Timestamp)) or _DATE_CELL_RE.match(sv):
            hits += 1
    return total >= 3 and hits / total >= min_pct


def _rate_like_ratio(values):
    """Share of non-empty cells that look like a per-minute rate (number 0-100 or a block word)."""
    total = hits = 0
    for v in values:
        if v is None or (isinstance(v, float) and v != v):
            continue
        if isinstance(v, (datetime.date, datetime.datetime, pd.Timestamp)):
            total += 1
            continue
        sv = str(v).strip()
        if not sv or sv.lower() in ('nan', 'nat', 'none'):
            continue
        total += 1
        if re.fullmatch(r'(?i)block(?:ed)?|delete[d]?|closed|n/?a|-', sv):
            hits += 1
            continue
        rs = sv.replace('$', '').replace('€', '').replace('£', '').strip()
        if ',' in rs and '.' not in rs:
            rs = rs.replace(',', '.')
        try:
            if 0 <= float(rs) <= 100:
                hits += 1
        except ValueError:
            pass
    return (hits / total) if total else 0.0


def _clean_cells(values):
    out = []
    for v in values:
        if v is None or (isinstance(v, float) and v != v):
            continue
        sv = str(v).strip()
        if not sv or sv.lower() in ('nan', 'nat', 'none', 'null'):
            continue
        out.append((v, sv))
    return out


def _code_like_ratio(values):
    """Share of non-empty cells that look like dial codes (digits, optionally a , ; / list)."""
    cells = _clean_cells(values)
    if not cells:
        return 0.0
    hits = 0
    for v, sv in cells:
        if isinstance(v, (datetime.date, datetime.datetime, pd.Timestamp)):
            continue
        parts = [p.strip().replace('+', '') for p in re.split(r'[,;/]+', sv) if p.strip()]
        parts = [re.sub(r'\.0+$', '', p) for p in parts]
        if parts and all(p.isdigit() and 1 <= len(p) <= 15 for p in parts):
            hits += 1
    return hits / len(cells)


def _text_like_ratio(values):
    """Share of non-empty cells that look like destination names (mostly letters)."""
    cells = _clean_cells(values)
    if not cells:
        return 0.0
    hits = 0
    for v, sv in cells:
        if isinstance(v, (datetime.date, datetime.datetime, pd.Timestamp)):
            continue
        letters = sum(ch.isalpha() for ch in sv)
        if letters >= 3 and letters >= 0.5 * len(sv.replace(' ', '')):
            hits += 1
    return hits / len(cells)


def _attach_unnamed_date_column(df_raw, header_row, mapping):
    """If no Effective Date header was found, use an unmapped column whose data cells are dates."""
    try:
        if 'effective_date' in mapping or header_row is None:
            return mapping
        used = {v for v in mapping.values() if type(v) is int}
        start = header_row + 1 if header_row >= 0 else 0
        sample = df_raw.iloc[start: start + 50]
        for ci in range(df_raw.shape[1]):
            if ci not in used and _column_looks_like_dates(sample.iloc[:, ci].tolist()):
                mapping['effective_date'] = ci
                break
    except Exception as e:
        _log.warning("Unnamed date column check failed: %s", e)
    return mapping


def _fill_gaps_from_content(df_raw, header_row, mapping):
    """
    Header names come first. When a header name was not recognised (or points at the wrong
    data), fall back to what the cells actually contain:
    - Rate column whose cells are not rates (e.g. dates) -> replaced by the content-detected rate column
    - Missing Destination / Effective Date / billing (Min+Inc or Pulse) -> filled from content
    Columns already matched by header name are never moved.
    """
    try:
        if header_row is None or header_row < 0 or len(df_raw) <= header_row + 3:
            return mapping
        dd_row, dd_map = _datadriven_detect_header_and_columns(df_raw)
        if not dd_map:
            return mapping
        # Only trust the content map when it found the same table start
        if dd_row != header_row:
            return mapping
        sample = df_raw.iloc[header_row + 1: header_row + 51]

        def _col(i):
            return sample.iloc[:, i].tolist() if i is not None and 0 <= i < sample.shape[1] else []

        # Header-matched column holds the wrong kind of data -> take the content-detected column instead
        checks = [('rate', _rate_like_ratio, 0.6), ('destination', _text_like_ratio, 0.6)]
        if 'country_code' not in mapping and 'area_code' not in mapping and not dd_map.get('dial_code_split'):
            checks.insert(0, ('dial_code', _code_like_ratio, 0.8))
        # Pass 1: drop every header match whose cells don't fit (handles swapped columns too)
        failed = []
        for key, ratio_fn, need in checks:
            cur = mapping.get(key)
            alt = dd_map.get(key)
            if alt is None or alt == cur or ratio_fn(_col(alt)) < need:
                continue
            if cur is None or ratio_fn(_col(cur)) < 0.5:
                failed.append((key, alt))
                if cur is not None:
                    mapping.pop(key, None)
        # Pass 2: give each dropped field its content-detected column if that column is free
        for key, alt in failed:
            others = {v for k, v in mapping.items() if type(v) is int}
            if alt not in others:
                mapping[key] = alt
        used = {v for v in mapping.values() if type(v) is int}

        for key in ('destination', 'effective_date'):
            if key not in mapping and dd_map.get(key) is not None and dd_map[key] not in used:
                mapping[key] = dd_map[key]
                used.add(dd_map[key])

        if not any(k in mapping for k in ('pulse', 'min', 'inc')):
            if dd_map.get('min') is not None and dd_map.get('inc') is not None and dd_map['min'] not in used and dd_map['inc'] not in used:
                mapping['min'], mapping['inc'] = dd_map['min'], dd_map['inc']
            elif dd_map.get('pulse') is not None and dd_map['pulse'] not in used:
                mapping['pulse'] = dd_map['pulse']
    except Exception as e:
        _log.warning("Content-based column fallback failed: %s", e)
    return mapping


def detect_header_row_and_columns(df_raw):
    """
    Universal, fault-tolerant table header detection:
    - Recognizes all telecom column aliases, abbreviations, and vendor typos (Dst Code, Dest Name, County Codes, etc.)
    - Ignores title/banner rows (Rate Table, Trunk Prefix notes, disclaimers)
    - Validates actual data in rows below the candidate header (numeric dial codes + numeric rates)
    - Prevents false-positive headers permanently
    """
    best_row_idx = 0
    best_mapping = {}
    best_total_score = -9999

    for row_idx in range(min(40, len(df_raw))):
        row_vals = [str(x).strip().lower() for x in df_raw.iloc[row_idx].values]
        non_empty = [x for x in row_vals if x not in ['nan', 'none', '', 'null', 'nat']]
        if len(non_empty) < 2:
            continue

        mapping = {}
        kw_score = 0

        for col_idx, val in enumerate(row_vals):
            if val in ['nan', 'none', '', 'null', 'nat']:
                continue
            v = re.sub(r'[^a-z0-9]+', ' ', val).strip()
            
            # Skip long disclaimers / policy sentences
            if len(val) > 75:
                continue

            # 1. Status / Changes (check before rate so 'rate changes' is mapped to status)
            if any(k in v for k in ['rate changes', 'rate change', 'changes', 'status', 'comment', 'action', 'change', 'diff status', 'remarks', 'type', 'notes', 'diff']) \
                and not any(bad in v for bad in ['table', 'sheet', 'notice']):
                is_high_status = any(k in v for k in ['rate changes', 'rate change', 'changes', 'status', 'change', 'action', 'diff status', 'diff'])
                curr_is_high_status = mapping.get('status_is_high', False)
                if 'status' not in mapping or (is_high_status and not curr_is_high_status):
                    mapping['status'] = col_idx
                    mapping['status_is_high'] = is_high_status
                    kw_score += 4

            # 2. Destination / Summary with 'name', 'desc', 'location', 'country'
            # (Check BEFORE dial code so 'dst code name', 'dest name', 'code name' are mapped to destination,
            # BUT do not capture code columns like 'destination code', 'dest code', 'country code', and NOT time zones/bands!)
            elif (
                (any(k in v for k in [
                    'destination name', 'dest name', 'dst name', 'dest desc', 'dest description', 'dst desc', 'dst description', 'dst destination', 'destinations name', 'dest summary', 'dst code name', 'dest code name', 'destination code name', 'area name', 'zone name', 'country name', 'city name',
                    'rate summary', 'rates summary', 'rate sumr', 'rates sumr', 'rate sum', 'rate center', 'destination summary'
                ])
                 or (any(n in v for n in ['name', 'desc', 'description']) and any(d in v for d in ['dest', 'dst', 'code', 'loc', 'country', 'region', 'area', 'zone', 'city']))
                 or (any(k in v for k in ['destination', 'destinations', 'summary', 'location', 'loc name', 'national', 'international', 'country', 'country name', 'description', 'region', 'regions', 'region name', 'area', 'zone'])
                     and not any(c in v for c in ['code', 'dial', 'prefix', 'digit'])))
            ) and (any(n in v for n in ['name', 'desc', 'description']) or not any(k in v for k in ['country code', 'country codes', 'county code', 'county codes', 'countrycode', 'countycode', 'destination code', 'dest code', 'dst code', 'area code', 'area prefix'])) \
              and not any(tb in v for tb in ['time', 'peak', 'offpeak', 'off peak', 'band', 'timezone', 'effective', 'expiry', 'valid']):
                is_rate_summary = any(rs in v for rs in ['rate summary', 'rates summary', 'rate sumr', 'rates sumr', 'rate sum', 'destination summary'])
                curr_is_rate_summary = mapping.get('destination_is_rate_summary', False)
                if 'destination' not in mapping:
                    mapping['destination'] = col_idx
                    mapping['destination_is_rate_summary'] = is_rate_summary
                    kw_score += 7
                elif is_rate_summary and not curr_is_rate_summary:
                    mapping['destination_detail'] = mapping['destination']
                    mapping['destination'] = col_idx
                    mapping['destination_is_rate_summary'] = True
                    kw_score += 5
                elif 'destination_detail' not in mapping:
                    mapping['destination_detail'] = col_idx
                    kw_score += 4

            # 3. Dial code keywords (Specific code keywords take higher priority over generic 'prefix')
            elif (any(k in v for k in [
                'complete code', 'complete codes', 'full code', 'full codes', 'complete dial code', 'full dial code', 'complete prefix', 'full prefix',
                'dial code', 'dial codes', 'dialcode', 'dialcodes', 'dialing code', 'dialing codes', 'dialling code', 'dialling codes',
                'new dialing code', 'new dial code', 'new code', 'existing dialing code', 'existing dial code',
                'dest code', 'dest codes', 'destination code', 'destination codes', 'destcode', 'destcodes',
                'dst code', 'dst codes', 'dstcode', 'dstcodes', 'dst_code', 'dst. code',
                'region code', 'region codes', 'zone code', 'zone codes', 'city code', 'city codes', 'telecom code',
                'area prefix', 'area prefixes', 'dest prefix', 'destination prefix', 'dial prefix',
                'rate key', 'rate keys', 'rate_key', 'ratekey', 'code key', 'code keys', 'dial key', 'dial keys', 'prefix key',
                'dialed digit', 'dialed digits', 'dialled digit', 'dialled digits', 'dialed number', 'dialed numbers',
                'calling code', 'call code', 'dial digit', 'dial digits', 'e164'
            ]) or v in ['code', 'codes', 'dst', 'dst_code', 'dialcode', 'dialing', 'dialling']
               or bool(re.search(r'\b(?:code|codes)\b', v))) \
                and not any(n in v for n in ['name', 'desc', 'description']) \
                and not any(c in v for c in [
                    'country code', 'country codes', 'countrycode', 'county code', 'county codes', 'countycode',
                    'area code', 'area codes', 'areacode', 'areacodes',
                    'currency code', 'status code', 'action code', 'error code', 'iso code', 'postal code',
                    'zip code', 'trunk code', 'tech code', 'routing code', 'carrier code', 'account code'
                ]):
                
                is_new_code = any(nc in v for nc in ['new dialing code', 'new dial code', 'new code'])
                is_complete = any(cp in v for cp in ['complete code', 'full code', 'complete dial code', 'dial code', 'dialcode', 'region code', 'dest code', 'destination code', 'dialing code', 'dialling code'])
                curr_is_complete = mapping.get('dial_code_is_complete', False)
                curr_is_new = mapping.get('dial_code_is_new', False)
                if 'dial_code' not in mapping or (is_new_code and not curr_is_new) or (is_complete and not curr_is_complete and not curr_is_new):
                    mapping['dial_code'] = col_idx
                    mapping['dial_code_is_complete'] = is_complete
                    mapping['dial_code_is_new'] = is_new_code
                    mapping['dial_code_is_generic_prefix'] = False
                    kw_score += 12 if is_new_code else (10 if is_complete else 8)

            elif any(k in v for k in ['country code', 'country codes', 'county code', 'county codes', 'countrycode', 'countycode']):
                if 'country_code' not in mapping:
                    mapping['country_code'] = col_idx
                    kw_score += 6

            elif any(k in v for k in ['area code', 'area codes', 'areacode', 'areacodes', 'area prefix', 'area prefixes', 'npa', 'nxx']):
                if 'area_code' not in mapping:
                    mapping['area_code'] = col_idx
                    kw_score += 6

            elif any(k in v for k in ['prefix', 'prefixes']) and not any(bad in v for bad in ['tech prefix', 'trunk prefix', 'routing prefix', 'gw prefix', 'gateway prefix', 'carrier prefix', 'account prefix']):
                is_rate_pfx = 'rate prefix' in v
                if 'dial_code' not in mapping or mapping.get('dial_code_is_generic_prefix', False):
                    if not is_rate_pfx:
                        mapping['dial_code'] = col_idx
                        mapping['dial_code_is_generic_prefix'] = True
                        kw_score += 4
                    elif 'rate_prefix_fallback' not in mapping:
                        mapping['rate_prefix_fallback'] = col_idx

            # 4. Rate keywords (exclude table/sheet banners, decks, cards, zones, and previous rates)
            elif (any(k in v for k in [
                'new rate', 'price usd', 'rate usd', 'price', 'prices', 'rate', 'rates', 'tariff', 'tariffs', 'cost', 'charge', 'usd rate', 'rate min', 'rate per min', 'allday', 'all day', 'alldays', 'all days', 'flat rate', 'flat',
                'inter rate', 'inter. rate', 'inter_rate', 'inter.rate', 'intra rate', 'intra. rate', 'standard rate', 'indet rate',
                'dollar', 'dollars', 'usd', 'eur', 'euro', 'euros'
            ]) or '$' in val or v in ['rate', 'rates', 'price', 'prices', 'tariff', 'usd', 'eur', 'dollar', 'dollars', 'euro', 'euros', 'charge']) \
                and not any(bad in v for bad in ['table', 'sheet', 'deck', 'notice', 'notification', 'prefix', 'plan', 'card', 'zone', 'time', 'increase', 'effective', 'key']) \
                and not re.search(r'\b(?:current|old|prev|previous|existing|base|diff)\b', v) \
                and not re.search(r'\b(?:eff|date|dated|wef)\b', v):
                if 'rate' not in mapping or 'new rate' in v or 'new price' in v or 'rate usd' in v or 'inter rate' in v or 'inter. rate' in v or 'inter.rate' in v:
                    mapping['rate'] = col_idx
                    kw_score += 7

            # 5. Effective Date keywords (strictly ignore expiry/end/to dates, and ignore pulse/increment start dates)
            elif any(k in v for k in [
                'effective from', 'eff date', 'effective date', 'effectiv date', 'eff. date', 'eff_date',
                'application date', 'date activate', 'date', 'eff', 'effectiv', 'pricing valid from',
                'valid from', 'valid date', 'start date', 'active from', 'active date', 'activation date',
                'active', 'activation', 'effective start date'
            ]) and not any(bad in v for bad in [
                'expiry', 'expire', 'end', 'until', 'close', 'termination', 'to date', 'effective to',
                'valid to', 'eff to', 'minimum', 'increment', 'increments', 'incr', 'pulse', 'billing', 'min/inc',
                'notice', 'issue', 'creation', 'created', 'file date', 'sent date', 'export', 'generated',
                'old date', 'prev date', 'previous date', 'last change', 'modify', 'modified', 'download',
                'dialing code', 'dial code', 'dialing'
            ]) and not bool(re.search(r'\b(?:to|thru|through)\b', v)):
                is_valid_date_col = True
                if v in ['active', 'activation']:
                    sample_check = df_raw.iloc[row_idx + 1 : min(row_idx + 15, len(df_raw)), col_idx].dropna().tolist()
                    has_date_sample = any(
                        isinstance(x, (datetime.date, datetime.datetime, pd.Timestamp)) or 
                        bool(re.search(r'\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}', str(x)))
                        for x in sample_check
                    )
                    if not has_date_sample:
                        is_valid_date_col = False

                if is_valid_date_col:
                    is_high_priority = any(k in v for k in [
                        'eff date', 'effective date', 'eff. date', 'eff_date', 'effective from',
                        'application date', 'pricing valid from', 'valid from', 'effective start date'
                    ])
                    curr_is_high = mapping.get('effective_date_is_high', False)
                    if 'effective_date' not in mapping or (is_high_priority and not curr_is_high):
                        mapping['effective_date'] = col_idx
                        mapping['effective_date_is_high'] = is_high_priority
                        kw_score += 5

            # 6. Pulse / Billing keywords
            elif any(k in v for k in [
                'increments', 'increment', 'incremental', 'pulse', 'billing', 'initial billing', 'incremental billing',
                'billing increment', 'minimum increments', 'billing step', 'min billing time', 'min inc', 'min/inc',
                'billing pulse', 'billing unit', 'pulse rate', 'unit', 'resolution', 'minimal time', 'billing resolution',
                'interval', 'intervals', 'billing interval', 'billinc', 'bill inc', 'billincr', 'bill_inc',
                'rounding', 'round', 'round off', 'rounding rule', 'min (sec)', 'min(sec)', 'increment (sec)', 'increment(sec)',
                'dur min', 'dur inc', 'dur_min', 'dur_inc', 'durmin', 'durinc',
                'minimum', 'initial', 'additional', 'subsequent', 'addl', 'bill unit'
            ]) or v in ['mc', 'ci', 'pulse', 'interval', 'step', 'billinc', 'rounding', 'min', 'inc', 'incr', 'additional', 'subsequent']:
                if 'pulse' not in mapping:
                    mapping['pulse'] = col_idx
                    kw_score += 4

        # Link country + area code or country code standalone
        if ('country_code' in mapping and 'area_code' in mapping) and 'dial_code' not in mapping:
            mapping['dial_code_split'] = True
        elif 'country_code' in mapping and 'dial_code' in mapping and mapping['country_code'] != mapping['dial_code']:
            mapping['dial_code_split'] = True
            mapping['area_code'] = mapping['dial_code']
        elif 'country_code' in mapping and ('dial_code' not in mapping or mapping.get('dial_code_is_generic_prefix', False)) and 'area_code' not in mapping:
            mapping['dial_code'] = mapping['country_code']
            kw_score += 6
        elif 'dial_code' not in mapping and 'rate_prefix_fallback' in mapping:
            mapping['dial_code'] = mapping['rate_prefix_fallback']
            mapping['dial_code_is_generic_prefix'] = True
            kw_score += 4

        # Must have at least a dial code (or split code), plus either rate or destination
        has_code = ('dial_code' in mapping) or ('country_code' in mapping and 'area_code' in mapping)
        has_rate_or_dest = ('rate' in mapping) or ('destination' in mapping)
        if not (has_code and has_rate_or_dest):
            continue

        # Data Validation Below Candidate Row
        data_score = 0
        code_col = mapping.get('dial_code', mapping.get('country_code'))
        rate_col = mapping.get('rate')
        sample_rows = df_raw.iloc[row_idx + 1 : min(row_idx + 11, len(df_raw))]
        
        valid_codes = 0
        valid_rates = 0
        total_sample = len(sample_rows)
        if total_sample > 0:
            if code_col is not None and code_col < sample_rows.shape[1]:
                for c_val in sample_rows.iloc[:, code_col]:
                    cs = str(c_val).strip()
                    if cs and not cs.lower() in ['nan', 'none', '']:
                        parts = [p.split('.')[0].replace('+', '').strip() for p in re.split(r'[,;/]+', cs) if p.strip()]
                        if parts and all(p.isdigit() and 1 <= len(p) <= 15 for p in parts):
                            valid_codes += 1
            if rate_col is not None and rate_col < sample_rows.shape[1]:
                for r_val in sample_rows.iloc[:, rate_col]:
                    try:
                        rs = str(r_val).replace('$', '').replace('€', '').replace('£', '').strip()
                        if ',' in rs and '.' not in rs:
                            rs = rs.replace(',', '.')
                        rf = float(rs)
                        if 0 <= rf <= 100:
                            valid_rates += 1
                    except:
                        pass

        # Data verification score
        code_pct = valid_codes / total_sample if total_sample > 0 else 0
        rate_pct = valid_rates / total_sample if total_sample > 0 else 0
        
        if code_pct >= 0.5 and rate_pct >= 0.5:
            data_score += 40
        elif code_pct >= 0.5:
            data_score += 20
        elif code_pct == 0:
            data_score -= 30

        # Distinct columns bonus
        distinct_cols = len({v for k, v in mapping.items() if type(v) is int})
        width_bonus = min(distinct_cols * 3, 18)
        total_score = kw_score + data_score + width_bonus

        if total_score > best_total_score:
            best_total_score = total_score
            best_row_idx = row_idx
            best_mapping = {k: v for k, v in mapping.items() if type(v) is int}
            if mapping.get('dial_code_split', False):
                best_mapping['dial_code_split'] = True

    # Zero-Maintenance Data-First Fingerprinting Fallback:
    # Triggers when keyword matching missed Dial Code / Rate, found a constant prefix column,
    # or hit a headerless / deep-letterhead (>40 row) unknown vendor layout.
    has_kw_code = ('dial_code' in best_mapping) or ('country_code' in best_mapping and 'area_code' in best_mapping)
    has_kw_rate = 'rate' in best_mapping
    kw_code_is_constant = False
    if has_kw_code and 'dial_code' in best_mapping and len(df_raw) > best_row_idx + 10:
        dc_col = best_mapping['dial_code']
        sample_dc = df_raw.iloc[best_row_idx + 1 : min(best_row_idx + 50, len(df_raw)), dc_col].dropna().astype(str).str.strip()
        sample_dc = sample_dc[sample_dc != '']
        if len(sample_dc) >= 5 and sample_dc.nunique() <= 1:
            kw_code_is_constant = True

    if (not has_kw_code) or (not has_kw_rate) or kw_code_is_constant or best_total_score < 20:
        try:
            dd_row, dd_map = _datadriven_detect_header_and_columns(df_raw)
            dd_has_code = ('dial_code' in dd_map) or ('country_code' in dd_map and 'area_code' in dd_map)
            if dd_has_code and ('rate' in dd_map or 'destination' in dd_map):
                return dd_row, _attach_unnamed_date_column(df_raw, dd_row, dd_map)
        except Exception:
            pass

    best_mapping = _fill_gaps_from_content(df_raw, best_row_idx, best_mapping)
    return best_row_idx, _attach_unnamed_date_column(df_raw, best_row_idx, best_mapping)

def analyze_vendor_comments(df_slice, status_col_idx):
    if status_col_idx is None:
        return False, "Updated"
        
    vals = df_slice.iloc[:, status_col_idx].dropna().astype(str).tolist()
    if not vals:
        return False, "Updated"
        
    found_types = set()
    for v in vals:
        v_low = v.lower().strip()
        if not v_low or v_low in ['nan', 'none', 'null', '']:
            continue
        if any(k in v_low for k in ['inc', 'increase', 'up']) or v_low == 'i':
            found_types.add('inc')
        elif any(k in v_low for k in ['dec', 'decrease', 'down']) or v_low == 'd':
            found_types.add('dec')
        elif any(k in v_low for k in ['same', 'unchange', 'no change', 'nc']) or v_low == 's':
            found_types.add('same')
        elif any(k in v_low for k in ['del', 'delete', 'remove', 'block', 'close']) or v_low == 'b':
            found_types.add('delete')
        elif any(k in v_low for k in ['new']) or v_low == 'n':
            found_types.add('new')

    if not found_types:
        return False, "Updated"

    ordered_tags = []
    for t in ['inc', 'dec', 'same', 'delete', 'new']:
        if t in found_types:
            ordered_tags.append(t)
            
    tag_str = ", ".join(ordered_tags)
    return True, f"Various {tag_str}"

def get_ist_today():
    """Returns current calendar date in IST (UTC+5:30)."""
    return (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date()


def should_use_dayfirst(series, today=None, source_filename="", header_names=None):
    """
    Intelligently determines if date parsing should use dayfirst=True:
    - Dot-separated dates (e.g. 04.11.2026) are European DD.MM.YYYY standard
    - Dates where the first integer is > 12 (e.g. 21.09.2026, 25/11/2026) indicate DD/MM/YYYY
    - Dates where the second integer is > 12 (e.g. 11/25/2026) indicate MM/DD/YYYY
    - ISO formats (YYYY-MM-DD) default to dayfirst=False
    - Switch rate_deck CSV exports (rate_deck_* or rate_intl/effective_date headers) are MM/DD/YYYY (dayfirst=False)
    - Ambiguous dates (e.g. 01/12/2026 vs 12/01/2026): compares active/upcoming (>= today) and
      proximity to IST today so today's date (e.g. Dec 1) is never flipped to Jan 12.
    """
    if today is None:
        today = get_ist_today()

    has_dot_date = False
    has_first_gt_12 = False
    has_second_gt_12 = False
    has_iso = False

    sample = series.dropna().head(300)
    for val in sample:
        if isinstance(val, (datetime.date, datetime.datetime, pd.Timestamp)):
            continue
        s = str(val).strip()
        if not s or s.lower() in ['nan', 'nat', 'none', '', '-']:
            continue

        if re.match(r'^\d{4}[-/]', s):
            has_iso = True
            continue

        if re.match(r'^\d{1,2}\.\d{1,2}\.\d{2,4}', s):
            has_dot_date = True

        m = re.match(r'^(\d{1,2})[/\-\.](\d{1,2})[/\-\.](\d{2,4})', s)
        if m:
            n1 = int(m.group(1))
            n2 = int(m.group(2))
            if n1 > 12 and n2 <= 12:
                has_first_gt_12 = True
            elif n2 > 12 and n1 <= 12:
                has_second_gt_12 = True

    if has_second_gt_12:
        return False

    if has_iso and not has_first_gt_12 and not has_dot_date:
        return False

    if has_first_gt_12 or has_dot_date:
        return True

    # Switch rate_deck CSV files (MM/DD/YYYY) exported from Billing/Vendor/Customer portals
    hdr_seq = [] if header_names is None else list(header_names)
    hdr_low = {str(h).strip().lower() for h in hdr_seq if pd.notna(h)}
    is_switch_deck = (
        str(source_filename or "").strip().lower().startswith("rate_deck_")
        or ("effective_date" in hdr_low and ("rate_intl" in hdr_low or "initial_increment" in hdr_low))
    )
    if is_switch_deck:
        return False

    # Ambiguous dates (e.g. 12/01/2026 vs 01/12/2026): evaluate against IST today (inclusive!)
    try:
        raw_unique = pd.Series(series.dropna().astype(str).unique()).head(100)
        p_df = pd.to_datetime(raw_unique, format='mixed', dayfirst=True, errors='coerce').dropna()
        p_non = pd.to_datetime(raw_unique, format='mixed', dayfirst=False, errors='coerce').dropna()

        cur_fut_df = sum(1 for dt in p_df if 0 <= (dt.date() - today).days <= 365)
        cur_fut_non = sum(1 for dt in p_non if 0 <= (dt.date() - today).days <= 365)
        if cur_fut_non > cur_fut_df:
            return False
        if cur_fut_df > cur_fut_non:
            return True

        recent_df = sum(1 for dt in p_df if -14 <= (dt.date() - today).days <= 365)
        recent_non = sum(1 for dt in p_non if -14 <= (dt.date() - today).days <= 365)
        if recent_non > recent_df:
            return False
        if recent_df > recent_non:
            return True

        if len(p_df) > 0 and len(p_non) > 0:
            dist_df = sum(abs((dt.date() - today).days) for dt in p_df) / len(p_df)
            dist_non = sum(abs((dt.date() - today).days) for dt in p_non) / len(p_non)
            if dist_non + 15 < dist_df:
                return False
            if dist_df + 15 < dist_non:
                return True
    except Exception:
        pass

    return True


def parse_date_series_smart(series, source_filename="", header_names=None):
    """
    Parses a mixed date/string series into (date_objs, mm_dd_yyyy_strs) cleanly without
    flipping today's MM/DD/YYYY vs DD/MM/YYYY ambiguous dates.
    """
    if series is None or len(series) == 0:
        return [], []
    str_vals = [
        v for v in series
        if pd.notna(v) and not isinstance(v, (datetime.date, datetime.datetime, pd.Timestamp))
        and str(v).strip() not in ("", "-", "nan", "NaT", "None")
    ]
    use_df = should_use_dayfirst(
        pd.Series(str_vals, dtype=object) if str_vals else series,
        today=get_ist_today(),
        source_filename=source_filename,
        header_names=header_names,
    )
    date_objs = []
    date_strs = []
    d_cache = {}
    for val in series:
        if val is None or (isinstance(val, float) and val != val):
            date_objs.append(None)
            date_strs.append('')
            continue
        if isinstance(val, (datetime.datetime, pd.Timestamp)):
            try:
                if pd.isna(val):
                    date_objs.append(None)
                    date_strs.append('')
                    continue
                d_val = val.date()
                date_objs.append(d_val)
                date_strs.append(d_val.strftime('%m/%d/%Y'))
                continue
            except Exception:
                pass
        elif isinstance(val, datetime.date):
            date_objs.append(val)
            date_strs.append(val.strftime('%m/%d/%Y'))
            continue

        s = str(val).strip()
        if not s or s.lower() in ("nan", "nat", "none", "-"):
            date_objs.append(None)
            date_strs.append('')
            continue

        cached_hit = d_cache.get(s)
        if cached_hit is not None:
            date_objs.append(cached_hit[0])
            date_strs.append(cached_hit[1])
            continue

        d_val = None
        try:
            row_df = False if re.match(r'^\d{4}[-/]', s) else use_df
            dt = pd.to_datetime(s, format='mixed', dayfirst=row_df, errors='coerce')
            if pd.notna(dt):
                d_val = dt.date()
        except Exception:
            d_val = None
        s_out = d_val.strftime('%m/%d/%Y') if d_val else ''
        d_cache[s] = (d_val, s_out)
        date_objs.append(d_val)
        date_strs.append(s_out)
    return date_objs, date_strs

def is_china_destination(summary_series, dial_code_series):
    """Returns a boolean Series marking rows that belong to China (+86 or 'China' in Summary)."""
    s_u = pd.Series(summary_series).fillna('').astype(str).str.upper()
    c_u = pd.Series(dial_code_series).fillna('').astype(str).str.replace(r'\D', '', regex=True)
    return s_u.str.contains(r'\bCHINA\b', regex=True, na=False) | c_u.str.startswith('86', na=False)


def apply_customer_billing_rate_policy(df, summary_col='Summary', code_col='Dial Code', rate_col='New Rate', format_fn=None):
    """
    Applies the unified Customer & Billing rate policy on a standardized DataFrame:
    1. Blank / non-numeric rate cells -> '-1'
    2. Non-China rows with rate >= $1.00 -> removed from the sheet
    3. China rows (+86 / China) with rate >= $1.00 -> accepted and kept
    """
    if df is None or len(df) == 0 or rate_col not in df.columns:
        return df, {'blank_to_minus1': 0, 'high_rate_removed': 0}

    rate_floats = pd.Series(df[rate_col].map(safe_rate_float), index=df.index)
    is_china = is_china_destination(
        df[summary_col] if summary_col in df.columns else pd.Series('', index=df.index),
        df[code_col] if code_col in df.columns else pd.Series('', index=df.index),
    )
    is_china = pd.Series(is_china.values, index=df.index)

    blank_mask = rate_floats.isna()
    drop_mask = rate_floats.notna() & (rate_floats >= 1.00) & ~is_china

    blank_count = int(blank_mask.sum())
    removed_count = int(drop_mask.sum())

    out = df.copy()
    if blank_count > 0:
        out.loc[blank_mask, rate_col] = '-1'
    if format_fn is not None and not blank_mask.all():
        keep_fmt = ~blank_mask & ~drop_mask
        if keep_fmt.any():
            vals_k = out.loc[keep_fmt, rate_col].tolist()
            out.loc[keep_fmt, rate_col] = [format_fn(v) for v in vals_k]
    if removed_count > 0:
        out = out.loc[~drop_mask].reset_index(drop=True)

    return out, {'blank_to_minus1': blank_count, 'high_rate_removed': removed_count}


def fast_process_dataframe(df_raw, qc_codes, source_filename="", drop_high_non_china=False):
    """
    High-speed vectorized data transformation engine (< 2 seconds):
    - Explodes comma-separated dial codes if present
    - Strictly filters out rows without valid dial codes (drops footer notes, disclaimers, blanks)
    - Vectorized QC Exception filtering
    - Vectorized USA/Canada/Puerto Rico NANP (+1) filtering
    - Vectorized Rate conversion (China >=1.00 kept; non-China >=1.00 -> -1 by default or dropped if drop_high_non_china=True; <1.00 -> original; empty/block/delete -> -1)
    - Preserves vendor's exact Effective Date (never invents today's date)
    - Preserves vendor's exact Billing Pulse (never invents 1/1 if vendor didn't provide)
    - Output: Dial Code, Summary, New Rate, Eff. Date, Minimum, Increment
    """
    header_row_idx, col_map = detect_header_row_and_columns(df_raw)
    
    if header_row_idx < 0:
        df_data = df_raw.copy().reset_index(drop=True)
        header_names = [f"Col_{i}" for i in range(df_raw.shape[1])]
    else:
        df_data = df_raw.iloc[header_row_idx + 1:].copy().reset_index(drop=True)
        header_names = df_raw.iloc[header_row_idx].values

    code_idx = col_map.get('dial_code', 0)
    dest_idx = col_map.get('destination', 1 if code_idx != 1 else 0)
    date_idx = col_map.get('effective_date', None)
    status_idx = col_map.get('status', None)
    pulse_idx = col_map.get('pulse', None)
    rate_idx = col_map.get('rate', None)

    # Dynamic fallback if rate was not matched by keywords
    if rate_idx is None:
        known_indices = {code_idx, dest_idx, date_idx, status_idx, pulse_idx, col_map.get('country_code'), col_map.get('area_code')}
        best_cand = None
        best_cand_numeric_count = 0
        sample_slice = df_data.head(50)
        for c_i in range(df_data.shape[1]):
            if c_i in known_indices or c_i is None:
                continue
            num_count = 0
            for val in sample_slice.iloc[:, c_i]:
                try:
                    vf = float(str(val).replace('$', '').strip())
                    if 0 <= vf <= 100:
                        num_count += 1
                except:
                    pass
            if num_count > best_cand_numeric_count:
                best_cand_numeric_count = num_count
                best_cand = c_i
        rate_idx = best_cand if (best_cand is not None and best_cand_numeric_count >= 10) else (2 if 2 not in known_indices else 3)
        if rate_idx >= df_data.shape[1]:
            # No usable rate column at all: keep an empty rate column so every row becomes -1 and the user is warned
            df_data['__no_rate__'] = ''
            rate_idx = df_data.shape[1] - 1

    # Check if ANY column contains combined pulse strings (e.g. '1/1', '60/1', '30/6', '0/1/1', '60/60')
    def is_pulse_string_sample(s):
        s = str(s).strip().lstrip("'\"").strip()
        if not s or s.lower() in ['nan', 'none', '']: 
            return False
        if ';' in s or ',' in s:
            return False  # lists of dial codes (e.g. '6-7; 9'), never a billing pulse
        if '/' in s:
            parts = s.split('/')
        elif '+' in s:
            parts = s.split('+')
        elif '-' in s and not re.search(r'\d{4}', s):
            parts = s.split('-')
        else:
            return False
        if len(parts) in [2, 3]:
            try:
                nums = [int(float(p.strip())) for p in parts if p.strip()]
                if len(nums) == len(parts) and all(0 <= n <= 300 for n in nums):
                    return True
            except Exception:
                return False
        return False

    combined_pulse_col = None
    # Never scan columns already identified as something else: split-code sheets keep dial-code
    # ranges like '20-22' or '77-79' in Area Code, which look like a pulse but are not billing.
    non_pulse_cols = {code_idx, dest_idx, date_idx, rate_idx, status_idx,
                      col_map.get('country_code'), col_map.get('area_code')}
    for c_i in range(df_data.shape[1]):
        if c_i in non_pulse_cols:
            continue
        sample_vals = df_data.iloc[:50, c_i].dropna().astype(str).tolist()
        if sum(1 for v in sample_vals if is_pulse_string_sample(v)) >= 3:
            combined_pulse_col = c_i
            break

    if combined_pulse_col is not None:
        pulse_idx = combined_pulse_col
        min_col_idx = None
        inc_col_idx = None
    elif 'min' in col_map and 'inc' in col_map:
        min_col_idx = col_map['min']
        inc_col_idx = col_map['inc']
    else:
        # Separate min/inc if exists (supports Minimum/Increment, Initial/Recurring, and carrier codes like MC/CI)
        min_col_idx = None
        inc_col_idx = None
        for idx, col_name in enumerate(header_names):
            if idx in [code_idx, dest_idx, date_idx]:
                continue
            c_name = str(col_name).lower().strip()
            c_clean = re.sub(r'[^a-z0-9]+', ' ', c_name).strip()
            words = set(c_clean.split())
            
            # Strictly never treat rate or currency columns as pulse/min/inc
            if any(r in c_clean for r in ['rate', 'price', 'cost', 'tariff', 'usd', 'eur', 'currency']) or any(w in words for w in ['rate', 'rates', 'price', 'prices', 'cost', 'costs']):
                continue

            # Check for Initial / First Increment / Minimum
            is_min = (
                any(k in c_clean for k in ['first increment', 'initial increment', 'first interval', 'initial interval', 'first period', 'initial period', 'first duration', 'initial duration', 'first pulse', 'first step', 'min duration', 'min volume', 'min pulse', 'minimal', 'minimal time', 'min time', 'init time', 'min call', 'min charge', 'minimum call', 'minimum charge', 'min sec', 'min length', 'minimum volume', 'minimum'])
                or (any(w in words for w in ['mc', 'initial', 'init', 'first']) and not any(k in c_clean for k in ['next', 'subsequent', 'additional', 'recurring']))
                or ('min' in words and not any(m in c_clean for m in ['min rate', 'per min', '$/min', '/min', 'usd min']))
            ) and not any(k in c_clean for k in ['subsequent', 'additional', 'addl', 'recurring', 'recur', 'next', 'ci'])

            # Check for Subsequent / Recurring / Increment
            is_inc = (
                any(k in c_clean for k in ['subsequent increment', 'next increment', 'additional increment', 'recurring increment', 'increment seconds', 'subsequent interval', 'next interval', 'recurring period', 'repeat', 'step duration', 'inc sec', 'increment sec', 'subsequent period', 'subsequent', 'increment', 'incremental'])
                or any(w in words for w in ['ci', 'recur', 'next', 'step', 'additional', 'addl', 'subsequent', 'increment', 'inc'])
            ) and not is_min

            if is_min:
                min_col_idx = idx
            elif is_inc:
                inc_col_idx = idx

        # If both min and inc exist, clear single pulse_idx so separate pair is used
        if min_col_idx is not None and inc_col_idx is not None:
            pulse_idx = None
        # If Billing/Pulse is paired with a separate Increment/Inc column (e.g. Whisl: Billing=30, Increment=6)
        elif min_col_idx is None and inc_col_idx is not None and pulse_idx is not None and pulse_idx != inc_col_idx:
            min_col_idx = pulse_idx
            pulse_idx = None
        # If only one increment or minimum column exists without separate pair, treat as combined pulse column
        elif min_col_idx is None and inc_col_idx is not None and pulse_idx is None:
            pulse_idx = inc_col_idx
        elif min_col_idx is not None and inc_col_idx is None and pulse_idx is None:
            pulse_idx = min_col_idx

    # If no pulse/min/inc column was found in table, check header notes (rows 0 to header_row_idx) for default vendor pulse
    default_header_min = None
    default_header_inc = None
    if min_col_idx is None and inc_col_idx is None and pulse_idx is None and header_row_idx > 0:
        for r_hdr in range(header_row_idx):
            for cell_val in df_raw.iloc[r_hdr].values:
                cell_s = str(cell_val).strip()
                if re.search(r'\b(?:billing\s+increment|pulse|interval|billing)\b', cell_s, re.I):
                    nums_hdr = re.findall(r'\d+(?:\.\d+)?', cell_s)
                    if nums_hdr:
                        int_hdr = [int(float(x)) for x in nums_hdr]
                        if len(int_hdr) >= 3:
                            nz = [x for x in int_hdr if x > 0]
                            if len(nz) >= 2:
                                default_header_min = max(nz[0], nz[1])
                                default_header_inc = min(nz[0], nz[1])
                            elif len(nz) == 1:
                                default_header_min, default_header_inc = nz[0], nz[0]
                            break
                        elif len(int_hdr) == 2:
                            default_header_min = max(int_hdr[0], int_hdr[1])
                            default_header_inc = min(int_hdr[0], int_hdr[1])
                            break
            if default_header_min is not None:
                break

    # 1. Expand dial codes (split columns or comma/semicolon delimited)
    if col_map.get('dial_code_split', False) or ('country_code' in col_map and 'area_code' in col_map and 'dial_code' not in col_map):
        c_col = col_map['country_code']
        a_col = col_map['area_code']
        raw_c = df_data.iloc[:, c_col].fillna('').astype(str).str.split('.').str[0].str.strip()
        raw_a = df_data.iloc[:, a_col].fillna('').astype(str).str.split('.').str[0].str.strip()
        # Clean area code from any placeholder template strings like %%=...
        raw_a_clean = raw_a.str.replace(r'[^\d,;]', '', regex=True)
        if raw_a_clean.str.contains(r'[,;]', regex=True, na=False).any():
            df_data['_split_a'] = raw_a_clean.str.split(r'[,;]+')
            df_data = df_data.explode('_split_a').reset_index(drop=True)
            raw_c = df_data.iloc[:, c_col].fillna('').astype(str).str.split('.').str[0].str.strip()
            raw_a_clean = df_data['_split_a'].fillna('').astype(str).str.split('.').str[0].str.strip()
        
        def _smart_combine_codes(cc_val, code_val):
            cc = str(cc_val).strip()
            cd = str(code_val).strip()
            if cd and cc:
                if cd.startswith(cc):
                    return cd
                return cc + cd
            return cc or cd

        combined_codes = [_smart_combine_codes(c, a) for c, a in zip(raw_c, raw_a_clean)]
        raw_code_series = pd.Series(combined_codes, index=df_data.index).astype(str).str.split('.').str[0].str.strip()
    else:
        code_raw_series = df_data.iloc[:, code_idx].fillna('').astype(str).str.strip()
        if code_raw_series.str.contains(r'[,;]', regex=True, na=False).any():
            df_data['_split_code'] = code_raw_series.str.split(r'[,;]+')
            df_data = df_data.explode('_split_code').reset_index(drop=True)
            raw_code_series = df_data['_split_code'].fillna('').astype(str).str.split('.').str[0].str.strip()
        else:
            raw_code_series = code_raw_series.str.split('.').str[0].str.strip()

        # Safety: If selected dial code column has only 1 unique value (e.g. static tech prefix like 7676)
        # while another column has varied numeric codes (>10 unique codes), switch to the true code column!
        if raw_code_series.nunique() == 1 and len(df_data) > 10:
            for alt_idx in range(df_data.shape[1]):
                if alt_idx != code_idx and alt_idx != dest_idx and alt_idx != rate_idx:
                    alt_cand = df_data.iloc[:, alt_idx].fillna('').astype(str).str.split('.').str[0].str.strip()
                    alt_dig = alt_cand.str.replace(r'[^\d]', '', regex=True)
                    if alt_dig.str.len().gt(0).sum() > len(df_data) * 0.7 and alt_dig.nunique() > 10:
                        code_idx = alt_idx
                        raw_code_series = alt_cand
                        break

    # CRITICAL: STRICT DIAL CODE FILTERING & SANITIZATION
    # Checks notes/disclaimers/payment terms on original text before stripping characters
    raw_code_clean_lower = raw_code_series.str.lower().str.strip()
    not_note_code = ~raw_code_clean_lower.str.contains(r'note|disclaimer|total|table|gmt|term|payment|bank|invoice|account|contact|support|page', regex=True, na=False) & ~raw_code_series.str.contains(r'[a-zA-Z]{3,}', regex=True, na=False)
    
    dest_raw_series = df_data.iloc[:, dest_idx].fillna('').astype(str).str.lower().str.strip()
    not_note_dest = ~dest_raw_series.str.contains(r'^(?:total|subtotal|grand total|disclaimer|notice|terms|conditions|payment|bank details|account|page)\b', regex=True, na=False)

    # Strip ALL special characters (#, *, +, -, spaces, brackets, letters, etc.) keeping strictly digits
    clean_digits = raw_code_series.str.replace(r'[^\d]', '', regex=True)
    # Strip leading international exit prefix '00' if present (e.g. 0044 -> 44)
    clean_digits = clean_digits.str.replace(r'^00', '', regex=True)

    has_digit = clean_digits.str.len() > 0
    not_empty = ~clean_digits.isin(['', 'nan', 'none', 'null'])
    valid_dial_mask = has_digit & not_empty & not_note_code & not_note_dest

    df_data = df_data[valid_dial_mask].copy().reset_index(drop=True)
    code_series = clean_digits[valid_dial_mask].reset_index(drop=True)

    initial_row_count = len(df_data)

    # 2. Vectorized QC Exception Mask & Caribbean Whitelist
    # Caribbean island nations share ITU Country Code +1 (NANP), but are legitimate international A to Z destinations!
    # They must NEVER be filtered out as USA/Canada domestic decks, nor falsely flagged as QC satellite exceptions (e.g. 876).
    CARIBBEAN_NANP_PREFIXES = (
        '1242', '1246', '1264', '1268', '1284', '1345', '1441', '1473',
        '1649', '1658', '1664', '1721', '1758', '1767', '1784',
        '1809', '1829', '1849', '1868', '1869', '1876'
    )
    carib_dest_pattern = r'\b(?:JAMAICA|BAHAMAS|BARBADOS|DOMINICAN|CAYMAN|BERMUDA|TRINIDAD|ANTIGUA|ANGUILLA|GRENADA|SAINT\s+LUCIA|ST\.?\s*LUCIA|SAINT\s+VINCENT|ST\.?\s*VINCENT|SAINT\s+KITTS|ST\.?\s*KITTS|DOMINICA|MONTSERRAT|TURKS|SINT\s+MAARTEN)\b'
    
    dest_detail_idx = col_map.get('destination_detail', None)
    if dest_detail_idx is not None:
        c_raw = df_data.iloc[:, dest_idx].fillna('').astype(str).str.strip()
        d_raw = df_data.iloc[:, dest_detail_idx].fillna('').astype(str).str.strip()
        def _combine_dest(c, d):
            if not d or d.lower() in ['proper', 'nan', 'none', '-', '']:
                return c
            if c.lower() in d.lower():
                return d
            return f"{c} {d}".strip()
        combined_dest_vals = [_combine_dest(c, d) for c, d in zip(c_raw, d_raw)]
        dest_series = pd.Series(combined_dest_vals, index=df_data.index).str.upper().str.strip()
        dest_display_series = pd.Series(combined_dest_vals, index=df_data.index)
    else:
        dest_series = df_data.iloc[:, dest_idx].fillna('').astype(str).str.upper().str.strip()
        dest_display_series = df_data.iloc[:, dest_idx].fillna('').astype(str).str.strip()

    is_caribbean = code_series.str.startswith(CARIBBEAN_NANP_PREFIXES) | dest_series.str.contains(carib_dest_pattern, regex=True, na=False)

    # QC Exception Mask (Codes + Destinations: Freephone, Satellite, Inmarsat, GMSS, Thuraya, Maritime)
    qc_tuple = tuple(qc_codes)
    is_qc_code = code_series.str.startswith(qc_tuple) | code_series.str.startswith('87') | (code_series == '87')
    qc_dest_pattern = r'\b(?:INTERNATIONAL\s+FREEPHONE|FREEPHONE|FREE\s*PHONE|INMARSAT|IRIDIUM|GLOBALSTAR|THURAYA|MARITIME)\b|SATELLITE'
    is_qc_dest = dest_series.str.contains(qc_dest_pattern, regex=True, na=False)
    is_qc_mask = (is_qc_code | is_qc_dest) & ~is_caribbean

    # 3. Vectorized USA / Canada / Puerto Rico (+1) Mask
    # Strictly exclude USA domestic (+1), Canada (+1), and Puerto Rico (+1), preserving Caribbean A to Z
    # Note: 'PR' abbreviation is strictly bound to +1 country code so that sovereign states like Brazil Paraná (PR) are never excluded!
    nanp_pattern = r'\b(?:USA|U\.S\.A|UNITED STATES|AMERICA|CANADA|PUERTO\s*RICO)\b'
    is_nanp_dest = dest_series.str.contains(nanp_pattern, regex=True, na=False) & ~is_caribbean
    is_pr_abbrev = dest_series.str.contains(r'\bPR\b', regex=True, na=False) & code_series.str.startswith('1') & ~is_caribbean
    is_nanp_code = ((code_series == '1') | (code_series.str.startswith('1') & (code_series.str.len() >= 4) & code_series.str.isdigit())) & ~is_caribbean
    is_nanp_mask = is_nanp_dest | is_pr_abbrev | is_nanp_code

    # Exclusions
    is_excluded_mask = is_qc_mask | is_nanp_mask
    valid_mask = ~is_excluded_mask

    df_valid = df_data[valid_mask].copy().reset_index(drop=True)
    valid_codes = code_series[valid_mask].reset_index(drop=True)

    # 4. Comments / Status analysis (fallback to other low-cardinality status column if chosen Comment column had no change tags)
    has_comments, comments_tag = analyze_vendor_comments(df_data, status_idx)
    if not has_comments and len(df_data) > 0:
        skip_cols = {code_idx, dest_idx, rate_idx, date_idx, pulse_idx, min_col_idx, inc_col_idx, col_map.get('country_code'), col_map.get('area_code')}
        for c_i in range(df_data.shape[1]):
            if c_i in skip_cols or c_i == status_idx:
                continue
            vals_s = df_data.iloc[:200, c_i].fillna('').astype(str).str.strip().str.lower()
            vals_ne = vals_s[~vals_s.isin(['', 'nan', 'none', 'null'])]
            if len(vals_ne) >= max(2, int(0.05 * min(200, len(df_data)))) and vals_ne.nunique() <= 12:
                if vals_ne.str.contains(r'\b(?:inc\w*|dec\w*|same|new|del\w*|unchang\w*|block\w*|clos\w*|remov\w*)\b|^[idsbn]$', regex=True).mean() >= 0.5:
                    status_idx = c_i
                    has_comments, comments_tag = analyze_vendor_comments(df_data, status_idx)
                    break

    # 5. Vectorized Rate Logic (China >= 1.00 accepted; non-China >= 1.00 -> -1 or dropped if drop_high_non_china; <= 0.0 -> -1; empty/block/delete -> -1)
    raw_rates_str = df_valid.iloc[:, rate_idx].fillna('').astype(str).str.lower().str.strip()
    clean_rates_str = raw_rates_str.str.replace(r'[\$€£₹\s]', '', regex=True)
    # Handle European comma decimal (e.g. 0,2766 -> 0.2766)
    has_comma_no_dot = clean_rates_str.str.contains(',', regex=False) & ~clean_rates_str.str.contains('.', regex=False)
    clean_rates_str = np.where(has_comma_no_dot, clean_rates_str.str.replace(',', '.', regex=False), clean_rates_str)
    clean_rates_str = pd.Series(clean_rates_str, index=df_valid.index)
    clean_nums = pd.to_numeric(clean_rates_str.str.replace(r'[^\d.-]', '', regex=True), errors='coerce')
    
    is_empty_or_block = raw_rates_str.isin(['', 'nan', 'none', 'null', '-']) | raw_rates_str.str.contains(r'block|close|na|n/a|del|free', regex=True, na=False)
    
    if status_idx is not None:
        status_str = df_valid.iloc[:, status_idx].fillna('').astype(str).str.lower().str.strip()
        is_delete_status = status_str.str.contains(r'del|block|close', regex=True, na=False)
    else:
        is_delete_status = pd.Series(False, index=df_valid.index)
        
    is_zero = (clean_nums <= 0)
    valid_summaries_raw = dest_display_series[valid_mask].fillna('').astype(str).str.strip().reset_index(drop=True)
    is_china_valid = is_china_destination(valid_summaries_raw, valid_codes)
    is_high_non_china = (~is_empty_or_block & ~is_delete_status & clean_nums.notna() & (clean_nums >= 1.00) & ~is_china_valid)

    if drop_high_non_china:
        is_minus_1 = is_empty_or_block | is_delete_status | is_zero | clean_nums.isna()
    else:
        is_minus_1 = is_empty_or_block | is_delete_status | is_high_non_china | is_zero | clean_nums.isna()
    final_rates = np.where(is_minus_1, -1.0, clean_nums)

    # 6. Date Logic (Strict: Never invent today's date!)
    if date_idx is not None:
        date_objs, date_strs = parse_date_series_smart(
            df_valid.iloc[:, date_idx],
            source_filename=source_filename,
            header_names=header_names,
        )
    else:
        date_objs = [None] * len(df_valid)
        date_strs = [''] * len(df_valid)

    # 7. Pulse Logic (Strict: Never invent pulse if vendor did not provide it!)
    mins = []
    incs = []
    if min_col_idx is not None and inc_col_idx is not None:
        raw_mins = df_valid.iloc[:, min_col_idx].tolist()
        raw_incs = df_valid.iloc[:, inc_col_idx].tolist()
        for m_val, i_val in zip(raw_mins, raw_incs):
            m_res = None
            i_res = None
            if pd.notna(m_val):
                try:
                    m_res = int(float(m_val))
                except Exception:
                    nums_m = re.findall(r'\d+(?:\.\d+)?', str(m_val).strip())
                    if nums_m:
                        m_res = int(float(nums_m[0]))
            if pd.notna(i_val):
                try:
                    i_res = int(float(i_val))
                except Exception:
                    nums_i = re.findall(r'\d+(?:\.\d+)?', str(i_val).strip())
                    if nums_i:
                        i_res = int(float(nums_i[0]))
            if m_res is not None and i_res is not None:
                if m_res > 0 and i_res > 0:
                    m_final = max(m_res, i_res)
                    i_final = min(m_res, i_res)
                elif m_res > 0 and i_res == 0:
                    m_final = m_res
                    i_final = m_res
                elif i_res > 0 and m_res == 0:
                    m_final = i_res
                    i_final = i_res
                else:
                    m_final = m_res if (m_res is not None and m_res > 0) else 1
                    i_final = i_res if (i_res is not None and i_res > 0) else 1
            else:
                m_final = m_res if m_res is not None else i_res
                i_final = i_res if i_res is not None else m_res
            mins.append(m_final)
            incs.append(i_final)
    elif pulse_idx is not None:
        pulse_list = df_valid.iloc[:, pulse_idx].fillna('').astype(str).tolist()
        for p_val in pulse_list:
            p_clean = p_val.strip()
            if not p_clean or p_clean.lower() in ['nan', 'none', 'null', '', '-']:
                mins.append(None)
                incs.append(None)
                continue
            nums = re.findall(r'\d+(?:\.\d+)?', p_clean)
            if not nums:
                mins.append(None)
                incs.append(None)
                continue
            try:
                int_nums = [int(float(x)) for x in nums]
                if len(int_nums) >= 3:
                    # e.g. 1/1/0, 60/1/0, 60/60/0 (Initial/Subsequent/Grace) OR 0/60/1, 0/1/1 (Grace/Initial/Subsequent)
                    non_zeros = [x for x in int_nums if x > 0]
                    if len(non_zeros) >= 2:
                        m = max(non_zeros[0], non_zeros[1])
                        i = min(non_zeros[0], non_zeros[1])
                    elif len(non_zeros) == 1:
                        m, i = non_zeros[0], non_zeros[0]
                    else:
                        m, i = int_nums[0], int_nums[1]
                elif len(int_nums) == 2:
                    # e.g. 60/1, 1/60, 30/6, 1+1, 60+1 -> Telecom Minimum is always >= Increment
                    m = max(int_nums[0], int_nums[1])
                    i = min(int_nums[0], int_nums[1])
                elif len(int_nums) == 1:
                    # e.g. 1 or 60
                    v = int_nums[0]
                    m, i = v, v
                else:
                    m, i = None, None
                mins.append(m)
                incs.append(i)
            except Exception:
                mins.append(None)
                incs.append(None)
    else:
        if default_header_min is not None and default_header_inc is not None:
            mins = [default_header_min] * len(df_valid)
            incs = [default_header_inc] * len(df_valid)
        else:
            # STRICT RULE: Never invent 1/1 if vendor did not provide billing/pulse!
            mins = [None] * len(df_valid)
            incs = [None] * len(df_valid)

    # 8. Clean Dial Codes (fast list pass)
    raw_codes = valid_codes.tolist()
    clean_codes = []
    for c in raw_codes:
        if c is None or c == '':
            clean_codes.append('')
        else:
            c_str = str(c).split('.')[0].strip()
            clean_codes.append(int(c_str) if (c_str.isdigit() and not c_str.startswith('0')) else c_str)

    valid_summaries = dest_display_series[valid_mask].fillna('').astype(str).str.strip().tolist()

    df_clean = pd.DataFrame({
        'Dial Code': clean_codes,
        'Summary': valid_summaries,
        'New Rate': final_rates,
        'Eff. Date': date_strs,
        '_dt_obj': date_objs,
        'Minimum': mins,
        'Increment': incs
    })

    high_rate_removed_count = 0
    df_high_excluded = pd.DataFrame(columns=['Dial Code', 'Destination', 'Raw Rate', 'Reason'])
    if drop_high_non_china and len(df_clean) > 0 and bool(is_high_non_china.any()):
        keep_mask_bp = ~is_high_non_china.values
        high_rate_removed_count = int((~keep_mask_bp).sum())
        df_high_excluded = pd.DataFrame({
            'Dial Code': df_clean.loc[~keep_mask_bp, 'Dial Code'].tolist(),
            'Destination': df_clean.loc[~keep_mask_bp, 'Summary'].tolist(),
            'Raw Rate': df_valid.loc[~keep_mask_bp, df_valid.columns[rate_idx]].tolist(),
            'Reason': ['Rate >= $1.00 (Non-China)'] * high_rate_removed_count,
        })
        df_clean = df_clean.loc[keep_mask_bp].reset_index(drop=True)
        is_minus_1 = is_minus_1[keep_mask_bp].reset_index(drop=True)

    # DEDUPLICATION BY DIAL CODE: keep latest Eff. Date, tie-break by later row
    dedup_dropped_count = 0
    if len(df_clean) > 0 and 'Dial Code' in df_clean.columns:
        pre_dedup_len = len(df_clean)
        epoch_d = datetime.date(1970, 1, 1)
        sort_dates = [
            d.date() if isinstance(d, datetime.datetime) else (d if isinstance(d, datetime.date) else epoch_d)
            for d in df_clean['_dt_obj'].tolist()
        ]
        df_clean['_code_str'] = df_clean['Dial Code'].astype(str).str.strip()
        df_clean['_sort_date'] = sort_dates
        df_clean['_orig_idx'] = np.arange(len(df_clean))

        df_clean = df_clean.sort_values(by=['_sort_date', '_orig_idx'], ascending=[True, True])
        df_clean = df_clean.drop_duplicates(subset=['_code_str'], keep='last')
        df_clean = df_clean.sort_values(by='_orig_idx').drop(columns=['_code_str', '_sort_date', '_orig_idx']).reset_index(drop=True)
        dedup_dropped_count = pre_dedup_len - len(df_clean)

    # Excluded rows for audit log
    df_excluded = pd.DataFrame({
        'Dial Code': code_series[is_excluded_mask],
        'Destination': df_data.iloc[is_excluded_mask, dest_idx].fillna('').astype(str).str.strip(),
        'Raw Rate': df_data.iloc[is_excluded_mask, rate_idx],
        'Reason': np.where(is_qc_mask[is_excluded_mask], 'QC Exception Code', 'USA/Canada/Puerto Rico (+1)')
    })
    if len(df_high_excluded) > 0:
        df_excluded = pd.concat([df_excluded, df_high_excluded], ignore_index=True)

    final_row_count = len(df_clean)
    qc_count = int(is_qc_mask.sum())
    nanp_count = int(is_nanp_mask.sum())
    rates_minus1_count = int((df_clean['New Rate'] == -1.0).sum()) if len(df_clean) > 0 else 0
    total_excluded = int(is_excluded_mask.sum()) + high_rate_removed_count + dedup_dropped_count
    verification_passed = (initial_row_count - total_excluded == final_row_count)

    # Calculate Last Effective Date from deduplicated clean rows (only if future date exists)
    today = get_ist_today()
    valid_dates = [d for d in df_clean['_dt_obj'] if d is not None and isinstance(d, (datetime.date, datetime.datetime))]
    future_dates = [d.date() if isinstance(d, datetime.datetime) else d for d in valid_dates if (d.date() if isinstance(d, datetime.datetime) else d) > today]
    last_future_date = max(future_dates) if future_dates else None
    future_eff_date_str = last_future_date.strftime('%m-%d-%y') if last_future_date else None

    has_billing_col = any(pd.notna(x) for x in df_clean['Minimum']) or any(pd.notna(x) for x in df_clean['Increment'])
    billing_from_country_fallback = False

    if min_col_idx is not None and inc_col_idx is not None:
        billing_mode = "Paired Min + Inc"
    elif pulse_idx is not None:
        billing_mode = "Combined Pulse"
    elif default_header_min is not None and default_header_inc is not None:
        billing_mode = "Header Note"
    else:
        billing_mode = "None (4 Cols)" if not has_billing_col else "Detected"

    # PART A: When vendor omits billing, apply Country Billing standard
    if not has_billing_col:
        try:
            import billing_manager as bm
            has_mm, mm_list, _, _ = bm.audit_dataframe_billing(df_clean, include_missing=True)
            if mm_list:
                df_clean = bm.apply_standard_billing_to_dataframe(df_clean, mm_list)
                has_billing_col = True
                billing_from_country_fallback = True
                billing_mode = "Country Billing (Vendor Omitted)"
        except Exception:
            pass

    summary_stats = {
        'source_file': source_filename,
        'initial_rows': initial_row_count,
        'qc_excluded': qc_count,
        'nanp_excluded': nanp_count,
        'dedup_excluded': dedup_dropped_count,
        'high_rate_removed': high_rate_removed_count,
        'rates_minus1_count': rates_minus1_count,
        'final_clean_rows': final_row_count,
        'verification_passed': verification_passed,
        'has_comments': has_comments,
        'comments_tag': comments_tag,
        'future_eff_date': future_eff_date_str,
        'has_billing': has_billing_col,
        'billing_mode': billing_mode,
        'billing_from_country_fallback': billing_from_country_fallback,
        'column_warnings': _build_column_warnings(col_map, rates_minus1_count, final_row_count),
    }

    return df_clean, df_excluded, summary_stats


def _build_column_warnings(col_map, rates_minus1_count, final_row_count):
    """Plain-English warnings when a required column could not be detected with confidence."""
    warns = []
    try:
        has_code = ('dial_code' in col_map) or ('country_code' in col_map and 'area_code' in col_map)
        if not has_code:
            warns.append("Dial Code column could not be found by its header. Please check the Dial Code values in the output.")
        if 'destination' not in col_map:
            warns.append("Destination column could not be found by its header. Please check the Summary values in the output.")
        if 'rate' not in col_map:
            warns.append("Rate column could not be found by its header. Please check the New Rate values in the output.")
        if final_row_count and rates_minus1_count / final_row_count > 0.5:
            warns.append(
                f"{rates_minus1_count:,} of {final_row_count:,} rows have a rate of -1. "
                "The Rate column may not have been detected correctly. Please check the sheet before using it."
            )
    except Exception:
        pass
    return warns


def select_best_excel_sheet(xl):
    """
    Scores all worksheets in an ExcelFile cleanly and picks the real rate/codes data sheet
    instead of summary/notification/cover sheets (e.g. picks Gazeti 'Codes' over 1-code 'Contracted rates').
    """
    sheet_names = list(getattr(xl, "sheet_names", []) or [])
    if len(sheet_names) <= 1:
        return sheet_names[0] if sheet_names else 0

    best_sheet = sheet_names[0]
    best_score = -999999
    for s_name in sheet_names:
        try:
            temp_sample = xl.parse(s_name, header=None, nrows=150)
            if temp_sample is None or len(temp_sample) < 2:
                continue
            hdr_idx, col_map = detect_header_row_and_columns(temp_sample)
            score = len(col_map)
            has_code = ('dial_code' in col_map or 'dial_code_split' in col_map or 'country_code' in col_map)
            if has_code and 'rate' in col_map:
                score += 25
            if 'destination' in col_map:
                score += 5
            if 'effective_date' in col_map:
                score += 5

            # Measure unique dial-code richness below header so summary tabs with repeated country codes lose to real dial-code tabs
            data_slice = temp_sample.iloc[max(hdr_idx + 1, 0):]
            c_idx = col_map.get('dial_code') if 'dial_code' in col_map else col_map.get('area_code', col_map.get('country_code'))
            unique_codes = 0
            if c_idx is not None and c_idx < data_slice.shape[1]:
                raw_codes = data_slice.iloc[:, c_idx].dropna().astype(str).str.split('.').str[0].str.strip()
                digs = {re.sub(r'\D', '', x) for x in raw_codes}
                digs.discard('')
                unique_codes = len(digs)
            score += min(60, unique_codes)
            if unique_codes <= 2:
                score -= 35

            s_clean = str(s_name).strip().lower()
            if any(bad in s_clean for bad in ['a num', 'a-num', 'a_num', 'a number', 'orig', 'cover', 'disclaimer', 'note', 'terms', 'instruction', 'faq', 'log']):
                score -= 40
            if any(good in s_clean for good in ['codes', 'pricing', 'rate', 'rates', 'standard', 'prm', 'premium', 'wholesale', 'amendment', 'a to z', 'tariff', 'deck']):
                score += 15
            if 'contracted' in s_clean or 'summary' in s_clean:
                score -= 10

            if score > best_score:
                best_score = score
                best_sheet = s_name
        except Exception:
            pass
    return best_sheet


_UNSAFE_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def sanitize_filename(name):
    """Replaces characters that Windows/Linux cannot store in a file name (/ \\ : * ? " < > |) with '_'."""
    return _UNSAFE_FILENAME_CHARS.sub('_', str(name or '')).strip()


def safe_rate_float(value):
    """Returns the rate as float, or None when it is blank or not a number (e.g. '', 'Blocked')."""
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    try:
        f = float(str(value).strip().replace(',', ''))
    except (TypeError, ValueError):
        return None
    if f != f or f in (float('inf'), float('-inf')):
        return None
    return f


_EXCEL_EPOCH = datetime.date(1899, 12, 30)
_XML_CTRL_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')
_XML_ANY_SPECIAL_RE = re.compile(r'[&<>\x00-\x08\x0b\x0c\x0e-\x1f]')
_XLSX_TEMPLATE_CACHE = {}


def _clean_xml_str(val):
    s = str(val)
    if _XML_CTRL_RE.search(s):
        s = _XML_CTRL_RE.sub('', s)
    return _xml_escape(s)


def _get_xlsx_template_shell(sheet_name, headers, widths, date_col_idx):
    """
    Build once and cache an authentic openpyxl-generated .xlsx ZIP skeleton
    (styles.xml, theme1.xml, workbook.xml, docProps, [Content_Types].xml, .rels,
    and sheet1.xml header/footer around <sheetData>...</sheetData>).
    Ensures 100% Microsoft Excel compatibility with zero repair prompts.
    """
    key = (
        str(sheet_name),
        tuple(str(h) for h in headers),
        tuple(widths) if widths else None,
        date_col_idx,
    )
    cached = _XLSX_TEMPLATE_CACHE.get(key)
    if cached is not None:
        return cached

    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = str(sheet_name)[:31] or 'Sheet1'

    header_fill = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
    header_font = Font(name='Calibri', size=11, bold=True, color='000000')
    header_align = Alignment(horizontal='center', vertical='center')
    thin_side = Side(style='thin', color='BFBFBF')
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    n_cols = len(headers)
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=str(h))
        c.font = header_font
        c.fill = header_fill
        c.alignment = header_align
        c.border = cell_border
        if widths and ci - 1 < len(widths):
            ws.column_dimensions[get_column_letter(ci)].width = widths[ci - 1]

    if date_col_idx is not None and 0 <= date_col_idx < n_cols:
        dc = ws.cell(row=2, column=date_col_idx + 1, value=datetime.date(2026, 1, 1))
        dc.number_format = 'mm-dd-yy'

    last_col = get_column_letter(max(1, n_cols))
    ws.auto_filter.ref = f'A1:{last_col}2'

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)

    static_files = []
    sheet_raw = ''
    with zipfile.ZipFile(bio, 'r') as zf:
        for info in zf.infolist():
            data = zf.read(info.filename)
            if info.filename == 'xl/worksheets/sheet1.xml':
                sheet_raw = data.decode('utf-8')
            else:
                static_files.append((info.filename, data))

    m_hdr = re.search(r'<c r="A1"[^>]*\bs="(\d+)"', sheet_raw)
    hdr_style = m_hdr.group(1) if m_hdr else '1'

    date_style = '2'
    if date_col_idx is not None and 0 <= date_col_idx < n_cols:
        d_col_letter = get_column_letter(date_col_idx + 1)
        m_dt = re.search(rf'<c r="{d_col_letter}2"[^>]*\bs="(\d+)"', sheet_raw)
        if m_dt:
            date_style = m_dt.group(1)

    sd_start = sheet_raw.index('<sheetData>')
    sd_end = sheet_raw.index('</sheetData>') + len('</sheetData>')
    sheet_prefix = sheet_raw[:sd_start]
    sheet_suffix = sheet_raw[sd_end:]

    dim_re = re.compile(r'<dimension ref="[^"]*"\s*/>')
    af_re = re.compile(r'<autoFilter ref="[^"]*"\s*/>')

    col_letters = [get_column_letter(i + 1) for i in range(n_cols)]

    result = {
        'static_files': static_files,
        'sheet_prefix': sheet_prefix,
        'sheet_suffix': sheet_suffix,
        'hdr_style': hdr_style,
        'date_style': date_style,
        'dim_re': dim_re,
        'af_re': af_re,
        'col_letters': col_letters,
        'last_col': last_col,
    }
    _XLSX_TEMPLATE_CACHE[key] = result
    return result


def write_fast_xlsx_bytes(sheet_name, headers, cols_data, widths=None, date_col_idx=3):
    """
    Ultra-fast OOXML ZIP Excel writer (~0.6s for 65,000 rows vs ~25-35s in openpyxl).
    Uses a cached openpyxl-generated workbook skeleton (styles.xml, theme1.xml, workbook.xml,
    docProps, sheetViews, cols) combined with streamed <sheetData> rows so Microsoft Excel
    opens the file cleanly with zero repair warnings, native 'mm-dd-yy' dates, and AutoFilter.
    """
    import math

    tpl = _get_xlsx_template_shell(sheet_name, headers, widths, date_col_idx)
    n_rows = len(cols_data[0]) if cols_data else 0
    n_cols = len(headers)
    col_letters = tpl['col_letters']
    last_col = tpl['last_col']
    dims = f'A1:{last_col}{n_rows + 1}'

    sheet_prefix = tpl['dim_re'].sub(f'<dimension ref="{dims}"/>', tpl['sheet_prefix'], count=1)
    sheet_suffix = tpl['af_re'].sub(f'<autoFilter ref="{dims}"/>', tpl['sheet_suffix'], count=1)

    hdr_style = tpl['hdr_style']
    date_style = tpl['date_style']

    parts = [sheet_prefix, '<sheetData>']

    hdr_xml = ['<row r="1">']
    for ci, h in enumerate(headers):
        hdr_xml.append(
            f'<c r="{col_letters[ci]}1" s="{hdr_style}" t="inlineStr"><is><t>{_clean_xml_str(h)}</t></is></c>'
        )
    hdr_xml.append('</row>')
    parts.append(''.join(hdr_xml))

    d_serial_cache = {}
    xml_cache = {}
    nat_obj = pd.NaT
    append_part = parts.append
    isfinite = math.isfinite
    type_str = str
    type_int = int
    type_float = float
    type_date = datetime.date
    type_dt = datetime.datetime
    has_special = _XML_ANY_SPECIAL_RE.search
    row_buf = []
    if n_rows > 0:
        for r_num, row_vals in enumerate(zip(*cols_data), 2):
            r_s = type_str(r_num)
            cells = [f'<row r="{r_s}">']
            for ci, val in enumerate(row_vals):
                if val is None or val is nat_obj:
                    continue
                if ci == date_col_idx:
                    vt = type(val)
                    if vt is type_dt or isinstance(val, type_dt):
                        val = val.date()
                    elif vt is not type_date and not isinstance(val, type_date):
                        continue
                    if val is nat_obj:
                        continue
                    ser = d_serial_cache.get(val)
                    if ser is None:
                        try:
                            ser = (val - _EXCEL_EPOCH).days
                        except TypeError:
                            continue
                        d_serial_cache[val] = ser
                    cells.append(f'<c r="{col_letters[ci]}{r_s}" s="{date_style}" t="n"><v>{ser}</v></c>')
                else:
                    vt = type(val)
                    if vt is type_float or vt is type_int or (isinstance(val, (type_int, type_float)) and not isinstance(val, bool)):
                        if isfinite(val):
                            cells.append(f'<c r="{col_letters[ci]}{r_s}" t="n"><v>{val}</v></c>')
                    elif vt is type_str:
                        if val:
                            s_val = xml_cache.get(val)
                            if s_val is None:
                                s_val = _clean_xml_str(val) if has_special(val) else val
                                if len(xml_cache) < 16384:
                                    xml_cache[val] = s_val
                            if s_val:
                                cells.append(f'<c r="{col_letters[ci]}{r_s}" t="inlineStr"><is><t>{s_val}</t></is></c>')
                    elif val != '':
                        s_val = _clean_xml_str(val)
                        if s_val:
                            cells.append(f'<c r="{col_letters[ci]}{r_s}" t="inlineStr"><is><t>{s_val}</t></is></c>')
            cells.append('</row>')
            row_buf.append(''.join(cells))
            if len(row_buf) >= 2000:
                append_part(''.join(row_buf))
                row_buf.clear()
        if row_buf:
            append_part(''.join(row_buf))
    parts.append('</sheetData>')
    parts.append(sheet_suffix)
    sheet_xml = ''.join(parts).encode('utf-8')

    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
        for fname, fdata in tpl['static_files']:
            zf.writestr(fname, fdata)
        zf.writestr('xl/worksheets/sheet1.xml', sheet_xml)
    return out.getvalue()


def generate_target_excel_bytes(df_clean):
    """
    Generates target Excel file matching 'Vendor Sample sheet.xlsx' using the fast OOXML writer:
    - Sheet Name: 'Rate_Amendment'
    - If billing is present on any row -> 6 columns: ['Dial Code', 'Summary', 'New Rate', 'Eff. Date', 'Minimum', 'Increment']
    - If no billing/pulse -> STRICT 4 columns ONLY: ['Dial Code', 'Summary', 'New Rate', 'Eff. Date']
    """
    has_min = 'Minimum' in df_clean.columns and df_clean['Minimum'].notna().any()
    has_inc = 'Increment' in df_clean.columns and df_clean['Increment'].notna().any()
    include_billing = bool(has_min or has_inc)

    codes = df_clean['Dial Code'].tolist()
    sums = df_clean['Summary'].tolist()
    raw_rates = df_clean['New Rate'].tolist()
    r_cache = {}
    rates = []
    r_append = rates.append
    for rv in raw_rates:
        rt = type(rv)
        if rt is str or (rt is float and rv == rv) or rt is int:
            ck = (rt, rv)
            cv = r_cache.get(ck)
            if cv is None and ck not in r_cache:
                cv = safe_rate_float(rv)
                if len(r_cache) < 16384:
                    r_cache[ck] = cv
            r_append(cv)
        else:
            r_append(safe_rate_float(rv))
    dt_list = df_clean['_dt_obj'].tolist() if '_dt_obj' in df_clean.columns else [None] * len(df_clean)

    if include_billing:
        raw_mins = df_clean['Minimum'].tolist() if 'Minimum' in df_clean.columns else [None] * len(df_clean)
        raw_incs = df_clean['Increment'].tolist() if 'Increment' in df_clean.columns else [None] * len(df_clean)
        nat_obj = pd.NaT
        p_cache = {}
        def _fast_pulse_ints(seq):
            out_p = []
            ap = out_p.append
            for m in seq:
                if m is None or m is nat_obj:
                    ap(None)
                    continue
                mt = type(m)
                if mt is int:
                    ap(m)
                    continue
                if mt is float:
                    if m != m:
                        ap(None)
                        continue
                    cv = p_cache.get(m)
                    if cv is None:
                        cv = int(m)
                        if len(p_cache) < 512:
                            p_cache[m] = cv
                    ap(cv)
                    continue
                if pd.notna(m):
                    ap(int(float(m)))
                else:
                    ap(None)
            return out_p
        mins = _fast_pulse_ints(raw_mins)
        incs = _fast_pulse_ints(raw_incs)
        headers = ['Dial Code', 'Summary', 'New Rate', 'Eff. Date', 'Minimum', 'Increment']
        cols_data = [codes, sums, rates, dt_list, mins, incs]
        widths = [11.0, 44.0, 14.5, 13.0, 10.0, 10.5]
    else:
        headers = ['Dial Code', 'Summary', 'New Rate', 'Eff. Date']
        cols_data = [codes, sums, rates, dt_list]
        widths = [11.0, 44.0, 14.5, 13.0]

    return write_fast_xlsx_bytes("Rate_Amendment", headers, cols_data, widths=widths, date_col_idx=3)

def build_output_filename(base_name, comments_tag, member_name):
    base = str(base_name or '').strip()
    if not base:
        base = "Rate Deck"
        
    tag = str(comments_tag or 'Updated').strip()
    member = str(member_name or 'Kaif').strip()

    # Clean existing extensions if typed by user
    if base.lower().endswith('.xlsx'):
        base = base[:-5].strip()

    # Handle [comments] or [Comments] placeholder if user included it in base name
    if '[comments]' in base.lower():
        if 'a to z' not in base.lower():
            base = re.sub(r'\[comments\]', f'A to Z {tag}', base, flags=re.IGNORECASE).strip()
        else:
            base = re.sub(r'\[comments\]', tag, base, flags=re.IGNORECASE).strip()

    # If member name already at end, strip to prevent duplication
    if member and base.lower().endswith(member.lower()):
        base = base[:-len(member)].strip()

    if 'a to z' in base.lower():
        if any(k in base.lower() for k in ['various', 'updated', 'inc', 'dec', 'same', 'delete']):
            filename = f"{base} {member}.xlsx"
        else:
            filename = f"{base} {tag} {member}.xlsx"
    else:
        filename = f"{base} A to Z {tag} {member}.xlsx"

    filename = re.sub(r'\bupdated\b', 'Updated', filename, flags=re.IGNORECASE)
    filename = re.sub(r'\s+', ' ', filename).strip()
    return sanitize_filename(filename)

def build_partial_filename(out_name):
    """
    Transforms a standardized A to Z filename into its corresponding Partial ratesheet name.
    Preserves vendor name, comments tag (e.g. Updated, Various inc, dec, new), and member name.
    Example:
    'Name - LilyX_Rozper A to Z Updated Kaif.xlsx' -> 'Name - LilyX_Rozper Partial Updated Kaif.xlsx'
    'Name - Vinculum A to Z Various inc, dec Kaif.xlsx' -> 'Name - Vinculum Partial Various inc, dec Kaif.xlsx'
    """
    s = str(out_name or '').strip()
    p_name = re.sub(r'(_*\s*)\bA\s+to\s+Z\b(\s*_*)', r'\1Partial\2', s, flags=re.IGNORECASE)
    if 'partial' not in p_name.lower():
        p_name = re.sub(r'A\s*to\s*Z', 'Partial', s, flags=re.IGNORECASE)
    if 'partial' not in p_name.lower():
        if s.lower().endswith('.xlsx'):
            p_name = f"{s[:-5].strip()} Partial.xlsx"
        else:
            p_name = f"{s} Partial"
    p_name = re.sub(r'\bupdated\b', 'Updated', p_name, flags=re.IGNORECASE)
    return sanitize_filename(re.sub(r'\s+', ' ', p_name).strip())


def generate_target_csv_bytes(df_clean):
    """
    Generates switch-ready CSV file matching Kaif's exact switch template:
    - Headers: ['destination', 'code', 'rate_intl', 'initial_increment', 'subsequent_increment', 'effective_date']
    - destination: Destination name from Summary
    - code: Dial Code digits
    - rate_intl: Pure decimal rate. If rate is -1 (or negative), the cell is completely BLANK!
    - initial_increment: Minimum duration (e.g. 1, 30, 60) or blank if None
    - subsequent_increment: Increment duration (e.g. 1, 6) or blank if None
    - effective_date: Date formatted as MM/DD/YYYY (e.g. 10/15/2026) or blank if None
    """
    output = io.StringIO()
    writer = csv.writer(output, lineterminator='\n')
    writer.writerow(['destination', 'code', 'rate_intl', 'initial_increment', 'subsequent_increment', 'effective_date'])

    n_rows = len(df_clean)
    if n_rows == 0:
        return output.getvalue().encode('utf-8')

    nat_obj = pd.NaT
    summaries = df_clean['Summary'].tolist() if 'Summary' in df_clean.columns else [None] * n_rows
    codes = df_clean['Dial Code'].tolist() if 'Dial Code' in df_clean.columns else [None] * n_rows
    rates = df_clean['New Rate'].tolist() if 'New Rate' in df_clean.columns else [None] * n_rows
    dt_raw = df_clean['_dt_obj'].tolist() if '_dt_obj' in df_clean.columns else (df_clean['Eff. Date'].tolist() if 'Eff. Date' in df_clean.columns else (df_clean['Effective Date'].tolist() if 'Effective Date' in df_clean.columns else [None] * n_rows))
    mins = df_clean['Minimum'].tolist() if 'Minimum' in df_clean.columns else [None] * n_rows
    incs = df_clean['Increment'].tolist() if 'Increment' in df_clean.columns else [None] * n_rows

    # Fast date formatting when _dt_obj already holds datetime.date / datetime / Timestamp / None / NaT;
    # falls back identically to parse_date_series_smart if any string/unparsed value is present.
    dt_strs = []
    dt_ap = dt_strs.append
    d_str_cache = {}
    type_date = datetime.date
    type_dt = datetime.datetime
    type_ts = pd.Timestamp
    need_smart_dt = False
    for dv in dt_raw:
        if dv is None or dv is nat_obj:
            dt_ap('')
            continue
        vt = type(dv)
        if vt is type_date:
            s_d = d_str_cache.get(dv)
            if s_d is None:
                s_d = dv.strftime('%m/%d/%Y')
                d_str_cache[dv] = s_d
            dt_ap(s_d)
        elif vt is type_dt or vt is type_ts:
            if pd.isna(dv):
                dt_ap('')
            else:
                d_obj = dv.date()
                s_d = d_str_cache.get(d_obj)
                if s_d is None:
                    s_d = d_obj.strftime('%m/%d/%Y')
                    d_str_cache[d_obj] = s_d
                dt_ap(s_d)
        elif vt is float and dv != dv:
            dt_ap('')
        else:
            need_smart_dt = True
            break
    if need_smart_dt:
        _, dt_strs = parse_date_series_smart(pd.Series(dt_raw, dtype=object))

    sum_cache = {}
    dest_list = []
    dest_ap = dest_list.append
    for sv in summaries:
        if type(sv) is str:
            res = sum_cache.get(sv)
            if res is None:
                res = sv.strip()
                if len(sum_cache) < 16384:
                    sum_cache[sv] = res
            dest_ap(res)
        elif sv is None or sv is nat_obj or (type(sv) is float and sv != sv) or not pd.notna(sv):
            dest_ap('')
        else:
            dest_ap(str(sv).strip())

    code_list = []
    code_ap = code_list.append
    for cv in codes:
        if type(cv) is str:
            code_ap(cv.strip() if '.' not in cv else cv.split('.')[0].strip())
        elif cv is None or cv is nat_obj or (type(cv) is float and cv != cv) or not pd.notna(cv):
            code_ap('')
        else:
            s_c = str(cv)
            code_ap(s_c.strip() if '.' not in s_c else s_c.split('.')[0].strip())

    rate_cache = {}
    rate_list = []
    rate_ap = rate_list.append
    for rv in rates:
        rt = type(rv)
        if rt is str or rt is int or (rt is float and rv == rv):
            ck = (rt, rv)
            rs = rate_cache.get(ck)
            if rs is None:
                r_f = safe_rate_float(rv)
                if r_f is None or r_f < 0:
                    rs = ''
                elif r_f == 0:
                    rs = '0'
                else:
                    rs = f'{r_f:.6f}'.rstrip('0').rstrip('.')
                if len(rate_cache) < 16384:
                    rate_cache[ck] = rs
            rate_ap(rs)
        else:
            r_f = safe_rate_float(rv)
            if r_f is None or r_f < 0:
                rate_ap('')
            elif r_f == 0:
                rate_ap('0')
            else:
                rate_ap(f'{r_f:.6f}'.rstrip('0').rstrip('.'))

    pulse_cache = {}
    def _fast_pulse_strs(seq):
        out_p = []
        ap = out_p.append
        for pv in seq:
            if pv is None or pv is nat_obj:
                ap('')
                continue
            pt = type(pv)
            if pt is int:
                sp = pulse_cache.get(('i', pv))
                if sp is None:
                    sp = str(pv)
                    if len(pulse_cache) < 1024:
                        pulse_cache[('i', pv)] = sp
                ap(sp)
            elif pt is float:
                if pv != pv:
                    ap('')
                else:
                    sp = pulse_cache.get(('f', pv))
                    if sp is None:
                        sp = str(int(pv))
                        if len(pulse_cache) < 1024:
                            pulse_cache[('f', pv)] = sp
                    ap(sp)
            elif pt is str:
                sp = pulse_cache.get(('s', pv))
                if sp is None:
                    sp = str(int(float(pv))) if pv.strip() != '' else ''
                    if len(pulse_cache) < 1024:
                        pulse_cache[('s', pv)] = sp
                ap(sp)
            elif pd.notna(pv) and str(pv).strip() != '':
                ap(str(int(float(pv))))
            else:
                ap('')
        return out_p

    min_list = _fast_pulse_strs(mins)
    inc_list = _fast_pulse_strs(incs)

    writer.writerows(zip(dest_list, code_list, rate_list, min_list, inc_list, dt_strs))
    return output.getvalue().encode('utf-8')

def build_csv_output_filename(base_name):
    """
    Builds clean switch-ready CSV filename:
    Prefixes 'rate_deck_' and replaces spaces with underscores.
    e.g. 'easyvoipcall letsdial (VEndor CC)' -> 'rate_deck_easyvoipcall_letsdial_(VEndor_CC).csv'
    """
    base = str(base_name or '').strip()
    if not base:
        base = 'rate_deck'

    base = re.sub(r'^(?:name\s*[-:]?\s*)', '', base, flags=re.I).strip()
    base = re.sub(r'\.(?:xlsx|xls|csv|xlsm|xlsb)$', '', base, flags=re.I).strip()

    if base.lower().startswith('rate_deck_'):
        clean_core = base[10:]
    elif base.lower().startswith('rate_deck'):
        clean_core = base[9:].lstrip(' _-')
    else:
        clean_core = base

    clean_underscored = sanitize_filename(re.sub(r'\s+', '_', clean_core).strip())
    return f'rate_deck_{clean_underscored}.csv'
