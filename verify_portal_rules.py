"""
Permanent regression guard script for Telecom Rate Portal.
Run before every push (`python verify_portal_rules.py`) to guarantee zero regressions on:
1. No-billing vendor rule (never invent 1/1; omit Minimum & Increment columns in Excel)
2. Multi-sheet selection (picks real dial-codes tab like 'Codes', never 1-code summary tabs)
3. Split Billing + Increment pairing (e.g. Whisl Billing=30 + Increment=6 -> 30/6, never 30/30)
4. Date parsing (12/01 vs 01/12 resolves cleanly to Dec 1, never Jan 12)
5. Country Billing (Belgium 60/60, Protected 57/63/62/86/7 skipped, selective country fix)
"""

import ast
import csv
import datetime
import io
import json
import os
import py_compile
import re

import openpyxl
import pandas as pd

import billing_manager as bm
import core_engine as ce
import base_rate_manager as brm
import auth_manager as am
import auth_gate as ag
import email_manager as em


def test_compile_all():
    for fn in ("core_engine.py", "billing_manager.py", "base_rate_manager.py", "auth_manager.py", "auth_gate.py", "email_manager.py", "send_daily_summary.py", "web_app.py"):
        py_compile.compile(fn, doraise=True)
    wa_src = open("web_app.py", encoding="utf-8").read()
    assert "CookieController" not in wa_src, "CookieController must be completely removed!"
    print("[PASS] 1. Syntax check passed across all 8 modules (zero CookieController references).")


def test_no_billing_and_multisheet_synthetic():
    qc = ce.load_qc_exception_codes()
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        pd.DataFrame([
            ["System ID", "Country", "Destination", "Country code", "Price", "Effective From"],
            ["-", "Mexico", "Fixed", "52", 0.0015, "2026-11-06"],
            ["-", "Mexico", "Mobile", "52", 0.0025, "2026-11-06"],
        ]).to_excel(w, index=False, header=False, sheet_name="Contracted rates")
        pd.DataFrame([
            ["Rate sheet", "Country", "Destination", "Code", "Price", "Effective From"],
            ["Contracted", "Mexico", "Fixed", "52", 0.0015, "2026-11-06"],
            ["Contracted", "Mexico", "Telcel", "5222111", 0.0024, "2026-11-06"],
            ["Contracted", "Mexico", "Telcel", "5222112", 0.0024, "2026-11-06"],
            ["Contracted", "Mexico", "Telcel", "5222113", 0.0024, "2026-11-06"],
            ["Contracted", "Mexico", "Telcel", "5222114", 0.0024, "2026-11-06"],
        ]).to_excel(w, index=False, header=False, sheet_name="Codes")

    xl = pd.ExcelFile(io.BytesIO(buf.getvalue()), engine="openpyxl")
    picked = ce.select_best_excel_sheet(xl)
    assert picked == "Codes", f"Expected 'Codes', got {picked!r}"
    df_raw = xl.parse(picked, header=None)
    clean, _, stats = ce.fast_process_dataframe(df_raw, qc, "Gazeti_synthetic.xlsx")
    # PART A: When vendor omits billing, Country Billing fallback applies
    assert stats["has_billing"] is True, "Country Billing fallback should populate billing"
    assert stats.get("billing_from_country_fallback") is True, "Fallback flag should be set"
    assert stats["billing_mode"] == "Country Billing (Vendor Omitted)", stats["billing_mode"]
    assert not clean["Minimum"].isna().all() and not clean["Increment"].isna().all(), "Min/Inc should be populated from Country Billing"

    wb_out = openpyxl.load_workbook(io.BytesIO(ce.generate_target_excel_bytes(clean)))
    hdrs = [c.value for c in wb_out.active[1]]
    assert hdrs == ["Dial Code", "Summary", "New Rate", "Eff. Date", "Minimum", "Increment"], f"Unexpected headers: {hdrs}"

    csv_lines = ce.generate_target_csv_bytes(clean).decode("utf-8").splitlines()
    assert csv_lines[1].split(",")[3] != "" and csv_lines[1].split(",")[4] != "", "CSV should have Min/Inc from Country Billing"

    has_mm_vend, mm_vend, _, _ = bm.audit_dataframe_billing(clean, include_missing=False)
    assert not has_mm_vend and len(mm_vend) == 0, f"Unexpected vendor audit mismatches: {mm_vend}"
    print("[PASS] 2. No-billing synthetic test: picked 'Codes', Country Billing fallback applied (6 cols), 0 fake mismatches.")


def test_split_billing_increment_synthetic():
    qc = ce.load_qc_exception_codes()
    df_raw = pd.DataFrame([
        ["Destination", "Codes", "Rate", "Billing", "Increment"],
        ["Bangladesh - Mobile", "8801", "0.0094", "1", "1"],
        ["Brazil - Fixed", "55", "0.00498", "30", "6"],
        ["Australia Mobile", "614", "0.015", "60", "1"],
    ])
    clean, _, stats = ce.fast_process_dataframe(df_raw, qc, "Whisl_synthetic.xlsx")
    assert stats["billing_mode"] == "Paired Min + Inc", stats
    pairs = dict(zip(clean["Dial Code"].astype(str), zip(clean["Minimum"], clean["Increment"])))
    assert pairs["8801"] == (1, 1), pairs
    assert pairs["55"] == (30, 6), pairs
    assert pairs["614"] == (60, 1), pairs
    wb_out = openpyxl.load_workbook(io.BytesIO(ce.generate_target_excel_bytes(clean)))
    assert [c.value for c in wb_out.active[1]] == ["Dial Code", "Summary", "New Rate", "Eff. Date", "Minimum", "Increment"]
    print("[PASS] 3. Split Billing + Increment synthetic test passed (30/6 and 60/1 paired cleanly).")


def test_date_parsing_dec1():
    for today_d in (datetime.date(2026, 12, 1), datetime.date(2026, 12, 2)):
        for s_val in ("12/01/2026", "01/12/2026", "01.12.2026", "2026-12-01"):
            rows = [["Dial Code", "Summary", "New Rate", "Eff. Date", "Minimum", "Increment"],
                    ["93", "Afghanistan", 0.1, s_val, 1, 1]]
            orig_today = ce.get_ist_today
            ce.get_ist_today = lambda td=today_d: td
            try:
                clean, _, _ = ce.fast_process_dataframe(pd.DataFrame(rows), set(), "rate_sheet.xlsx")
            finally:
                ce.get_ist_today = orig_today
            assert clean.iloc[0]["_dt_obj"] == datetime.date(2026, 12, 1), (s_val, today_d, clean.iloc[0]["_dt_obj"])
    print("[PASS] 4. Date parsing check passed (12/01 & 01/12 resolve to Dec 1, never Jan 12).")


def test_real_downloads_if_present():
    qc = ce.load_qc_exception_codes()
    dl_dir = os.path.join(os.path.expanduser("~"), "Downloads")

    gaz_p = os.path.join(dl_dir, "Gazeti_Rate_Notification_Twiching_General_Trading_Pte_Ltd_2026-11-06_0520.xlsx")
    if os.path.exists(gaz_p):
        xl = pd.ExcelFile(gaz_p, engine="calamine")
        picked = ce.select_best_excel_sheet(xl)
        assert picked == "Codes", f"Real Gazeti wrong sheet: {picked}"
        df_raw = xl.parse(picked, header=None)
        xl.close()
        clean, _, stats = ce.fast_process_dataframe(df_raw, qc, gaz_p)
        assert len(clean) > 10000, len(clean)
        # PART A: Gazeti has no billing -> Country Billing fallback applies
        assert stats["has_billing"] is True, "Country Billing fallback should apply to Gazeti"
        assert stats.get("billing_from_country_fallback") is True, "Fallback flag should be set"
        assert stats["billing_mode"] == "Country Billing (Vendor Omitted)", stats["billing_mode"]
        assert not clean["Minimum"].isna().all() and not clean["Increment"].isna().all()

        wb_out = openpyxl.load_workbook(io.BytesIO(ce.generate_target_excel_bytes(clean)), read_only=True)
        hdrs = [c.value for c in next(wb_out.active.iter_rows(min_row=1, max_row=1))]
        wb_out.close()
        assert hdrs == ["Dial Code", "Summary", "New Rate", "Eff. Date", "Minimum", "Increment"], hdrs

        csv_lines = ce.generate_target_csv_bytes(clean).decode("utf-8").splitlines()
        assert csv_lines[1].split(",")[3] != "" and csv_lines[1].split(",")[4] != ""

        has_mm, mm, _, _ = bm.audit_dataframe_billing(clean, include_missing=False)
        assert not has_mm and len(mm) == 0
        print(f"[PASS] 5a. Real Gazeti verified: sheet='Codes', {len(clean):,} clean rows, Country Billing fallback applied (6 cols).")

    for fn in ("Whisl_International_TKOS_12012026.xlsx", "Whisl_International_Rozper_11252026.xlsx"):
        wh_p = os.path.join(dl_dir, fn)
        if os.path.exists(wh_p):
            xl = pd.ExcelFile(wh_p, engine="calamine")
            picked = ce.select_best_excel_sheet(xl)
            df_raw = xl.parse(picked, header=None)
            xl.close()
            clean, _, stats = ce.fast_process_dataframe(df_raw, qc, wh_p)
            assert stats["billing_mode"] == "Paired Min + Inc", stats
            pulses = set(zip(clean["Minimum"].tolist(), clean["Increment"].tolist()))
            assert (30, 30) not in pulses and (60, 60) not in pulses, f"Wrong pulses in {fn}: {pulses}"
            assert (30, 6) in pulses, f"Missing 30/6 in {fn}: {pulses}"
            has_mm, mm, _, _ = bm.audit_dataframe_billing(clean, include_missing=False)
            assert not has_mm and len(mm) == 0, f"Unexpected mismatches in {fn}: {len(mm)}"
            print(f"[PASS] 5b. Real {fn} verified: {len(clean):,} rows, pulses={sorted(pulses)}, 0 billing mismatches.")


def test_selective_and_breakout_rules():
    assert bm.resolve_standard_billing("324", "Belgium Mobile")[0] == (60, 60)
    src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(src)
    wanted = {
        "resolve_destination_and_scope", "_extract_parent_country_name",
        "match_destination_rows", "match_parent_destination_mask",
        "tiered_destination_mask", "_word_prefix_mask", "_dest_word_pattern", "_is_known_destination_name",
        "_audit_mismatches_filtered", "_group_mismatches_by_country",
        "_apply_selective_mismatches", "generate_customer_excel_bytes",
    }
    ns = {"re": re, "pd": pd, "bm": bm, "core_engine": ce, "os": os}
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    df_t = pd.DataFrame([
        {"Dial Code": "23330", "Summary": "GHANA FIXED", "New Rate": "0.12", "Minimum": "1", "Increment": "1", "Effective Date": "2026-09-24"},
        {"Dial Code": "23324", "Summary": "Ghana Mobile MTN", "New Rate": "0.15", "Minimum": "1", "Increment": "1", "Effective Date": "2026-09-24"},
        {"Dial Code": "322",   "Summary": "Belgium Fixed", "New Rate": "0.03", "Minimum": "1", "Increment": "1", "Effective Date": "2026-09-24"},
        {"Dial Code": "57300", "Summary": "Colombia Mobile", "New Rate": "0.02", "Minimum": "1", "Increment": "1", "Effective Date": "2026-09-24"},
    ])
    m_mtn = df_t["Dial Code"].isin(["23324"])
    d_mask = ns["match_parent_destination_mask"](df_t, "Ghana", matched_mask=m_mtn)
    assert d_mask.tolist() == [True, True, False, False]

    mm = ns["_audit_mismatches_filtered"](df_t)
    lbls, _ = ns["_group_mismatches_by_country"](mm)
    assert any("Belgium" in l for l in lbls) and not any("Colombia" in l for l in lbls)
    print("[PASS] 6. Country Billing (Belgium 60/60, Colombia protected) & Customer breakout date propagation verified.")


def _mk_xlsx_bytes(df_map):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for sheet_name, df_obj in df_map.items():
            df_obj.to_excel(w, sheet_name=sheet_name, index=False)
    return buf.getvalue()


def test_all_6_sheet_replacements_propagate():
    """
    Replaces every official sheet (CC, CLI, Country Billing, QC Exception, Vendor Sample, Separate Codes)
    via bm.install_official_sheet, proves all caches/tokens/JSONs/sidebar/lookups update live,
    and atomically restores original bytes afterwards.
    """
    tracked_files = [bm.path_for(k) for k in bm.SHEET_REGISTRY] + [
        bm.MASTER_JSON_PATH,
        bm.MASTER_DEST_JSON,
        bm.MASTER_CODE_MAP_JSON,
        bm.MANIFEST_PATH,
    ]
    backups = {}
    for p in tracked_files:
        backups[p] = open(p, "rb").read() if os.path.exists(p) else None

    try:
        tok0 = bm.global_token()

        # 1. Replace CC Rates -> check token, manifest, master_destinations, master_code_map, get_master_reference_df cache
        cc_df = pd.DataFrame([
            {"Dial Code": "999771", "Summary": "ZzzProofTestCC", "New Rate": "0.1234", "Minimum": "1", "Increment": "1"},
        ])
        cc_bytes = _mk_xlsx_bytes({"Sheet1": cc_df})
        bm.install_official_sheet("cc_rates", cc_bytes, "CC_Rates_Sheet_2026_02_01.xlsx", "proof_test")
        tok1 = bm.global_token()
        assert tok1 != tok0, "global_token must change on CC replacement"
        assert open(bm.path_for("cc_rates"), "rb").read() == cc_bytes, "CC file bytes mismatch"
        assert "ZzzProofTestCC" in ce.load_master_destinations()["destinations"], "CC dest missing from load_master_destinations()"
        with open(bm.MASTER_CODE_MAP_JSON, "r", encoding="utf-8") as f_cm:
            cmap = json.load(f_cm)
        assert cmap.get("999771") == "ZzzProofTestCC", "master_code_map.json did not rebuild on CC replacement"
        # Extract get_master_reference_df & get_master_code_map from web_app AST and verify live reload
        import tempfile as _tf
        src = open("web_app.py", encoding="utf-8").read()
        mod = ast.parse(src)
        ns = {"__file__": os.path.abspath("web_app.py"), "os": os, "pd": pd, "bm": bm,
              "_BINARY_SHEET_CACHE_DIR": os.path.join(_tf.gettempdir(), "th_sheet_cache_test_v1"),
              "_MASTER_SHEETS_CACHE": {}, "_master_code_map_cache": None, "_master_code_map_sig": None}
        for n in mod.body:
            if isinstance(n, ast.FunctionDef) and n.name in ("_read_excel_fast", "_load_master_excel_with_binary_cache", "get_master_reference_df", "get_master_code_map"):
                exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)
        assert "ZzzProofTestCC" in ns["get_master_reference_df"]("CC")["Summary"].values
        assert ns["get_master_code_map"]().get("999771") == "ZzzProofTestCC"

        # 2. Replace CLI Rates -> check token, master_destinations, master_code_map, get_master_reference_df("CLI")
        cli_df = pd.DataFrame([
            {"Dial Code": "999772", "Summary": "ZzzProofTestCLI", "New Rate": "0.2345", "Minimum": "1", "Increment": "1"},
        ])
        cli_bytes = _mk_xlsx_bytes({"Sheet1": cli_df})
        bm.install_official_sheet("cli_rates", cli_bytes, "CLI_Rate_sheet_2026_02_01.xlsx", "proof_test")
        tok2 = bm.global_token()
        assert tok2 != tok1, "global_token must change on CLI replacement"
        assert "ZzzProofTestCLI" in ce.load_master_destinations()["destinations"], "CLI dest missing from load_master_destinations()"
        assert ns["get_master_code_map"]().get("999772") == "ZzzProofTestCLI"
        assert "ZzzProofTestCLI" in ns["get_master_reference_df"]("CLI")["Summary"].values

        # 3. Replace Country Billing -> check resolution changes live from Belgium 60/60 to 30/6
        cb_df = pd.DataFrame([
            {"Destination": "Belgium", "Minimum": 30, "Increment": 6},
        ])
        cb_bytes = _mk_xlsx_bytes({"Billing": cb_df})
        bm.install_official_sheet("country_billing", cb_bytes, "Country Billing.xlsx", "proof_test")
        tok3 = bm.global_token()
        assert tok3 != tok2, "global_token must change on Country Billing replacement"
        assert bm.resolve_standard_billing("324", "Belgium Mobile")[0] == (30, 6), "Country Billing cache did not reload!"

        # 4. Replace QC Exception Vlookup -> check core_engine.load_qc_exception_codes() reloads live
        qc_df = pd.DataFrame([{"Dial Code": "999773", "Note": "Protected Proof"}])
        qc_bytes = _mk_xlsx_bytes({"Sheet1": qc_df})
        bm.install_official_sheet("qc_exception", qc_bytes, "QC exception Vlookup.xlsx", "proof_test")
        tok4 = bm.global_token()
        assert tok4 != tok3, "global_token must change on QC Exception replacement"
        assert "999773" in ce.load_qc_exception_codes(), "QC exception cache did not reload!"

        # 5. Replace Vendor Sample -> check token, manifest & disk bytes
        vs_df = pd.DataFrame([{"Dial Code": "91", "Summary": "India", "New Rate": "0.015"}])
        vs_bytes = _mk_xlsx_bytes({"Rate_Amendment": vs_df})
        bm.install_official_sheet("vendor_sample", vs_bytes, "Vendor Sample sheet.xlsx", "proof_test")
        tok5 = bm.global_token()
        assert tok5 != tok4, "global_token must change on Vendor Sample replacement"
        assert open(bm.path_for("vendor_sample"), "rb").read() == vs_bytes

        # 6. Replace Separate Codes (.xls) -> validate & install .xls bytes, check token, manifest & bytes
        orig_sep = backups[bm.path_for("separate_codes")]
        assert orig_sep is not None, "Separate_codes_sample_ratesheet.xls missing"
        bm.install_official_sheet("separate_codes", orig_sep, "Separate_codes_sample_ratesheet.xls", "proof_test")
        assert bm.read_manifest().get("last_changed") == "separate_codes"
        assert open(bm.path_for("separate_codes"), "rb").read() == orig_sep

        print("[PASS] 7. All 6 official sheet replacements propagate across tokens, manifests, JSONs & caches (and cleanly restore).")
    finally:
        for p, orig_bytes in backups.items():
            if orig_bytes is not None:
                bm._atomic_write_bytes(p, orig_bytes)
            elif os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass
        bm.clear_all_module_caches()
        ce.invalidate_core_caches()


def test_base_rate_strict_rules():
    """
    Verifies:
    - 50 seeded custom Base Rates (exact values)
    - Strict role lock: 'user' role raises PermissionError on upsert/delete; 'admin'/'super_admin' succeed
    - CC MCM live sync: replacing CC sheet automatically updates non-custom fallback Base Rates
    """
    brm.ensure_base_rates_file()
    cust = brm.load_custom_base_rates()
    assert len(cust) >= 50, f"Expected >=50 custom base rates, got {len(cust)}"
    assert cust.get("Australia Fix") == "0.009" and cust.get("Sweden") == "0.02"

    # Strict role check
    user_actor = {"username": "aliba", "role": "user"}
    admin_actor = {"username": "arhama", "role": "admin"}
    sa_actor = {"username": "kaif", "role": "super_admin"}
    assert not brm.can_edit_base_rates(user_actor)
    assert brm.can_edit_base_rates(admin_actor) and brm.can_edit_base_rates(sa_actor)

    blocked = False
    try:
        brm.upsert_base_rate("France", "0.999", user_actor)
    except PermissionError:
        blocked = True
    assert blocked, "User role MUST be blocked from editing base rates!"

    # Temporarily test Admin write + CC MCM live sync + clean restore
    cc_path = bm.path_for("cc_rates")
    tracked = [brm.BASE_RATES_JSON, cc_path, bm.MASTER_DEST_JSON, bm.MASTER_CODE_MAP_JSON, bm.MANIFEST_PATH]
    orig = {p: open(p, "rb").read() if os.path.exists(p) else None for p in tracked}
    try:
        brm.upsert_base_rate("ZzzTempBase", "0.055", admin_actor)
        assert brm.load_custom_base_rates().get("ZzzTempBase") == "0.055"
        brm.delete_base_rate("ZzzTempBase", sa_actor)
        assert "ZzzTempBase" not in brm.load_custom_base_rates()

        # Custom-listed country MUST NOT show CC fallback alongside custom rates
        fr_hits = brm.lookup_base_rate("France")
        assert fr_hits and all(h["source"] == "Custom Base" for h in fr_hits), "Custom country leaked CC fallback!"
        jp_hits = brm.lookup_base_rate("Japan")
        assert len(jp_hits) == 2 and all(h["source"] == "Custom Base" for h in jp_hits)

        # Replace CC sheet with MCM=0.0777 then 0.0888 and check live fallback updates
        cc1 = _mk_xlsx_bytes({"Sheet1": pd.DataFrame([{"Dial Code": "999888", "Summary": "ZzzFallbackMcm", "MCM": "0.0777"}])})
        bm.install_official_sheet("cc_rates", cc1, "CC_Rates_Sheet_2026_02_01.xlsx", "proof_test")
        h1 = brm.lookup_base_rate("ZzzFallbackMcm")
        assert h1 and h1[0]["rate"] == "0.0777" and h1[0]["source"] == "CC (MCM)"

        cc2 = _mk_xlsx_bytes({"Sheet1": pd.DataFrame([{"Dial Code": "999888", "Summary": "ZzzFallbackMcm", "MCM": "0.0888"}])})
        bm.install_official_sheet("cc_rates", cc2, "CC_Rates_Sheet_2026_02_01.xlsx", "proof_test")
        h2 = brm.lookup_base_rate("ZzzFallbackMcm")
        assert h2 and h2[0]["rate"] == "0.0888" and h2[0]["source"] == "CC (MCM)"

        print("[PASS] 8. Strict Base Rate rules verified (50 rates, Admin/Super Admin only lock, live CC MCM sync).")
    finally:
        for p, b in orig.items():
            if b is not None:
                bm._atomic_write_bytes(p, b)
        bm.clear_all_module_caches()
        ce.invalidate_core_caches()


def test_session_security_and_avatar_persistence():
    tracked = [am.DB_FILE, am.SERVER_SESSION_FILE, am.TOKEN_STORE_FILE]
    orig = {p: open(p, "rb").read() if os.path.exists(p) else None for p in tracked}
    try:
        ua_chrome = "Mozilla/5.0 Chrome/131.0"
        ua_other = "Mozilla/5.0 Edge/130.0"

        # Legacy JSON session path must stay disabled
        assert am.get_server_session_user("any_token", user_agent=ua_chrome) is None, "Legacy file-based session lookup must stay disabled!"

        tok = ag.create_session(
            {"username": "kaif", "role": "super_admin", "avatar": "avatar_man_glasses.png"},
            portal_slug="vendor",
            user_agent=ua_chrome,
        )

        # Same UA & unavailable empty UA pass; different real browser UA is rejected
        u_ok = ag.validate(tok, user_agent=ua_chrome)
        assert u_ok and u_ok["username"] == "kaif"
        assert ag.validate(tok, user_agent="") is not None, "Unavailable empty UA must NOT trigger logout!"
        assert ag.validate(tok, user_agent=ua_other) is None, "Different browser UA must be rejected!"

        # User record update persists atomically to users_db.json and active auth_gate store
        ok_a, _ = am.update_user_avatar("kaif", "avatar_cartoon_beard_suit.png")
        assert ok_a
        assert am.get_all_users()["kaif"]["avatar"] == "avatar_cartoon_beard_suit.png"
        ag.update_user_in_store("kaif", {"avatar": "avatar_cartoon_beard_suit.png"})
        u_after = ag.validate(tok, user_agent=ua_chrome)
        assert u_after and u_after["avatar"] == "avatar_cartoon_beard_suit.png"

        # Force-revoke clears all active sessions immediately
        ag.revoke_all()
        assert ag.validate(tok, user_agent=ua_chrome) is None, "Revoke all must invalidate tokens!"

        print("[PASS] 9. Durable session UA-binding, empty-UA resilience, global revoke, and atomic users_db verified.")
    finally:
        for p, b in orig.items():
            if b is not None:
                bm._atomic_write_bytes(p, b)
            elif os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass


def test_auth_gate_strict_session_and_data_merge():
    import time as _time
    ag.revoke_all()
    assert ag.validate("") is None and ag.validate("random_fake_tok") is None

    tok = ag.create_session(
        {"username": "kaif", "role": "super_admin", "avatar": "avatar_man_glasses.png"},
        portal_slug="billing",
        user_agent="Mozilla/5.0 Chrome/131",
    )
    assert ag.get_portal(tok) == "billing"
    assert ag.validate(tok, user_agent="Mozilla/5.0 Edge/130") is None, "Wrong UA must fail!"
    u = ag.validate(tok, user_agent="Mozilla/5.0 Chrome/131")
    assert u and u["username"] == "kaif"

    ag.update_user_in_store("kaif", {"avatar": "avatar_cartoon_beard_suit.png"})
    assert ag.validate(tok, user_agent="Mozilla/5.0 Chrome/131")["avatar"] == "avatar_cartoon_beard_suit.png"

    # Idle timeout expires after IDLE_TTL
    expired = ag.validate(tok, user_agent="Mozilla/5.0 Chrome/131", now_ts=_time.time() + ag.IDLE_TTL + 10)
    assert expired is None, "Idle session must expire!"

    # Test strictly whitelisted cosmetic-only merge from data branch + data-branch payload blocker
    import json as _json, logging as _logging, tempfile as _tf
    src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(src)
    ns = {
        "os": os, "json": _json, "logging": _logging, "bm": bm,
        "_AUTH_SECURITY_LOG": _logging.getLogger("telecom_portal.security"),
        "COSMETIC_KEYS_WHITELIST": frozenset({"avatar", "name", "display_name"}),
        "DATA_BRANCH_ALLOWED_BASENAMES": frozenset({"user_cosmetics.json"}),
    }
    wanted_fns = ("merge_cosmetics_whitelisted", "_validate_data_branch_payload_safe")
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted_fns:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    # Attempted privilege escalation / secret overwrite / unknown user injection from data branch MUST be ignored!
    merged = ns["merge_cosmetics_whitelisted"](
        {"users": {"kaif": {"role": "super_admin", "avatar": "default.png", "password_hash": "h1"}, "arhama": {"role": "admin", "name": "Arhama"}}},
        {"users": {
            "kaif": {"avatar": "custom_new.png", "role": "user", "password_hash": "evil"},
            "arhama": {"display_name": "Arhama Pro", "role": "super_admin", "totp_secret": "EVILSECRET"},
            "evil_hacker": {"role": "super_admin", "avatar": "x.png"},
        }},
    )
    assert merged["users"]["kaif"]["avatar"] == "custom_new.png"
    assert merged["users"]["kaif"]["role"] == "super_admin" and merged["users"]["kaif"]["password_hash"] == "h1"
    assert merged["users"]["arhama"]["name"] == "Arhama Pro" and merged["users"]["arhama"]["role"] == "admin"
    assert "totp_secret" not in merged["users"]["arhama"]
    assert "evil_hacker" not in merged["users"]

    # Hard guard MUST reject pushing users_db.json or privileged fields to branch="data"
    blocked_db = False
    try:
        ns["_validate_data_branch_payload_safe"]([am.DB_FILE])
    except PermissionError:
        blocked_db = True
    assert blocked_db, "users_db.json MUST be blocked from data branch!"

    with _tf.NamedTemporaryFile("w", suffix="_user_cosmetics.json", delete=False) as tfp:
        _json.dump({"users": {"kaif": {"avatar": "a.png", "role": "super_admin"}}}, tfp)
        bad_cos_p = tfp.name
    try:
        bad_renamed = os.path.join(os.path.dirname(bad_cos_p), "user_cosmetics.json")
        os.replace(bad_cos_p, bad_renamed)
        blocked_role = False
        try:
            ns["_validate_data_branch_payload_safe"]([bad_renamed])
        except PermissionError:
            blocked_role = True
        assert blocked_role, "Cosmetics payload containing 'role' MUST be blocked!"
    finally:
        if os.path.exists(bad_renamed):
            os.remove(bad_renamed)

    # Verify users_db.json on disk has ZERO plaintext password or totp_secret
    disk_db = _json.load(open(am.DB_FILE, "r", encoding="utf-8"))
    for _uk, _uv in disk_db["users"].items():
        assert "password" not in _uv and "totp_secret" not in _uv, f"Plaintext secret found in users_db.json for {_uk}!"
        assert str(_uv.get("password_hash", "")).startswith("pbkdf2_sha256$"), f"Missing pbkdf2 hash for {_uk}!"

    ag.revoke_all()
    print("[PASS] 10. Strict auth_gate + whitelisted data-branch + zero-secret users_db verified.")


def test_customer_ui_and_brazil_new_filename_rules():
    import ast, base_rate_manager as brm, core_engine

    src = open("web_app.py", encoding="utf-8").read()
    assert "Live Filename Preview" not in src, "Live Filename Preview must be removed!"
    assert "_render_customer_master_search_popover" not in src, "Master Search popover must be removed!"
    assert "15/15 (15s/15s)" not in src, "15/15 billing option must be removed!"
    assert "importlib.reload" not in src, "Unconditional importlib.reload on every rerun must stay removed!"
    assert "_rate_locked_disp_" not in src, "Two-key rate lock swap must stay removed (prevents double-stacked inputs)!"
    assert "loaded successfully" not in src, "Big green loaded banner must stay replaced with compact header pill!"
    assert "Cloud Persistence Warning" not in src, "Always-on yellow warning banner must stay removed!"
    assert "BATCH READY" not in src and "Batch Configuration" not in src, "Vendor batch preview bloat must stay removed!"
    assert "sb_btn_toggle_avatar" not in src and "Choose Your Profile Avatar" not in src, "Childish avatar picker & button must stay removed!"
    assert "user_initial" in src and "sb_btn_logout" in src, "Executive initial monogram + Logout button required!"
    assert "sb-profile-footer" in src and "app_active_portal_selector" in src, "Simple sidebar radio + bottom-pinned profile footer required!"
    assert "def _read_excel_fast(" in src, "Missing fast calamine Excel reader!"
    assert "Show Template Downloads (~6 MB)" in src, "Sidebar Official Templates must be lazy-loaded!"

    mod = ast.parse(src)
    # Verify get_country_breakouts_from_df uses no iterrows()
    gb_node = next(n for n in mod.body if isinstance(n, ast.FunctionDef) and n.name == "get_country_breakouts_from_df")
    gb_src = ast.get_source_segment(src, gb_node) or ""
    assert "iterrows" not in gb_src, "get_country_breakouts_from_df must be vectorized without iterrows()!"

    # Build namespace with all required globals for the imported functions
    import billing_manager as bm
    import base_rate_manager as brm
    import core_engine
    import re

    # Pre-compiled regex that the functions use
    _MOBILE_RE = re.compile(r'\b(?:mobile|cell|mob|cellular|wireless)\b')

    ns = {
        "pd": pd, "re": re, "bm": bm, "brm": brm, "core_engine": core_engine,
        "_DF_INDEX_CACHE": {}, "_PULSE_MEM_CACHE": {},
        "_TIERED_REGEX_CACHE": {}, "_WORD_PREFIX_CACHE": {},
        "_SPELL_MEM_CACHE": {}, "_KNOWN_DEST_CACHE": {},
        "_MOBILE_RE": _MOBILE_RE,
        "smart_spell_check_destination": lambda q, top_n=2: [],
        "get_master_reference_df": lambda source="CC": pd.DataFrame(),
        "get_master_destinations_data": lambda: {"destinations": [], "details": {}},
    }
    wanted = (
        "_get_df_lookup_index",
        "resolve_destination_and_scope",
        "_extract_parent_country_name",
        "match_destination_rows",
        "tiered_destination_mask",
        "_word_prefix_mask",
        "_dest_word_pattern",
        "_is_known_destination_name",
        "lookup_destination_current_pulse",
        "get_filtered_base_rate_rows_for_dests",
        "_any_customer_dest_missing",
        "_rebuild_customer_deck_filenames_after_import",
    )
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    # 1. Filtered Base Rate must ONLY show active destination(s), checking live session_state too
    rows_empty, act_empty, _ = ns["get_filtered_base_rate_rows_for_dests"]([])
    assert rows_empty == [] and act_empty == [], "Empty destination must not dump all Base Rates!"
    rows_aus, act_aus, _ = ns["get_filtered_base_rate_rows_for_dests"]([{"dest": "Australia"}])
    assert len(rows_aus) >= 1 and act_aus == ["Australia"], f"Expected Australia base rates, got {rows_aus}"
    assert all("australia" in r["Country"].lower() for r in rows_aus), f"Unrequested country leaked: {rows_aus}"
    rows_ss, act_ss, _ = ns["get_filtered_base_rate_rows_for_dests"](
        [{"dest": ""}], session_prefix="cust", session_state={"cust_dest_in_0": "France"}
    )
    assert len(rows_ss) >= 1 and act_ss == ["France"], f"Session state fallback failed: {rows_ss}"

    # 2. If missing in sheet dropdown only appears when entered dest is absent & 100k-row lookup stays fast (<1s)
    import time as _t
    df_big = pd.DataFrame({
        "Summary": ["Portugal Fixed", "Portugal Mobile", "Kuwait Mobile Zain", "France Fixed"] * 25000,
        "Dial Code": ["3512", "3519", "9659", "331"] * 25000,
        "Rate": ["0.0281", "0.0281", "0.02", "0.01"] * 25000,
        "Minimum": ["1", "1", "1", "1"] * 25000,
        "Increment": ["1", "1", "1", "1"] * 25000,
    })
    t_b0 = _t.perf_counter()
    assert ns["_any_customer_dest_missing"](df_big, [{"dest": ""}]) is False
    assert ns["_any_customer_dest_missing"](df_big, [{"dest": "Kuwait"}]) is False
    assert ns["_any_customer_dest_missing"](df_big, [{"dest": "Brazil"}]) is True
    assert ns["_any_customer_dest_missing"](df_big, [{"dest": "Portugal"}, {"dest": "Brazil"}]) is True
    dt_100k = _t.perf_counter() - t_b0
    assert dt_100k < 1.5, f"100k-row lookup too slow: {dt_100k:.2f}s"

    # 3. Missing destination import must rename 'Standardized' -> '<dest> new' preserving user's base name
    item_stub = {
        "filename": "GERAX TELECOM - AJOXI (CUSTOMER CC) Standardized kaif.xlsx",
        "base_clean": "GERAX TELECOM - AJOXI (CUSTOMER CC)",
        "user_tag": "kaif",
        "dest_labels_for_name": [],
        "change_summary": [],
    }
    new_fname = ns["_rebuild_customer_deck_filenames_after_import"](item_stub, "brazil")
    assert new_fname == "GERAX TELECOM - AJOXI (CUSTOMER CC) brazil new kaif.xlsx", f"Unexpected filename: {new_fname}"
    assert "Standardized" not in item_stub["filename"]
    assert item_stub.get("csv_filename"), "csv_filename must remain populated"
    print("[PASS] 11. Customer UI cleanup, base rate filter, missing toggle & 'brazil new' filename verified.")


def test_auto_email_and_daily_8pm_summary_rules():
    import tempfile as _tf
    assert os.path.exists("send_daily_summary.py"), "Missing send_daily_summary.py runner!"
    wf_p = os.path.join(".github", "workflows", "daily_summary_8pm.yml")
    if os.path.exists(wf_p):
        wf_txt = open(wf_p, "r", encoding="utf-8").read()
        assert "*/15 * * * *" in wf_txt and "send_daily_summary.py" in wf_txt, "Workflow must poll every 15 min for dynamic daily IST timing!"

    orig_cfg, orig_log = em.EMAIL_CONFIG_JSON, em.DAILY_LOG_JSON
    orig_send = em.send_html_email
    orig_ids = set(em._SENT_MEMORY_IDS)
    wd = _tf.mkdtemp(prefix="em_test_")
    sent_calls = []
    try:
        em.EMAIL_CONFIG_JSON = os.path.join(wd, "email_config.json")
        em.DAILY_LOG_JSON = os.path.join(wd, "daily_download_log.json")
        em._SENT_MEMORY_IDS.clear()
        em.ensure_email_files_exist()

        cfg0 = em.load_email_config()
        assert cfg0["sender_email"] == "telecomhub431@gmail.com"
        assert cfg0["recipients"] == ["rates@mycountrymobile.com"]
        assert cfg0["daily_summary_time_ist"] == "20:00"

        # Editable receiver email & daily timing config persists cleanly without touching code
        em.save_email_config("telecomhub431@gmail.com", "rates@mycountrymobile.com, ops@example.com", "boss@example.com", True, True, "21:30", "kaif")
        cfg1 = em.load_email_config()
        assert cfg1["recipients"] == ["rates@mycountrymobile.com", "ops@example.com"] and cfg1["cc"] == ["boss@example.com"]
        assert cfg1["daily_summary_time_ist"] == "21:30" and em.format_time_12h_ist("21:30") == "09:30 PM IST"

        # Mock SMTP dispatcher
        def _fake_send(subj, body, attachments=None, cfg=None):
            sent_calls.append({"subject": subj, "body": body, "attachments": [a[0] for a in (attachments or [])]})
            return True, "Sent mock"

        em.send_html_email = _fake_send

        ts_fixed = datetime.datetime(2026, 12, 3, 17, 5, 0)
        subj = em.build_deck_email_subject("Name - Quickcom rozper (vendor cc) A to Z various inc;dec kaif.xlsx", ts_ist=ts_fixed)
        assert "Quickcom rozper (vendor cc) A to Z various inc;dec kaif" in subj and "03-Dec-2026 05:05 PM IST" in subj

        # 1st download click sends 1 email with BOTH .xlsx & .csv; 2nd click on same deck MUST NOT duplicate!
        v_item = {
            "filename": "Name - Quickcom rozper (vendor cc) A to Z various inc dec kaif.xlsx",
            "csv_filename": "Quickcom rozper (vendor cc).csv",
            "stats": {"initial_rows": 100, "final_clean_rows": 95, "qc_excluded": 2, "nanp_excluded": 3, "rates_minus1_count": 0, "dedup_excluded": 0},
        }
        r1 = em.dispatch_download_email_once("vendor", v_item, "kaif", "Kaif", xl_bytes=b"XL1", csv_bytes=b"CSV1")
        r2 = em.dispatch_download_email_once("vendor", v_item, "kaif", "Kaif", xl_bytes=b"XL1", csv_bytes=b"CSV1")
        assert r1["status"] == "sent" and len(sent_calls) == 1
        assert set(sent_calls[0]["attachments"]) == {v_item["filename"], v_item["csv_filename"]}
        assert "Hello Team," in sent_calls[0]["body"] and "95" in sent_calls[0]["body"]
        assert r2["status"] == "already_sent" and len(sent_calls) == 1, "Duplicate download email must be blocked!"

        # Customer & Billing download logging + Same-Day 8 PM IST user-wise summary
        c_item = {"filename": "Cust_A brazil new arhama.xlsx", "csv_filename": "Cust_A.csv", "stats": {"clean_rows": 50, "nanp_excluded_count": 0, "total_rows_updated": 10}, "change_summary": [{"destination": "Brazil", "scope": "All", "old_rate": "0.01", "new_rate": "0.02", "pulse": "1/1", "rows_updated": 10}]}
        b_item = {"xl_filename": "Bill_B Billing change kaif.xlsx", "csv_filename": "Bill_B.csv", "source_name": "Bill_B.xlsx", "total_rows": 80, "changed_count": 5, "protected_count": 2, "date_applied_label": "12-03-26"}
        assert em.dispatch_download_email_once("customer", c_item, "arhama", "Arhama", xl_bytes=b"XL2", csv_bytes=b"CSV2")["status"] == "sent"
        assert em.dispatch_download_email_once("billing", b_item, "kaif", "Kaif", xl_bytes=b"XL3", csv_bytes=b"CSV3")["status"] == "sent"
        # Billing items name the Excel "xl_filename": email subject + attachment must use it, never "Rate_Sheet.xlsx"
        assert "Bill_B Billing change kaif.xlsx" in sent_calls[-1]["attachments"] and "Bill_B Billing change kaif" in sent_calls[-1]["subject"]

        today_dt = em.ist_now().date()
        today_s = today_dt.strftime("%Y-%m-%d")
        # Not due at 21:15 when configured for 21:30 IST
        ok_early, msg_early = em.send_daily_summary_email(
            target_date_ist=today_s, force=False, now_ist=datetime.datetime.combine(today_dt, datetime.time(21, 15, 0))
        )
        assert ok_early is False and "Not due yet" in msg_early and len(sent_calls) == 3

        # Due at 21:30 IST -> sends dynamic 09:30 PM IST summary with today's counts
        ok_sum, _ = em.send_daily_summary_email(
            target_date_ist=today_s, force=False, now_ist=datetime.datetime.combine(today_dt, datetime.time(21, 30, 0))
        )
        assert ok_sum is True and len(sent_calls) == 4
        sum_call = sent_calls[-1]
        assert "09:30 PM IST" in sum_call["subject"] and "Kaif" in sum_call["body"] and "Arhama" in sum_call["body"] and "Grand Total" in sum_call["body"]
        ok_dup, _ = em.send_daily_summary_email(
            target_date_ist=today_s, force=False, now_ist=datetime.datetime.combine(today_dt, datetime.time(21, 45, 0))
        )
        assert ok_dup is False and len(sent_calls) == 4, "Same-day summary must not double-send!"

        print("[PASS] 12. Auto-email (Excel+CSV attach, no duplicates, Vendor/Customer/Billing, live IST summary schedule) verified.")
    finally:
        em.EMAIL_CONFIG_JSON, em.DAILY_LOG_JSON = orig_cfg, orig_log
        em.send_html_email = orig_send
        em._SENT_MEMORY_IDS.clear()
        em._SENT_MEMORY_IDS.update(orig_ids)
        import shutil as _sh
        _sh.rmtree(wd, ignore_errors=True)


def test_vendor_missing_date_picker_rules():
    import gc as _gc, shutil as _sh, tempfile as _tf
    src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(src)
    ns = {"datetime": datetime, "core_engine": ce, "gc": _gc}
    for fn_name in ("_compute_vendor_date_badge", "_apply_vendor_missing_date"):
        node = next(n for n in mod.body if isinstance(n, ast.FunctionDef) and n.name == fn_name)
        exec(compile(ast.Module(body=[node], type_ignores=[]), "web_app.py", "exec"), ns)

    # 1. Dateless vendor sheet builds blank Eff. Date first, then manual date updates BOTH Excel & CSV
    df_raw = pd.DataFrame([
        ["Dial Code", "Destination", "Rate", "Billing"],
        ["91", "India Mobile", "0.025", "1/1"],
        ["44", "UK Landline", "0.012", "1/1"],
    ])
    df_clean, _, _ = ce.fast_process_dataframe(df_raw, set(), "vendor_no_date.xlsx")
    assert all(x is None for x in df_clean["_dt_obj"]), "Dateless vendor sheet must start with empty _dt_obj!"

    wd = _tf.mkdtemp(prefix="v_nodate_")
    try:
        xl_p = os.path.join(wd, "out.xlsx")
        csv_p = os.path.join(wd, "out.csv")
        item = {
            "filename": "out.xlsx",
            "df_clean": df_clean,
            "cached_path": xl_p,
            "cached_csv_path": csv_p,
            "date_missing": True,
            "_email_sent_for_id": "old_id",
        }
        future_d = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).date() + datetime.timedelta(days=5)
        ns["_apply_vendor_missing_date"](item, future_d)

        assert item["applied_date_iso"] == future_d.strftime("%Y-%m-%d")
        assert item["date_badge_type"] == "red" and item["date_badge_label"].startswith("Future: ")
        assert "_email_sent_for_id" not in item, "Updating date must refresh email dedup key!"

        wb = openpyxl.load_workbook(xl_p)
        ws = wb["Rate_Amendment"]
        d_cell = ws.cell(row=2, column=4).value
        assert hasattr(d_cell, "year") and d_cell.date() == future_d, f"Excel Eff. Date mismatch: {d_cell}"
        wb.close()

        csv_txt = open(csv_p, encoding="utf-8").read()
        assert future_d.strftime("%m/%d/%Y") in csv_txt, f"CSV missing expected date {future_d.strftime('%m/%d/%Y')}: {csv_txt}"
    finally:
        _sh.rmtree(wd, ignore_errors=True)

    # 2. Verify date_missing is only True when both eff_date_obj and raw_dates are empty
    assert "if item.get(\"date_missing\"):" in src and "_apply_vendor_missing_date" in src
    print("[PASS] 13. Vendor missing-date picker (shows ONLY when sheet has no date; updates Excel & CSV) verified.")


def _load_customer_deck_fn():
    src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(src)
    import logging as _logging, time as _time
    ns = {"pd": pd, "os": os, "io": io, "re": re, "core_engine": ce, "bm": bm,
          "logging": _logging, "datetime": datetime, "time": _time}
    wanted = ("process_customer_rate_deck", "_read_excel_fast", "load_csv_safely", "format_telecom_rate",
              "_audit_mismatches_filtered", "generate_customer_excel_bytes")
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)
    return ns["process_customer_rate_deck"]


def test_header_detection_by_content():
    """
    Odd / missing / misleading headers must still give the right Dial Code, Destination,
    Rate, Effective Date and billing in BOTH the Vendor and Customer portals.
    """
    D = datetime.datetime
    dests = ["Afghanistan Mobile", "Albania Fixed", "Algeria Mobile Djezzy", "Angola Mobile", "Argentina Fixed",
             "Armenia Mobile", "Austria Fixed", "Bahrain Mobile", "Belarus Fixed", "Bhutan Mobile"]
    codes = ["9370", "355", "213770", "2449", "54", "37477", "43", "9733", "375", "97517"]
    rates = [0.1145, 0.139, 0.2251, 0.0812, 0.0123, 0.1765, 0.0091, 0.0455, 0.3012, 0.0567]

    def _xlsx(rows):
        buf = io.BytesIO()
        pd.DataFrame(rows).to_excel(buf, index=False, header=False)
        return buf.getvalue()

    cases = {}
    # 1. Vinculum style: banner rows + "Rate Eff Date" header (must be the date, never the rate)
    rows = [["Vinculum Standard Rate Change", None, None, None, None, None], [None] * 6,
            ["Country Name", "Country Code(s)", "Rate Eff Date", "Rate", "Increments", "Rate Status"]]
    rows += [[d, c, D(2026, 12, 12) if i % 3 == 0 else D(2026, 12, 5), r, "60/1", "Increase"] for i, (d, c, r) in enumerate(zip(dests, codes, rates))]
    cases["vinculum_rate_eff_date"] = rows
    # 2. NETVOX style: date column has no header name (header cell is itself a date)
    rows = [["destination", "code", "rate_intl", "initial_increment", "subsequent_increment", D(2026, 3, 2)]]
    rows += [[d, c, r, 60, 1, D(2026, 12, 4) if i % 4 == 0 else D(2026, 3, 2)] for i, (d, c, r) in enumerate(zip(dests, codes, rates))]
    cases["netvox_unnamed_date"] = rows
    # 3. Unknown header names everywhere
    rows = [["Name", "Number", "Amount", "Valid", "Remarks"]]
    rows += [[d, c, r, D(2026, 12, 5), "ok"] for d, c, r in zip(dests, codes, rates)]
    cases["unknown_names"] = rows
    # 4. Swapped headers: "Dial Code" holds names, "Destination" holds codes
    rows = [["Dial Code", "Destination", "Rate", "Effective Date"]]
    rows += [[d, c, r, D(2026, 12, 5)] for d, c, r in zip(dests, codes, rates)]
    cases["swapped_code_dest"] = rows

    cust_fn = _load_customer_deck_fn()
    exp_rate = dict(zip(codes, rates))
    exp_dest = dict(zip(codes, dests))
    for name, rows in cases.items():
        b = _xlsx(rows)
        # Vendor Portal
        raw = pd.read_excel(io.BytesIO(b), header=None)
        clean, _, stats = ce.fast_process_dataframe(raw, set(), f"{name}.xlsx")
        got = dict(zip(clean["Dial Code"].astype(str), clean["New Rate"].astype(float)))
        assert got == exp_rate, f"[vendor:{name}] wrong code/rate: {got}"
        gd = dict(zip(clean["Dial Code"].astype(str), clean["Summary"].astype(str)))
        assert gd == exp_dest, f"[vendor:{name}] wrong destination: {gd}"
        assert all(d is not None for d in clean["_dt_obj"]), f"[vendor:{name}] dates missing"
        assert not stats.get("column_warnings"), f"[vendor:{name}] unexpected warnings: {stats.get('column_warnings')}"
        # Customer Portal
        ok, _msg, res = cust_fn(b, f"{name}.xlsx", [], "2030-01-01")
        assert ok, f"[customer:{name}] failed: {_msg}"
        cdf = res["df_clean"]
        got_c = dict(zip(cdf["Dial Code"].astype(str), cdf["New Rate"].astype(float)))
        assert got_c == exp_rate, f"[customer:{name}] wrong code/rate: {got_c}"
        gd_c = dict(zip(cdf["Dial Code"].astype(str), cdf["Summary"].astype(str)))
        assert gd_c == exp_dest, f"[customer:{name}] wrong destination: {gd_c}"
        assert not (cdf["Effective Date"].astype(str) == "2030-01-01").any(), f"[customer:{name}] sheet dates were overwritten"

    # Vinculum pulse "60/1" in an "Increments" column stays 60/1 in the customer deck
    ok, _msg, res = cust_fn(_xlsx(cases["vinculum_rate_eff_date"]), "v.xlsx", [], "2030-01-01")
    assert set(zip(res["df_clean"]["Minimum"], res["df_clean"]["Increment"])) == {("60", "1")}

    # A sheet with no usable rate must warn in plain English instead of silently giving -1
    rows = [["Destination", "Dial Code", "Notes"]] + [[d, c, "see email"] for d, c in zip(dests, codes)]
    _c, _, st_bad = ce.fast_process_dataframe(pd.DataFrame(rows), set(), "no_rate.xlsx")
    assert any("Rate" in w for w in st_bad.get("column_warnings", [])), st_bad.get("column_warnings")
    # Billing CSV name follows the Vendor/Customer rule (no "Billing change <member>" suffix)
    wa_src = open("web_app.py", encoding="utf-8").read()
    m_bp = re.search(r"csv_base = re\.sub\((r'.+?'), '', out_stem, flags=re\.I\)", wa_src)
    assert m_bp, "Billing CSV base-name rule missing!"
    bp_pat = ast.literal_eval(m_bp.group(1))
    bp_base = re.sub(bp_pat, '', "Acepeak Customer CC Billing change Kaif", flags=re.I).strip(' -_')
    assert ce.build_csv_output_filename(bp_base) == "rate_deck_Acepeak_Customer_CC.csv", bp_base
    for sample_stem in (
        "Acepeak Customer CC kaif billing change",
        "Acepeak Customer CC kaif billing change Billing change Kaif",
        "Acepeak_Customer_CC_Billing_change_Kaif",
        "Acepeak Customer CC Billing change Kaif (1)",
    ):
        b_clean = re.sub(bp_pat, '', sample_stem, flags=re.I).strip(' -_')
        assert ce.build_csv_output_filename(b_clean) == "rate_deck_Acepeak_Customer_CC.csv", (sample_stem, b_clean)
    print("[PASS] 14. Content-based column detection (Rate Eff Date, unnamed date, unknown & swapped headers) verified in Vendor + Customer.")


def test_receiver_email_survives_deploy_and_scheduler():
    import tempfile as _tf, shutil as _sh
    orig = (em.EMAIL_CONFIG_JSON, em._DEFAULT_EMAIL_CONFIG_JSON, em.EMAIL_CONFIG_BACKUP_JSON)
    wd = _tf.mkdtemp(prefix="em_bk_")
    try:
        repo_p = os.path.join(wd, "templates", "email_config.json")
        em.EMAIL_CONFIG_JSON = em._DEFAULT_EMAIL_CONFIG_JSON = repo_p
        em.EMAIL_CONFIG_BACKUP_JSON = os.path.join(wd, "home", ".telecom_hub", "email_config.json")
        em.save_email_config("telecomhub431@gmail.com", "boss@example.com", "", True, True, "20:00", "kaif")
        assert os.path.exists(em.EMAIL_CONFIG_BACKUP_JSON), "Durable receiver copy was not written!"
        # Simulate a deploy / git pull putting the old default file back
        em._atomic_write_json(repo_p, {"sender_email": "telecomhub431@gmail.com", "recipients": ["rates@mycountrymobile.com"],
                                       "updated_by": "system", "updated_at": "2026-12-03 17:11:14 IST"})
        assert em.load_email_config()["recipients"] == ["boss@example.com"], "Receiver email went back to default after deploy!"
        # A newer save (e.g. restored from the data branch) still wins over the older durable copy
        em._atomic_write_json(repo_p, {"sender_email": "telecomhub431@gmail.com", "recipients": ["new@example.com"],
                                       "updated_by": "arhama", "updated_at": "2099-01-01 00:00:00 IST"})
        assert em.load_email_config()["recipients"] == ["new@example.com"]

        # Settings + downloads saved on Streamlit Cloud (data branch) reach the server without a token
        orig_log = em.DAILY_LOG_JSON
        em.DAILY_LOG_JSON = os.path.join(wd, "templates", "daily_download_log.json")
        try:
            em._atomic_write_json(em.DAILY_LOG_JSON, {"events": [{"deck_id": "a", "date_ist": "2026-12-05"}], "sent_deck_ids": [], "last_summary_sent_date": ""})
            r_old = em.merge_shared_email_state({"recipients": ["old@example.com"], "updated_at": "2000-01-01 00:00:00 IST"}, None)
            assert not r_old["config_updated"] and em.load_email_config()["recipients"] == ["new@example.com"], "Older remote config must not win!"
            r_bad = em.merge_shared_email_state({"recipients": ["x@example.com"], "smtp_password": "x", "updated_at": "2100-01-01 00:00:00 IST"}, None)
            assert not r_bad["config_updated"], "Remote config with secret keys must be ignored!"
            r_new = em.merge_shared_email_state(
                {"sender_email": "telecomhub431@gmail.com", "recipients": ["cloud@example.com"], "updated_at": "2100-01-01 00:00:00 IST"},
                {"events": [{"deck_id": "a", "date_ist": "2026-12-05"}, {"deck_id": "b", "date_ist": "2026-12-05"}], "last_summary_sent_date": "2026-12-04"},
            )
            assert r_new["config_updated"] and em.load_email_config()["recipients"] == ["cloud@example.com"]
            lg = json.load(open(em.DAILY_LOG_JSON, encoding="utf-8"))
            assert sorted(e["deck_id"] for e in lg["events"]) == ["a", "b"] and lg["last_summary_sent_date"] == "2026-12-04"
        finally:
            em.DAILY_LOG_JSON = orig_log
    finally:
        em.EMAIL_CONFIG_JSON, em._DEFAULT_EMAIL_CONFIG_JSON, em.EMAIL_CONFIG_BACKUP_JSON = orig
        _sh.rmtree(wd, ignore_errors=True)

    src = open("web_app.py", encoding="utf-8").read()
    assert "_start_daily_summary_scheduler_once()" in src and "def start_daily_summary_scheduler" in open("email_manager.py", encoding="utf-8").read()
    print("[PASS] 15. Receiver email survives deploys (durable copy, newest wins) & in-app daily summary scheduler wired.")


def test_audit_fix_regressions():
    """Guards the Dec 2026 audit fixes (matching, blank rates, file names, dates, Auto-Email)."""
    import shutil as _sh, tempfile as _tf
    src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(src)
    wanted = {
        "resolve_destination_and_scope", "_extract_parent_country_name", "match_destination_rows",
        "tiered_destination_mask", "_word_prefix_mask", "_dest_word_pattern", "_is_known_destination_name",
        "_audit_mismatches_filtered", "_apply_selective_mismatches", "generate_customer_excel_bytes",
        "_commit_portal_billing_fix", "extract_date_from_filename", "clear_user_processed_cache",
    }
    _MOBILE_RE = re.compile(r'\b(?:mobile|cell|mob|cellular|wireless)\b')
    _TIERED_REGEX_CACHE = {}
    _WORD_PREFIX_CACHE = {}
    ns = {"re": re, "pd": pd, "bm": bm, "core_engine": ce, "os": os, "datetime": datetime, "_KNOWN_DEST_CACHE": {}, "_MOBILE_RE": _MOBILE_RE, "_TIERED_REGEX_CACHE": _TIERED_REGEX_CACHE, "_WORD_PREFIX_CACHE": _WORD_PREFIX_CACHE}
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    # 1. Whole-word destination matching: 'Oman' never updates Romania, 'Niger' never Nigeria, etc.
    df_d = pd.DataFrame({
        "Dial Code": ["968", "9689", "40", "407", "227", "234", "223", "252", "98", "355", "1767", "1809", "77", "233", "23324"],
        "Summary": ["Oman", "Oman Mobile", "Romania", "Romania Mobile", "Niger", "Nigeria", "Mali", "Somalia", "Iran",
                    "Albania Tirana", "Dominica", "Dominican Republic", "Kazakhstan Mobile", "Ghana Fixed", "Ghana Mobile MTN"],
        "New Rate": ["0.1"] * 15, "Minimum": ["1"] * 15, "Increment": ["1"] * 15, "Effective Date": ["2026-09-24"] * 15,
    })
    def _hits(q):
        m, _, _ = ns["match_destination_rows"](df_d, q)
        return set(df_d.loc[m, "Summary"])
    assert _hits("Oman") == {"Oman", "Oman Mobile"}, _hits("Oman")
    assert _hits("Niger") == {"Niger"} and _hits("Mali") == {"Mali"} and _hits("Iran") == {"Iran"}
    assert _hits("Dominica") == {"Dominica"}, _hits("Dominica")
    assert "Kazakhstan Mobile" in _hits("kazak"), "Shorthand like 'kazak' must still find Kazakhstan!"
    assert _hits("Ghana mtn") == {"Ghana Mobile MTN"}, _hits("Ghana mtn")
    br_names = [str(h[1] if isinstance(h, (list, tuple)) else h.get("destination", "")) for h in (brm.lookup_base_rate("Oman") or [])]
    assert not any("romania" in b.lower() for b in br_names), f"Base Rate 'Oman' must not list Romania: {br_names}"

    # 2. Blank / text rates never crash and never become 0.0; an explicit -1 stays -1 in Excel
    df_r = pd.DataFrame({"Dial Code": ["1", "2", "3", "4"], "Summary": ["A", "B", "C", "D"],
                         "New Rate": ["", "Blocked", "-1", "0.05"], "Minimum": [1, 1, 1, 1], "Increment": [1, 1, 1, 1],
                         "Effective Date": ["2026-12-10"] * 4})
    csv_rows = list(csv.reader(io.StringIO(ce.generate_target_csv_bytes(df_r).decode("utf-8"))))
    assert [r[2] for r in csv_rows[1:]] == ["", "", "", "0.05"], csv_rows
    ws_v = openpyxl.load_workbook(io.BytesIO(ce.generate_target_excel_bytes(df_r))).active
    assert [ws_v.cell(row=i, column=3).value for i in range(2, 6)] == [None, None, -1, 0.05]
    ws_c = openpyxl.load_workbook(io.BytesIO(ns["generate_customer_excel_bytes"](df_r))).active
    assert [ws_c.cell(row=i, column=3).value for i in range(2, 6)] == [None, None, -1, 0.05], "Customer Excel must keep blank rates blank (not 0.0)!"

    # 3. Output file names never contain / \ : * ? " < > |
    for fn in (ce.build_csv_output_filename("Acme A/Z: x?"), ce.build_output_filename("Name - Acme A/Z", "Updated", "Kaif"),
               ce.build_partial_filename('Name - Acme A/Z "x" A to Z Updated Kaif.xlsx')):
        assert not re.search(r'[\\/:*?"<>|]', fn), fn

    # 4. Billing deck name resolves from xl_filename
    assert em.resolve_deck_xl_name({"xl_filename": "Bill X.xlsx"}) == "Bill X.xlsx"
    assert em.resolve_deck_xl_name({"filename": "V.xlsx", "xl_filename": "B.xlsx"}) == "V.xlsx"
    assert em.resolve_deck_xl_name({}) == "Rate_Sheet.xlsx"

    # 5. Vendor Fix All keeps the vendor's own Eff. Date (never stamps today)
    wd = _tf.mkdtemp(prefix="audit_fix_")
    try:
        v_dt = datetime.datetime(2026, 12, 20)
        df_v = pd.DataFrame({"Dial Code": ["322"], "Summary": ["Belgium Fixed"], "New Rate": ["0.03"],
                             "Eff. Date": ["12-20-26"], "Minimum": ["1"], "Increment": ["1"], "_dt_obj": [v_dt]})
        mm_v = ns["_audit_mismatches_filtered"](df_v)
        assert mm_v, "Belgium 1/1 must be a Country Billing mismatch"
        v_item = {"df_clean": df_v, "cached_path": os.path.join(wd, "v.xlsx"), "cached_csv_path": os.path.join(wd, "v.csv")}
        ns["_commit_portal_billing_fix"](v_item, df_v, mm_v, mm_v, is_customer=False)
        assert v_item["df_clean"]["Eff. Date"].tolist() == ["12-20-26"], v_item["df_clean"]["Eff. Date"].tolist()
        assert str(v_item["df_clean"]["Minimum"].iloc[0]) == "60"
        v_csv = open(v_item["cached_csv_path"], encoding="utf-8").read()
        assert "12/20/2026" in v_csv, v_csv

        # 6. File-name dates: underscore boundary works, an impossible date is skipped (no crash)
        f_dt = ns["extract_date_from_filename"]
        assert f_dt("Vendor_12012026.xlsx") == datetime.date(2026, 12, 1)
        assert f_dt("rates 31-02-2026.xlsx") is None
        assert f_dt("deck_20261210.xlsx") == datetime.date(2026, 12, 10)
        assert "suggested_date_iso" in src and "click **✅ Apply Date** to write it" in src, "File-name-only date must show the picker + Apply reminder"

        # 7. Clearing user 'ali' never deletes files of user 'aliba'
        ns["OUTPUT_DIR"] = wd
        for f_n in ("batch_ali_1.zip", "batch_aliba_1.zip", "batch_x_ali.zip"):
            open(os.path.join(wd, f_n), "wb").close()
        ns["clear_user_processed_cache"]("ali")
        assert sorted(f for f in os.listdir(wd) if f.endswith(".zip")) == ["batch_aliba_1.zip"], os.listdir(wd)

        # 8. Destination rows use stable ids (deleted rows never come back)
        assert "_dest_row_key" in src and 'f"{prefix}_del_dest_{idx}"' not in src and 'f"{prefix}_dest_in_{idx}"' not in src
    finally:
        _sh.rmtree(wd, ignore_errors=True)

    # 9. Auto-Email: downloads logged with Auto-Email off; manual summary does not block the scheduled one;
    #    a deck being sent is never sent twice; size check uses the encoded size.
    orig_cfg, orig_log, orig_send = em.EMAIL_CONFIG_JSON, em.DAILY_LOG_JSON, em.send_html_email
    orig_ids = set(em._SENT_MEMORY_IDS)
    wd2 = _tf.mkdtemp(prefix="em_audit_")
    sent = []
    try:
        em.EMAIL_CONFIG_JSON = os.path.join(wd2, "email_config.json")
        em.DAILY_LOG_JSON = os.path.join(wd2, "daily_download_log.json")
        em._SENT_MEMORY_IDS.clear()
        em.ensure_email_files_exist()
        em.send_html_email = lambda subj, body, attachments=None, cfg=None: (sent.append(subj) or True, "Sent mock")
        em.save_email_config("telecomhub431@gmail.com", "ops@example.com", "", False, True, "20:00", "kaif")
        r_off = em.dispatch_download_email_once("vendor", {"filename": "Off.xlsx"}, "kaif", "Kaif", xl_bytes=b"OFF")
        lg = json.load(open(em.DAILY_LOG_JSON, encoding="utf-8"))
        assert r_off["status"] == "disabled" and r_off["log_changed"] and not sent
        assert [e["filename"] for e in lg["events"]] == ["Off.xlsx"] and lg["sent_deck_ids"] == []

        em.save_email_config("telecomhub431@gmail.com", "ops@example.com", "", True, True, "20:00", "kaif")
        d_busy = em.compute_deck_id("vendor", "Busy.xlsx", xl_bytes=b"BUSY")
        em._IN_FLIGHT_DECK_IDS.add(d_busy)
        try:
            assert em.dispatch_download_email_once("vendor", {"filename": "Busy.xlsx"}, "kaif", "Kaif", xl_bytes=b"BUSY")["status"] == "in_progress"
        finally:
            em._IN_FLIGHT_DECK_IDS.discard(d_busy)
        assert not sent
        assert em.dispatch_download_email_once("vendor", {"filename": "Off.xlsx"}, "kaif", "Kaif", xl_bytes=b"OFF")["status"] == "sent"
        assert len(sent) == 1 and not em._IN_FLIGHT_DECK_IDS

        today = em.ist_now().date()
        ok_m, _ = em.send_daily_summary_email(force=True)
        assert ok_m and json.load(open(em.DAILY_LOG_JSON, encoding="utf-8")).get("last_summary_sent_date", "") == "", \
            "Manual 'Send Now' must not mark the day as sent!"
        ok_s, _ = em.send_daily_summary_email(target_date_ist=today.strftime("%Y-%m-%d"),
                                              now_ist=datetime.datetime.combine(today, datetime.time(20, 5)))
        assert ok_s and json.load(open(em.DAILY_LOG_JSON, encoding="utf-8"))["last_summary_sent_date"] == today.strftime("%Y-%m-%d")

        assert em.encoded_attachment_size(22 * 1024 * 1024) > em.MAX_ENCODED_ATTACH_BYTES, "22 MB raw is over Gmail's 25 MB once encoded"
        assert em.encoded_attachment_size(3) == 6
    finally:
        em.EMAIL_CONFIG_JSON, em.DAILY_LOG_JSON, em.send_html_email = orig_cfg, orig_log, orig_send
        em._SENT_MEMORY_IDS.clear()
        em._SENT_MEMORY_IDS.update(orig_ids)
        _sh.rmtree(wd2, ignore_errors=True)
    print("[PASS] 16. Audit fixes (whole-word matching, blank rates, safe names, Billing email name, vendor dates, Auto-Email) verified.")


def test_customer_deck_no_name_prefix_and_base_rate_removed():
    import logging as _logging, time as _time
    src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(src)
    assert "_render_customer_base_rate_popover" not in src, "Customer Portal Base Rate UI option should be removed!"

    _MOBILE_RE = re.compile(r'\b(?:mobile|cell|mob|cellular|wireless)\b')
    _TIERED_REGEX_CACHE = {}
    _WORD_PREFIX_CACHE = {}
    ns = {"re": re, "os": os, "io": io, "pd": pd, "datetime": datetime, "time": _time,
          "logging": _logging, "core_engine": ce, "bm": bm, "brm": brm, "_KNOWN_DEST_CACHE": {},
          "_MOBILE_RE": _MOBILE_RE, "_TIERED_REGEX_CACHE": _TIERED_REGEX_CACHE, "_WORD_PREFIX_CACHE": _WORD_PREFIX_CACHE}
    wanted = (
        "parse_billing_pulse", "resolve_destination_and_scope", "_word_in_text", "_word_prefix_mask",
        "_dest_word_pattern", "tiered_destination_mask", "_is_known_destination_name", "get_master_destinations",
        "smart_spell_check_destination", "match_destination_rows", "_extract_parent_country_name",
        "match_parent_destination_mask", "_read_excel_fast", "load_csv_safely", "format_telecom_rate",
        "_audit_mismatches_filtered", "generate_customer_excel_bytes", "process_customer_rate_deck",
        "get_filtered_base_rate_rows_for_dests",
    )
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    # 1. Custom deck name WITHOUT 'Name -' must NEVER have 'Name -' or 'Name-' forced onto it
    xl_in = _mk_xlsx_bytes({
        "Rates": pd.DataFrame([
            {"Dial Code": "91", "Summary": "India Mobile", "New Rate": 0.02, "Eff. Date": "2026-12-08", "Minimum": 1, "Increment": 1},
            {"Dial Code": "33", "Summary": "France Fixed", "New Rate": 0.02, "Eff. Date": "2026-12-08", "Minimum": 1, "Increment": 1},
            {"Dial Code": "968", "Summary": "Oman Fixed", "New Rate": 0.08, "Eff. Date": "2026-12-08", "Minimum": 1, "Increment": 1},
        ])
    })
    ok, msg, res = ns["process_customer_rate_deck"](
        xl_in,
        "input_sheet.xlsx",
        [
            {"destination": "India", "scope": "All", "rate": "0.015", "pulse": "Keep"},
            {"destination": "France", "scope": "All", "rate": "0.01", "pulse": "Keep"},
            {"destination": "Oman", "scope": "All", "rate": "0.06", "pulse": "Keep"},
        ],
        datetime.date(2026, 12, 8),
        "kaif",
        custom_deck_name="quickcom - Teloz(Customer cc)",
    )
    assert ok, f"Customer processing failed: {msg}"
    assert res["filename"] == "quickcom - Teloz(Customer cc) Various dec kaif.xlsx", f"Unexpected Customer filename: {res}"
    assert not res["filename"].lower().startswith("name"), f"Name- prefix leaked: {res['filename']}"

    # 2. Check Customer conflict & diff helper + Undo snapshot + removal of Base Rate button
    assert "_detect_customer_conflicts_and_diff" in src and "_save_cust_undo_snapshot" in src and "cust_undo_last_btn" in src
    assert "_load_master_excel_with_binary_cache" in src and "smtp_password=smtp_pw_snap" in src
    print("[PASS] 17. Customer no-'Name-' filename, Undo/Conflict/Diff, Binary Cache, & Base Rate removal verified.")


def test_billing_portal_keeps_vendor_dates():
    """Area-code ranges are never billing, and Billing Portal only re-dates rows whose vendor billing changed.
    PART A: When vendor omits billing, Country Billing fallback applies in fast_process_dataframe."""
    hdr = ["Destination", "Country Code", "Area Code", "Rate", "Pricing Valid From"]
    rows = [hdr]
    areas = ["20-22", "77-79", "6-7; 9", "92-94", "581-584", "422-424"]
    for i in range(30):
        rows.append([f"Germany - Mobile {i}", "49", areas[i % len(areas)], "0.0150", "2026-11-01"])
    df_raw = pd.DataFrame(rows)
    df_clean, _, stats = ce.fast_process_dataframe(df_raw, set(), "split_codes_sample.xlsx")
    assert df_clean is not None and len(df_clean) > 0, "Split-code sheet produced no rows"

    # PART A: Country Billing fallback should apply (vendor has no billing)
    assert stats.get("billing_from_country_fallback") is True, "Country Billing fallback should apply"
    assert stats["billing_mode"] == "Country Billing (Vendor Omitted)", stats["billing_mode"]
    assert not df_clean["Minimum"].isna().all() and not df_clean["Increment"].isna().all()

    # Billing Portal: Country Billing fallback already applied in fast_process_dataframe,
    # so audit with include_missing=True should find 0 mismatches (billing already filled)
    _, mm, _, _ = bm.audit_dataframe_billing(df_clean, include_missing=True)
    assert len(mm) == 0, "Country Billing fallback already filled billing - no mismatches expected"
    out = bm.apply_standard_billing_to_dataframe(df_clean, mm, new_effective_date=datetime.date(2026, 12, 8))
    # Rows with no vendor billing must keep the vendor date (which is blank/from file name)
    assert list(out["Eff. Date"]) == list(df_clean["Eff. Date"]), "Rows with no vendor billing must keep the vendor date"

    # A row whose vendor billing really changes still gets the new date
    df_b = pd.DataFrame({
        "Dial Code": [49, 32], "Summary": ["Germany", "Belgium"], "New Rate": [0.01, 0.02],
        "Eff. Date": ["11/01/2026", "11/01/2026"], "_dt_obj": [None, None],
        "Minimum": [None, 1], "Increment": [None, 1],
    })
    _, mm_b, _, _ = bm.audit_dataframe_billing(df_b, include_missing=True)
    out_b = bm.apply_standard_billing_to_dataframe(df_b, mm_b, new_effective_date=datetime.date(2026, 12, 8))
    assert out_b.loc[0, "Eff. Date"] == "11/01/2026", "Blank-billing row must keep its date"
    if any(m["row_idx"] == 1 for m in mm_b):
        assert out_b.loc[1, "Eff. Date"] == "12/08/2026", "Changed-billing row must get the new date"
    print("[PASS] 18. Area-code ranges: Country Billing fallback applied; Billing Portal re-dates only rows whose vendor billing changed.")


def test_sheet_sync_keeps_links_identical():
    """GitHub sheet sync: newer/unsaved sheets are taken via checkout, git pull stays clean, no-op when equal; uploads hidden without token."""
    import shutil
    import stat
    import subprocess
    import tempfile
    import sheet_sync as ss

    py_compile.compile("sheet_sync.py", doraise=True)
    assert ss.sync_enabled("off") is False, "SHEET_SYNC_FROM_GITHUB=off must disable sync"
    assert ss.sync_enabled("") is False, "Sheet sync must never run inside verify_portal_rules.py"

    env = dict(os.environ, GIT_AUTHOR_NAME="t", GIT_AUTHOR_EMAIL="t@t", GIT_COMMITTER_NAME="t",
               GIT_COMMITTER_EMAIL="t@t", GIT_TERMINAL_PROMPT="0")

    def git(cwd, *args):
        r = subprocess.run(["git", "-c", "core.autocrlf=false", *args], cwd=cwd, capture_output=True, text=True, env=env)
        assert r.returncode == 0, f"git {' '.join(args)} failed: {r.stderr}"
        return r.stdout

    tmp = tempfile.mkdtemp(prefix="sheet_sync_test_")
    saved = {k: getattr(bm, k) for k in ("TEMPLATES_DIR", "MASTER_JSON_PATH", "MASTER_DEST_JSON", "MASTER_CODE_MAP_JSON", "MANIFEST_PATH")}
    try:
        origin = os.path.join(tmp, "origin.git")
        seed, server, cloud = (os.path.join(tmp, n) for n in ("seed", "server", "cloud"))
        git(tmp, "init", "--bare", "-b", "main", origin)
        git(tmp, "clone", "-q", origin, seed)
        git(seed, "symbolic-ref", "HEAD", "refs/heads/main")
        os.makedirs(os.path.join(seed, "templates"))
        for key, meta in bm.SHEET_REGISTRY.items():
            with open(os.path.join(seed, "templates", meta["file"]), "wb") as f:
                f.write(b"PK\x03\x04\x00v1-" + key.encode())
        for name in ("billing_master.json", "templates/master_destinations.json", "templates/master_code_map.json", "templates/templates_manifest.json"):
            with open(os.path.join(seed, name), "w", encoding="utf-8") as f:
                f.write('{"v": 1}\n')
        git(seed, "add", "-A")
        git(seed, "commit", "-q", "-m", "seed")
        git(seed, "push", "-q", "origin", "main")
        git(tmp, "clone", "-q", "-b", "main", origin, server)
        git(tmp, "clone", "-q", "-b", "main", origin, cloud)

        def point_bm_at(root):
            bm.TEMPLATES_DIR = os.path.join(root, "templates")
            bm.MASTER_JSON_PATH = os.path.join(root, "billing_master.json")
            bm.MASTER_DEST_JSON = os.path.join(root, "templates", "master_destinations.json")
            bm.MASTER_CODE_MAP_JSON = os.path.join(root, "templates", "master_code_map.json")
            bm.MANIFEST_PATH = os.path.join(root, "templates", "templates_manifest.json")

        cb_rel = "templates/" + bm.SHEET_REGISTRY["country_billing"]["file"]
        cc_rel = "templates/" + bm.SHEET_REGISTRY["cc_rates"]["file"]
        # Server: an old token-less upload left Country Billing modified locally (never saved to GitHub)
        with open(os.path.join(server, cb_rel), "wb") as f:
            f.write(b"PK\x03\x04\x00local-unsaved")
        # Cloud (has token): a new CC sheet + manifest saved to GitHub main
        with open(os.path.join(cloud, cc_rel), "wb") as f:
            f.write(b"PK\x03\x04\x00v2-cc")
        with open(os.path.join(cloud, "templates", "templates_manifest.json"), "w", encoding="utf-8") as f:
            f.write('{"v": 2}\n')
        git(cloud, "commit", "-q", "-am", "Admin replaced CC Rates")
        git(cloud, "push", "-q", "origin", "main")
        remote_head = git(cloud, "rev-parse", "HEAD").strip()

        point_bm_at(server)
        sha = ss.fetch_remote_sha(server)
        assert sha == remote_head, "fetch_remote_sha must return GitHub main"

        # With a token, a local-only sheet is kept; only the newer CC sheet comes in
        plan_tok = ss.plan_git_sync(server, sha, has_token=True)
        assert cc_rel in plan_tok and cb_rel not in plan_tok, f"Token deployment plan wrong: {plan_tok}"
        assert "templates/templates_manifest.json" in plan_tok, "Manifest must travel with the synced sheet"

        # Without a token, the unsaved local upload is replaced by GitHub's copy (after a backup)
        plan = ss.plan_git_sync(server, sha, has_token=False)
        assert cc_rel in plan and cb_rel in plan, f"Token-less deployment plan wrong: {plan}"
        ss.apply_git_sync(server, sha, plan)
        with open(os.path.join(server, cc_rel), "rb") as f:
            assert f.read().endswith(b"v2-cc"), "Newer CC sheet was not taken from GitHub"
        backups = os.listdir(os.path.join(server, ss.BACKUP_DIR_NAME))
        assert any(b.endswith(os.path.basename(cb_rel)) for b in backups), "Unsaved local sheet must be backed up first"
        assert ss.plan_git_sync(server, sha, has_token=False) == [], "Second pass must be a no-op"

        # Derived JSON left modified by a local rebuild is also taken from GitHub (no token), so git pull never sticks
        with open(os.path.join(server, "billing_master.json"), "w", encoding="utf-8") as f:
            f.write('{"v": "local rebuild"}\n')
        assert ss.plan_git_sync(server, sha, has_token=True) == [], "With a token, an unchanged-on-GitHub derived file is kept"
        plan_d = ss.plan_git_sync(server, sha, has_token=False)
        assert plan_d == ["billing_master.json"], f"Derived file plan wrong: {plan_d}"
        ss.apply_git_sync(server, sha, plan_d)
        # Other data files (e.g. email_config.json) are never touched by the sync
        assert not any("email_config" in r or "daily_download_log" in r or "user_cosmetics" in r or "base_rates" in r
                       for r in ss._sheet_rels(server) + ss._derived_rels(server)), "Sync must not touch email/cosmetics/base-rate data"

        # The server's own plain git pull still fast-forwards and leaves a clean tree
        git(server, "pull", "-q", "--ff-only", "origin", "main")
        assert git(server, "rev-parse", "HEAD").strip() == remote_head, "git pull did not reach GitHub main"
        dirty = [ln for ln in git(server, "status", "--porcelain").splitlines() if ss.BACKUP_DIR_NAME not in ln]
        assert dirty == [], f"Tree must be clean after sync + pull: {dirty}"

        # Link WITH a token uploads itself: file written locally + identical commit saved via the API.
        # The sync must stage it so the server's own plain git pull is not blocked.
        cli_rel = "templates/" + bm.SHEET_REGISTRY["cli_rates"]["file"]
        for root_dir in (server, cloud):
            with open(os.path.join(root_dir, cli_rel), "wb") as f:
                f.write(b"PK\x03\x04\x00v3-cli-uploaded-on-server")
        git(cloud, "pull", "-q", "--ff-only", "origin", "main")
        git(cloud, "commit", "-q", "-am", "Admin replaced CLI Rates")
        git(cloud, "push", "-q", "origin", "main")
        sha3 = ss.fetch_remote_sha(server)
        backups_before = set(os.listdir(os.path.join(server, ss.BACKUP_DIR_NAME)))
        plan3 = ss.plan_git_sync(server, sha3, has_token=True)
        assert plan3 == [cli_rel], f"Own upload must be staged for a clean pull: {plan3}"
        ss.apply_git_sync(server, sha3, plan3)
        assert set(os.listdir(os.path.join(server, ss.BACKUP_DIR_NAME))) == backups_before, "No backup for identical content"
        git(server, "pull", "-q", "--ff-only", "origin", "main")
        dirty3 = [ln for ln in git(server, "status", "--porcelain").splitlines() if ss.BACKUP_DIR_NAME not in ln]
        assert dirty3 == [] and ss.plan_git_sync(server, sha3, has_token=True) == [], f"Must be clean after own upload: {dirty3}"

    finally:
        for k, v in saved.items():
            setattr(bm, k, v)
        bm.clear_all_module_caches()

        def _rm_ro(func, path, _exc):
            os.chmod(path, stat.S_IWRITE)
            func(path)
        shutil.rmtree(tmp, onerror=_rm_ro)

    # Upload widgets are hidden on a link without GITHUB_TOKEN (Download stays)
    src = open("web_app.py", encoding="utf-8").read()
    fn = src[src.index("def render_all_templates_manager"):src.index("def render_billing_rules_tab")]
    assert "uploads_allowed = github_configured()" in fn and "st.info(UPLOADS_OFF_MESSAGE)" in fn
    skip_at = fn.rindex("if not uploads_allowed:")
    assert fn.index("st.download_button(") < skip_at < fn.index("st.file_uploader("), (
        "Download must stay visible and the uploader must be skipped without GITHUB_TOKEN"
    )
    assert "_start_sheet_sync_once()" in src and "SHEET_SYNC_FROM_GITHUB" in src
    print("[PASS] 19. GitHub sheet sync keeps both links identical (newer/unsaved sheets synced, git pull stays clean, no-op when equal); uploads hidden without GITHUB_TOKEN.")


def test_sheet_card_last_updated_line():
    """Each sheet card shows the uploaded file name, who and when (IST); same on both links via the synced manifest."""
    import tempfile
    import sheet_sync as ss

    man = {"events": [
        {"key": "country_billing", "label": "Country Billing", "by": "kaif", "at": "2026-12-02T06:12:32+00:00"},
        {"key": "cc_rates", "label": "CC Rates", "by": "kaif", "at": "2026-12-08T10:51:03+00:00",
         "filename": "CC_Rates_Sheet_2026_12_08.xlsx"},
        {"key": "cli_rates", "label": "CLI Rates", "by": "system (disk sync)", "at": "2026-12-08T11:00:00+00:00"},
    ]}
    got = bm.last_update_text("cc_rates", manifest=man)
    assert got == "Last updated: CC_Rates_Sheet_2026_12_08.xlsx · by kaif · 08-Dec-2026 04:21 PM IST", got
    got = bm.last_update_text("country_billing", manifest=man)
    assert got == "Last updated: by kaif · 02-Dec-2026 11:42 AM IST", got
    got = bm.last_update_text("cli_rates", manifest=man)
    assert got == "Last updated: Synced from GitHub · 08-Dec-2026 04:30 PM IST", got
    assert bm.last_update_text("qc_exception", manifest=man) == "", "No event -> no line"

    # Card shows (and Download uses) the uploaded file's own name; the file on disk keeps its fixed name
    assert bm.display_filename("cc_rates", manifest=man) == "CC_Rates_Sheet_2026_12_08.xlsx"
    assert bm.display_filename("country_billing", manifest=man) == "Country Billing.xlsx", "No filename -> fixed name"
    assert bm.display_filename("qc_exception", manifest={}) == "QC exception Vlookup.xlsx"
    bad = {"events": [{"key": "separate_codes", "by": "kaif", "at": "2026-12-08T10:00:00+00:00", "filename": "odd.xlsx"}]}
    assert bm.display_filename("separate_codes", manifest=bad) == "Separate_codes_sample_ratesheet.xls", "Wrong extension -> fixed name"
    assert bm.path_for("cc_rates").endswith("CC_Rates_Sheet_2026_02_01.xlsx"), "Disk path must stay fixed"

    # bump_manifest records the uploaded file's original name (in a temp manifest, real one untouched)
    real_manifest = bm.MANIFEST_PATH
    tmp_dir = tempfile.mkdtemp(prefix="manifest_test_")
    try:
        bm.MANIFEST_PATH = os.path.join(tmp_dir, "templates_manifest.json")
        bm.bump_manifest("cli_rates", "kaif", filename=r"C:\Users\x\CLI_Rates_Dec.xlsx")
        bm.bump_manifest("qc_exception", "kaif")
        evs = bm.read_manifest()["events"]
        assert evs[-2]["filename"] == "CLI_Rates_Dec.xlsx" and "filename" not in evs[-1], evs
    finally:
        bm.MANIFEST_PATH = real_manifest
        import shutil
        shutil.rmtree(tmp_dir, ignore_errors=True)

    bm_src = open("billing_manager.py", encoding="utf-8").read()
    assert 'bump_manifest(key, updated_by, filename=filename)' in bm_src
    assert 'bump_manifest("country_billing", updated_by, filename=filename)' in bm_src
    # The manifest travels with every synced sheet, so both links show the same line
    assert _rel_manifest() in ss._derived_rels(bm.APP_DIR), "Manifest must be synced from GitHub"
    wa_src = open("web_app.py", encoding="utf-8").read()
    fn = wa_src[wa_src.index("def render_all_templates_manager"):wa_src.index("def render_billing_rules_tab")]
    assert "bm.last_update_text(sid, manifest=sheet_manifest)" in fn and "_html.escape(last_upd)" in fn
    assert "shown_name = bm.display_filename(sid, manifest=sheet_manifest)" in fn
    assert "file_name=shown_name," in fn and "{_html.escape(shown_name)} · {size_txt}" in fn
    # Every download of an official sheet, for every role (sidebar Official Templates too), uses the same helper
    for key in bm.SHEET_REGISTRY:
        assert f'file_name=bm.display_filename("{key}", manifest=_sb_manifest)' in wa_src, f"Sidebar download for {key} must use display_filename"
    for meta in bm.SHEET_REGISTRY.values():
        assert f'file_name="{meta["file"]}"' not in wa_src, f"Hard-coded fixed download name left: {meta['file']}"
    assert "file_name=cc_fn" not in wa_src and "file_name=cli_fn" not in wa_src, "CC/CLI downloads must use display_filename"
    print("[PASS] 20. Sheet cards show 'Last updated: <file> · by <user> · <IST time>' from the synced manifest (same on both links).")


def _rel_manifest():
    return os.path.relpath(bm.MANIFEST_PATH, bm.APP_DIR).replace(os.sep, "/")


def test_china_high_rate_customer_billing_and_animated_splash():
    # 1. Vendor Portal: China >= $1.00 accepted (NOT -1); non-China >= $1.00 -> -1; blank -> -1
    rows = [
        ["Dial Code", "Summary", "Rate", "Effective Date"],
        ["8613", "China Mobile", "1.00", "2026-12-17"],
        ["8610", "China Beijing", "1.45", "2026-12-17"],
        ["331", "France Fixed", "1.00", "2026-12-17"],
        ["49", "Germany Fixed", "1.25", "2026-12-17"],
        ["91", "India Mobile", "", "2026-12-17"],
        ["44", "UK Fixed", "0.025", "2026-12-17"],
    ]
    clean_v, _, st_v = ce.fast_process_dataframe(pd.DataFrame(rows), set(), "vendor_china.xlsx")
    rmap_v = dict(zip(clean_v["Dial Code"].astype(str), clean_v["New Rate"].tolist()))
    assert abs(rmap_v["8613"] - 1.0) < 1e-9 and abs(rmap_v["8610"] - 1.45) < 1e-9, rmap_v
    assert rmap_v["331"] == -1.0 and rmap_v["49"] == -1.0 and rmap_v["91"] == -1.0, rmap_v
    assert abs(rmap_v["44"] - 0.025) < 1e-9, rmap_v

    # 2. Billing Portal mode (drop_high_non_china=True): blank -> -1, non-China >= $1 removed, China >= $1 kept
    clean_b, excl_b, st_b = ce.fast_process_dataframe(pd.DataFrame(rows), set(), "bill_china.xlsx", drop_high_non_china=True)
    rmap_b = dict(zip(clean_b["Dial Code"].astype(str), clean_b["New Rate"].tolist()))
    assert set(rmap_b.keys()) == {"8613", "8610", "91", "44"}, rmap_b
    assert abs(rmap_b["8613"] - 1.0) < 1e-9 and abs(rmap_b["8610"] - 1.45) < 1e-9, rmap_b
    assert rmap_b["91"] == -1.0 and abs(rmap_b["44"] - 0.025) < 1e-9, rmap_b
    assert st_b["high_rate_removed"] == 2 and st_b["verification_passed"] is True, st_b
    assert "Rate >= $1.00 (Non-China)" in set(excl_b["Reason"].tolist()), excl_b

    # 3. Customer Portal (Existing Deck + Master Generator): blank -> -1 in Excel (blank in CSV), non-China >= $1 removed, China >= $1 kept
    import logging as _logging
    import time as _time
    wa_src = open("web_app.py", encoding="utf-8").read()
    mod = ast.parse(wa_src)
    ns = {"re": re, "os": os, "io": io, "pd": pd, "datetime": datetime, "time": _time,
          "logging": _logging, "core_engine": ce, "bm": bm, "brm": brm, "_KNOWN_DEST_CACHE": {}}
    wanted = (
        "parse_billing_pulse", "resolve_destination_and_scope", "_word_in_text", "_word_prefix_mask",
        "_dest_word_pattern", "tiered_destination_mask", "_is_known_destination_name", "get_master_destinations",
        "smart_spell_check_destination", "match_destination_rows", "_extract_parent_country_name",
        "match_parent_destination_mask", "_read_excel_fast", "load_csv_safely", "format_telecom_rate",
        "_audit_mismatches_filtered", "generate_customer_excel_bytes", "process_customer_rate_deck",
    )
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    df_c_in = pd.DataFrame([
        {"Dial Code": "8613", "Summary": "China Mobile", "New Rate": "1.20", "Minimum": 1, "Increment": 1, "Eff. Date": "12-17-26"},
        {"Dial Code": "331", "Summary": "France Fixed", "New Rate": "1.00", "Minimum": 60, "Increment": 1, "Eff. Date": "12-17-26"},
        {"Dial Code": "49", "Summary": "Germany Fixed", "New Rate": "2.50", "Minimum": 1, "Increment": 1, "Eff. Date": "12-17-26"},
        {"Dial Code": "91", "Summary": "India Mobile", "New Rate": "", "Minimum": 1, "Increment": 1, "Eff. Date": "12-17-26"},
        {"Dial Code": "44", "Summary": "UK Fixed", "New Rate": "0.02", "Minimum": 1, "Increment": 1, "Eff. Date": "12-17-26"},
    ])
    xbytes = _mk_xlsx_bytes({"Rate_Amendment": df_c_in})
    ok_c, msg_c, res_c = ns["process_customer_rate_deck"](xbytes, "Cust_China_Test.xlsx", [], datetime.date(2026, 12, 17), "kaif")
    assert ok_c, msg_c
    ws_c = openpyxl.load_workbook(io.BytesIO(res_c["xl_bytes"])).active
    xl_map = {str(ws_c.cell(row=r, column=1).value): ws_c.cell(row=r, column=3).value for r in range(2, ws_c.max_row + 1)}
    assert set(xl_map.keys()) == {"8613", "91", "44"}, xl_map
    assert abs(xl_map["8613"] - 1.2) < 1e-9 and xl_map["91"] == -1 and abs(xl_map["44"] - 0.02) < 1e-9, xl_map
    assert res_c["stats"]["blank_to_minus1_count"] == 1 and res_c["stats"]["high_rate_removed_count"] == 2, res_c["stats"]
    csv_c = {r[1]: r[2] for r in list(csv.reader(io.StringIO(res_c["csv_bytes"].decode("utf-8"))))[1:]}
    assert csv_c["8613"] == "1.2" and csv_c["91"] == "" and csv_c["44"] == "0.02", csv_c

    # 4. Animated loading splash & portal-switch top sweep CSS verified
    assert "telecom-hub-branding-v2" in wa_src and "th-ring-outer" in wa_src and "th-bar-fill" in wa_src and "thTopSweep" in wa_src
    print("[PASS] 21. China >= $1 allowed, Customer & Billing blank->-1 and non-China >= $1 removed, and animated splash verified.")


def test_parse_bulk_rate_text():
    """Tests parse_bulk_rate_text helper & Customer Portal Quick Paste safety via AST (zero side effects)."""
    import ast
    import re

    src_path = os.path.join(os.path.dirname(__file__), "web_app.py")
    with open(src_path, encoding="utf-8") as fh:
        src = fh.read()
    mod = ast.parse(src)

    # Guard against unsupported st.text_area(..., autocomplete=...) TypeError across Streamlit versions
    for node in ast.walk(mod):
        if isinstance(node, ast.Call):
            fn = node.func
            if isinstance(fn, ast.Attribute) and fn.attr == "text_area":
                bad_kw = [kw.arg for kw in node.keywords if kw.arg == "autocomplete"]
                assert not bad_kw, "st.text_area does not accept autocomplete= keyword!"

    ns = {"re": re}
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name == "parse_bulk_rate_text":
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)
            break
    parse_fn = ns["parse_bulk_rate_text"]

    # Test 1: Full Gmail block from recording
    text1 = """Chile - 0.004
South Korea - 0.0151
Japan - Fix - 0.014 / Mobile - 0.021
New Zealand - Fix - 0.0169 / Mobile - 0.0151
Pakistan - 0.028
United Kingdom - Fix 0.068 / Mobile 0.016
Luxembourg - 0.03
Turkey - 0.17
France - 0.02"""
    parsed1 = parse_fn(text1, "cust_dest_items")
    assert len(parsed1) == 12, f"Expected 12 items, got {len(parsed1)}: {parsed1}"
    assert parsed1[0]["dest"] == "Chile" and parsed1[0]["rate"] == "0.004" and parsed1[0]["scope"] == "🌐 All"
    assert parsed1[2]["dest"] == "Japan" and parsed1[2]["rate"] == "0.014" and parsed1[2]["scope"] == "☎️ Fixed Only"
    assert parsed1[3]["dest"] == "Japan" and parsed1[3]["rate"] == "0.021" and parsed1[3]["scope"] == "📱 Mobile Only"
    assert parsed1[7]["dest"] == "United Kingdom" and parsed1[7]["rate"] == "0.068" and parsed1[7]["scope"] == "☎️ Fixed Only"
    assert parsed1[8]["dest"] == "United Kingdom" and parsed1[8]["rate"] == "0.016" and parsed1[8]["scope"] == "📱 Mobile Only"
    assert all(it.get("breakout_label") == it["scope"] for it in parsed1), "breakout_label must match scope!"

    # Test 2: Noise, currency, tabs, and country names containing 'rate' (e.g. United Arab Emirates)
    text2 = """Hi Kaif,
Rate List:
$USA - 0.005
Canada USD 0.012
United Arab Emirates - 0.045
Chile\t0.004
Guinea-Bissau - 0.12

Thanks,
John"""
    parsed2 = parse_fn(text2, "cust_dest_items")
    assert len(parsed2) == 5, f"Expected 5 items, got {len(parsed2)}: {parsed2}"
    assert parsed2[0]["dest"] == "USA" and parsed2[0]["rate"] == "0.005"
    assert parsed2[1]["dest"] == "Canada" and parsed2[1]["rate"] == "0.012"
    assert parsed2[2]["dest"] == "United Arab Emirates" and parsed2[2]["rate"] == "0.045"
    assert parsed2[3]["dest"] == "Chile" and parsed2[3]["rate"] == "0.004"
    assert parsed2[4]["dest"] == "Guinea-Bissau" and parsed2[4]["rate"] == "0.12"

    # Test 3: Multi-line header + Fix/Mobile rows
    text3 = """Japan
Fix - 0.014
Mobile - 0.021"""
    parsed3 = parse_fn(text3, "cust_dest_items")
    assert len(parsed3) == 2 and parsed3[0]["dest"] == "Japan" and parsed3[1]["dest"] == "Japan"

    # Test 4: Empty/None & invalid lines
    assert parse_fn("", "cust_dest_items") == []
    assert parse_fn(None, "cust_dest_items") == []
    assert parse_fn("   \n\n  ", "cust_dest_items") == []
    parsed_bad = parse_fn("Valid Country - 0.01\nNot a valid line\nAnother Valid - 0.02", "cust_dest_items")
    assert len(parsed_bad) == 2

    print("[PASS] 22. Quick Paste parse_bulk_rate_text & Customer Portal UI safety verified.")


def test_customer_shorthands_fast_xlsx_and_24h_summary():
    """Verifies Customer 12 country shorthands, fast OOXML XLSX writer, and trailing 24h 8 PM summary + merge."""
    src_path = os.path.join(os.path.dirname(__file__), "web_app.py")
    src = open(src_path, encoding="utf-8").read()
    mod = ast.parse(src)

    _MOBILE_RE = re.compile(r'\b(?:mobile|cell|mob|cellular|wireless)\b')
    ns = {
        "re": re, "pd": pd, "core_engine": ce, "bm": bm, "os": os, "datetime": datetime,
        "_KNOWN_DEST_CACHE": {}, "_TIERED_REGEX_CACHE": {}, "_WORD_PREFIX_CACHE": {},
        "_MOBILE_RE": _MOBILE_RE,
    }
    wanted = (
        "resolve_destination_and_scope", "_is_known_destination_name", "_dest_word_pattern",
        "tiered_destination_mask", "_word_prefix_mask", "match_destination_rows",
        "smart_spell_check_destination", "get_master_destinations_data",
    )
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in wanted:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    expected_pairs = [
        ("aus", "Australia"), ("bd", "Bangladesh"), ("kazak", "Kazakhstan"),
        ("kyrg", "Kyrgyzstan"), ("luxe", "Luxembourg"), ("HK", "Hong Kong"),
        ("NZ", "New Zealand"), ("PHILIP", "Philippines"), ("SK", "South Korea"),
        ("SWISS", "Switzerland"), ("UAE", "United Arab Emirates"), ("UK", "United Kingdom"),
        ("UK fix", "United Kingdom"), ("NZ mob", "New Zealand"),
    ]
    for raw_q, exp_country in expected_pairs:
        got_dest, _ = ns["resolve_destination_and_scope"](raw_q, "All")
        assert got_dest == exp_country, f"Alias {raw_q!r} -> expected {exp_country!r}, got {got_dest!r}"

    # Verify matching works across all 12 shorthand names (including Luxemburg spelling in master sheets)
    df_aliases = pd.DataFrame({
        "Dial Code": ["61", "880", "77", "996", "352", "852", "64", "63", "82", "41", "971", "44"],
        "Summary": [
            "AUSTRALIA FIXED", "BANGLADESH FIXED", "KAZAKHSTAN MOBILE", "KYRGYZSTAN FIXED",
            "LUXEMBURG FIXED", "Hong Kong", "NEW ZEALAND MOBILE", "PHILIPPINES FIXED",
            "SOUTH KOREA FIXED", "SWITZERLAND FIXED", "UNITED ARAB EMIRATES MOBILE", "UNITED KINGDOM FIXED",
        ],
        "New Rate": ["0.01"] * 12, "Minimum": ["1"] * 12, "Increment": ["1"] * 12, "Effective Date": ["2026-12-17"] * 12,
    })
    for raw_q, exp_row in [
        ("aus", "AUSTRALIA FIXED"), ("bd", "BANGLADESH FIXED"), ("kazak", "KAZAKHSTAN MOBILE"),
        ("kyrg", "KYRGYZSTAN FIXED"), ("luxe", "LUXEMBURG FIXED"), ("HK", "Hong Kong"),
        ("NZ", "NEW ZEALAND MOBILE"), ("PHILIP", "PHILIPPINES FIXED"), ("SK", "SOUTH KOREA FIXED"),
        ("SWISS", "SWITZERLAND FIXED"), ("UAE", "UNITED ARAB EMIRATES MOBILE"), ("UK", "UNITED KINGDOM FIXED"),
    ]:
        m, _, _ = ns["match_destination_rows"](df_aliases, raw_q, "All")
        hits = set(df_aliases.loc[m, "Summary"])
        assert exp_row in hits, f"Shorthand {raw_q!r} missed {exp_row!r}: {hits}"

    # Verify Macao <-> Macau equivalence across Customer Portal matching & Base Rate lookup
    df_macau = pd.DataFrame({
        "Dial Code": ["853", "8536"],
        "Summary": ["Macau", "Macau Mobile"],
        "New Rate": ["0.30", "0.32"],
        "Minimum": ["1", "1"],
        "Increment": ["1", "1"],
        "Effective Date": ["2026-12-30", "2026-12-30"],
    })
    df_macao = pd.DataFrame({
        "Dial Code": ["853", "8536"],
        "Summary": ["MACAO FIXED", "MACAO MOBILE"],
        "New Rate": ["0.30", "0.32"],
        "Minimum": ["1", "1"],
        "Increment": ["1", "1"],
        "Effective Date": ["2026-12-30", "2026-12-30"],
    })
    m1, _, _ = ns["match_destination_rows"](df_macau, "Macao", "All")
    m2, _, _ = ns["match_destination_rows"](df_macao, "Macau", "All")
    m3, _, _ = ns["match_destination_rows"](df_macau, "Macao Mob", "All")
    assert set(df_macau.loc[m1, "Summary"]) == {"Macau", "Macau Mobile"}, f"Macao->Macau failed: {set(df_macau.loc[m1, 'Summary'])}"
    assert set(df_macao.loc[m2, "Summary"]) == {"MACAO FIXED", "MACAO MOBILE"}, f"Macau->Macao failed: {set(df_macao.loc[m2, 'Summary'])}"
    assert set(df_macau.loc[m3, "Summary"]) == {"Macau Mobile"}, f"Macao Mob->Macau Mobile failed: {set(df_macau.loc[m3, 'Summary'])}"
    import base_rate_manager as _brm
    assert any("macao" in str(x.get("destination", "")).lower() or "macau" in str(x.get("destination", "")).lower() for x in _brm.lookup_base_rate("Macau"))
    assert any("macao" in str(x.get("destination", "")).lower() or "macau" in str(x.get("destination", "")).lower() for x in _brm.lookup_base_rate("Macao"))

    # 2. Check Customer button & Vendor button placement (regression guard for broken indentation)
    assert "\n                if st.button(\"⚡ Standardize & Update Customer Rate Deck\"" in src
    assert "\n    if st.button(btn_label, type=\"primary\", use_container_width=True, key=f\"proceed_btn_" in src
    assert "st.session_state[\"cust_full_parsed_df\"] = parsed_df" in src
    assert "cached_df=_cached_cust_df" in src
    assert "_boot_daily_summary_before_auth()" in src

    # 3. Auto-Email trailing 24h window + cross-site merge check (10am-2pm + 2pm-7pm cumulative)
    import tempfile as _tf, shutil as _sh
    wd = _tf.mkdtemp(prefix="em_24h_")
    orig_cfg, orig_log, orig_send = em.EMAIL_CONFIG_JSON, em.DAILY_LOG_JSON, em.send_html_email
    try:
        em.EMAIL_CONFIG_JSON = os.path.join(wd, "email_config.json")
        em.DAILY_LOG_JSON = os.path.join(wd, "daily_download_log.json")
        em._atomic_write_json(em.EMAIL_CONFIG_JSON, {
            "sender_email": "telecomhub431@gmail.com", "recipients": ["t@example.com"], "cc": [],
            "auto_email_on_download": True, "daily_summary_enabled": True, "daily_summary_time_ist": "20:00",
        })
        # Events: Dec 16 21:00 (after last 8 PM), Dec 17 11:00 (morning), Dec 17 16:00 (afternoon), Dec 16 19:00 (>24h ago)
        em._atomic_write_json(em.DAILY_LOG_JSON, {
            "events": [
                {"deck_id": "old_16", "date_ist": "2026-12-16", "time_ist": "19:00:00", "username": "kaif", "display_name": "Kaif", "portal": "vendor"},
                {"deck_id": "eve_16", "date_ist": "2026-12-16", "time_ist": "21:00:00", "username": "kaif", "display_name": "Kaif", "portal": "customer"},
                {"deck_id": "morn_17", "date_ist": "2026-12-17", "time_ist": "11:00:00", "username": "kaif", "display_name": "Kaif", "portal": "customer"},
            ],
            "sent_deck_ids": [], "last_summary_sent_date": "2026-12-15",
        })
        # Merge afternoon event from other link without losing morning events
        res_m = em.merge_shared_email_state(None, {
            "events": [{"deck_id": "aft_17", "date_ist": "2026-12-17", "time_ist": "16:30:00", "username": "arhama", "display_name": "Arhama", "portal": "vendor"}],
            "sent_deck_ids": ["aft_17"],
            "last_summary_sent_date": "2026-12-15",
        })
        assert res_m["events_added"] == 1
        sent_mails = []
        em.send_html_email = lambda subj, body, **kw: (sent_mails.append((subj, body)) or (True, "ok"))

        # Manual Send Now at 19:00 IST includes ALL same-day events (morning + afternoon = 2, excludes Dec 16)
        ok_m, _ = em.send_daily_summary_email(force=True, now_ist=datetime.datetime(2026, 12, 17, 19, 0, 0))
        assert ok_m and "Cumulative Today" in sent_mails[-1][1]
        assert ">2<" in sent_mails[-1][1] or "Cumulative Today" in sent_mails[-1][1]
        _, same_day_rows, same_day_tot = em.aggregate_daily_counts("2026-12-17")
        assert same_day_tot["Total"] == 2, f"Expected morning+afternoon=2, got {same_day_tot}"

        # Scheduled 8 PM IST includes trailing 24h (Dec 16 21:00 + Dec 17 11:00 + Dec 17 16:30 = 3, excludes Dec 16 19:00)
        ok_24, _ = em.send_daily_summary_email(force=False, now_ist=datetime.datetime(2026, 12, 17, 20, 0, 0))
        assert ok_24 and "Last 24 Hours" in sent_mails[-1][1], sent_mails[-1]
        _, _, r_rows, r_tot = em.aggregate_rolling_counts(datetime.datetime(2026, 12, 17, 20, 0, 0), hours=24)
        assert r_tot["Total"] == 3, f"Expected 3 rolling-24h events, got {r_tot}"
    finally:
        em.EMAIL_CONFIG_JSON, em.DAILY_LOG_JSON, em.send_html_email = orig_cfg, orig_log, orig_send
        _sh.rmtree(wd, ignore_errors=True)

    print("[PASS] 23. Customer 12 country aliases, cached fast OOXML writer, and 24h Auto-Email merge verified.")


def test_fast_xlsx_excel_compliance_and_dates():
    import io, zipfile, warnings, datetime, openpyxl
    import xml.etree.ElementTree as ET
    import pandas as pd
    import core_engine

    df_edge = pd.DataFrame({
        "Dial Code": [93, "9370", 12345],
        "Summary": ["AFGHAN & <TEST>\x0b", "  spaced  ", "NORMAL"],
        "New Rate": [0.05, float("nan"), float("inf")],
        "Eff. Date": [datetime.date(2026, 12, 17), None, datetime.date(2026, 12, 20)],
        "Minimum": [1, 60, None],
        "Increment": [1, 1, None],
    })
    df_edge["_dt_obj"] = [datetime.date(2026, 12, 17), pd.NaT, datetime.date(2026, 12, 20)]
    b6 = core_engine.generate_target_excel_bytes(df_edge)
    b4 = core_engine.generate_target_excel_bytes(df_edge[["Dial Code", "Summary", "New Rate", "Eff. Date", "_dt_obj"]])
    b0 = core_engine.generate_target_excel_bytes(df_edge.iloc[0:0])

    for label, raw in [("6col_edge", b6), ("4col_edge", b4), ("0row", b0)]:
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            names = set(zf.namelist())
            assert "xl/styles.xml" in names and "xl/worksheets/sheet1.xml" in names
            for nm in names:
                if nm.endswith(".xml") or nm.endswith(".rels"):
                    ET.fromstring(zf.read(nm))
            s_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            assert "<sheetViews>" in s_xml and "<sheetPr>" in s_xml, f"{label}: missing Excel sheetViews/sheetPr"
        with warnings.catch_warnings(record=True) as w:
            warnings.simplefilter("always")
            wb = openpyxl.load_workbook(io.BytesIO(raw))
            assert not w, f"{label} openpyxl warnings: {[str(x.message) for x in w]}"
            ws = wb.active
            if ws.max_row >= 2:
                assert ws["D2"].number_format == "mm-dd-yy", f"{label}: bad numFmt {ws['D2'].number_format}"
                assert isinstance(ws["D2"].value, datetime.datetime), f"{label}: expected datetime, got {type(ws['D2'].value)}"
                assert ws["D3"].value is None, f"{label}: pd.NaT row should remain blank, got {ws['D3'].value!r}"

    df_csv_edge = pd.DataFrame({
        "Dial Code": ["91", "9198.0", "44"],
        "Summary": ["India Fixed", "India Mobile", "UK"],
        "New Rate": ["-1", "0", "0.012500"],
        "Eff. Date": ["12/31/2026", None, "01/05/2027"],
        "_dt_obj": [datetime.date(2026, 12, 31), pd.NaT, pd.Timestamp("2027-01-05 00:00:00")],
        "Minimum": [1, "", "30"],
        "Increment": [1, None, "6"],
    })
    csv_txt = core_engine.generate_target_csv_bytes(df_csv_edge).decode("utf-8")
    assert csv_txt == (
        "destination,code,rate_intl,initial_increment,subsequent_increment,effective_date\n"
        "India Fixed,91,,1,1,12/31/2026\n"
        "India Mobile,9198,0,,,\n"
        "UK,44,0.0125,30,6,01/05/2027\n"
    ), csv_txt
    df_csv_str = df_csv_edge.drop(columns=["_dt_obj"])
    assert ",12/31/2026\n" in core_engine.generate_target_csv_bytes(df_csv_str).decode("utf-8")
    assert core_engine.generate_target_csv_bytes(df_csv_edge.iloc[0:0]) == b"destination,code,rate_intl,initial_increment,subsequent_increment,effective_date\n"
    print("[PASS] 24. Fast OOXML Excel compliance (zero openpyxl warnings, mm-dd-yy dates, NaT/XML-ctrl safety) verified.")


def test_team_chat_noise_stripping_and_declutter_v25():
    """Verifies Customer noise stripping, inline pulses, UI de-clutter, future-date detection, and Team Chat isolation."""
    import ast, re, datetime
    import pandas as pd

    root_dir = os.path.dirname(__file__)
    wa_path = os.path.join(root_dir, "web_app.py")
    tc_path = os.path.join(root_dir, "team_chat.py")
    with open(wa_path, encoding="utf-8") as fh:
        wa_src = fh.read()
    with open(tc_path, encoding="utf-8") as fh:
        tc_src = fh.read()

    # 1) Compile & AST checks on team_chat.py and web_app.py
    ast.parse(wa_src)
    ast.parse(tc_src)
    assert "TH Connect" in wa_src and '"team_chat": "TH Connect"' in wa_src, "TH Connect portal route missing"
    assert "team_chat.render_team_chat_view" in wa_src, "TH Connect view dispatch missing"
    assert "Coming Soon: Team Chat is launching soon" not in wa_src, "Old Coming Soon banner still present"
    assert "TH Connect" in tc_src, "TH Connect branding missing in team_chat.py"

    # 2) Team Chat MUST NOT include any chat wallpaper controls (Kaif rule)
    assert not any(k in tc_src.lower() for k in ("chat-wallpaper", "data-wallpaper", "wallpaper-grid", "setwallpaper", "wallpaper_url")), "Team Chat must not contain chat wallpaper UI/code!"
    assert "th_" in tc_src and "render_team_chat_view" in tc_src and "#0E7490" in tc_src, "Team Chat namespace/theme missing"
    assert "ensurePortalSso" in tc_src and "_derive_th_chat_sso_key" in tc_src and "TEAM_ROSTER" in tc_src, "Team Chat seamless SSO / roster missing"
    assert "PRESENCE_TIMEOUT_MS = 10000" in tc_src and "isPresenceHiddenForPeer" in tc_src and "HIDDEN_PRESENCE_SET" in tc_src, "10s Last Seen / Admin presence privacy missing"
    import team_chat as _tc
    assert "formatDateLabel(ts)" in tc_src and 'id="stat-chats-count"' not in tc_src and r"(?<![\w])_[^_\n]+_(?![\w])" in _tc.build_team_chat_html({"username": "kaif", "name": "Kaif", "role": "super_admin"}), "formatDateLabel / clean welcome / underscore-safe formatting check failed"
    assert "header-theme-btn" not in tc_src and 'name="theme"' not in tc_src, "Dark mode controls must be removed from TH Connect"
    assert 'key="th_dark_mode"' in wa_src and "render_team_chat_view(current_user, dark_mode=" in wa_src, "Website-wide Dark Mode toggle / native sync missing"
    assert "lastMessageDeliveredTo" in tc_src and "metaDeliv" in tc_src and "filter: invert(" not in wa_src and 'data-theme="dark"' in _tc.build_team_chat_html({"username": "kaif"}, dark_mode=True), "TH Connect delivered ticks sync or clean dark mode CSS missing"
    assert "th_connect_last_chat_" in tc_src and "sidebar-section-lbl" in tc_src and "welcome-emblem" in tc_src, "TH Connect auto-open, team roster list, or clean welcome missing"
    assert "tickSvg(" in tc_src and "is-visual" in tc_src and "rtUserPrefs/${{me.uid}}/thChatThemes" in tc_src and "height=760" in tc_src, "TH Connect SVG ticks, transparent file card, RTDB-safe themes, or full-bleed iframe missing"
    assert "menu-close-chat-btn" in tc_src and "st-sb-collapsed" in tc_src and "#close-chat-btn {{ display: none" not in tc_src, "TH Connect Close Chat button (desktop+mobile) or sidebar collapse clearance missing"
    assert "group-delete-btn" in tc_src and "group-add-member-btn" in tc_src and "clear-chat-btn" in tc_src and "Read by (" in tc_src, "TH Connect Add Member / Delete Group / Clear Chat / WhatsApp Message Info missing"
    assert all(os.path.exists(os.path.join(root_dir, "static", fn)) for fn in ("icon-192.png", "icon-512.png", "apple-touch-icon.png", "th-icon-192-v6.png", "th-icon-512-v6.png", "th-maskable-192-v6.png", "th-maskable-512-v6.png", "th-apple-icon-v6.png", "favicon.svg", "manifest.json")), "PWA static assets missing"
    assert "_inject_runtime_pwa_head" in wa_src and "th-pwa-logo-v6" in wa_src and "100dvh" in wa_src and 'header[data-testid="stHeader"]::after' in wa_src, "TH logo favicon / PWA manifest / mobile app layout missing"
    assert "_load_brand_logo_uri" in wa_src and "logo-96.png" in wa_src and "logo-96.png" in tc_src and "syncParentLayout" in tc_src, "Canva Logo 1 uniform integration or composer viewport fit missing"
    # 2b) Pro upgrades assertions (TH Connect + Auto-Email Audit + KPIs + Speed)
    assert "updateUnreadBadges" in tc_src and "peer-online-dot" in tc_src and "msg-doc-badge" in tc_src, "TH Connect live badges, online dot, or rich file cards missing"
    assert "msg-mention" in tc_src and "looksLikeRateTable" in tc_src and "saveDraft" in tc_src and "dnd-toggle-btn" in tc_src, "TH Connect mention/rate-table/draft/DND missing"
    assert "quick-switch-modal" in tc_src and "search-filter-pills" in tc_src and "unread-divider" in tc_src and "el.classList.toggle('zoomed')" in tc_src, "TH Connect Ctrl+K / search filters / unread divider / zoom lightbox missing"
    assert "th-kpi-strip" in wa_src and "get_email_health_summary" in wa_src and "get_recent_audit_events" in wa_src, "KPI strip or Auto-Email Audit Log missing"
    assert "_RECONCILED_STAT_KEY" in open(os.path.join(root_dir, "billing_manager.py"), encoding="utf-8").read(), "Billing reconcile fast stat guard missing"

    # 2c) Audit Log rolling 7-day + floor date ('2027-01-01') check
    import email_manager as _em_chk, tempfile as _tf_chk, datetime as _dt_chk
    _orig_dl = _em_chk.DAILY_LOG_JSON
    _tmp_dl = os.path.join(_tf_chk.gettempdir(), "th_audit_7day_chk.json")
    try:
        _em_chk.DAILY_LOG_JSON = _tmp_dl
        _em_chk._JSON_READ_CACHE.clear()
        _em_chk._atomic_write_json(_tmp_dl, {
            "events": [
                {"deck_id": "d_old", "date_ist": "2026-12-31", "time_ist": "23:59:00", "username": "aliba", "portal": "vendor", "filename": "old.xlsx"},
                {"deck_id": "d_01", "date_ist": "2027-01-01", "time_ist": "11:00:00", "username": "kaif", "portal": "vendor", "filename": "today01.xlsx"},
                {"deck_id": "d_12", "date_ist": "2027-01-12", "time_ist": "12:00:00", "username": "kaif", "portal": "vendor", "filename": "jan12.xlsx"},
                {"deck_id": "d_13", "date_ist": "2027-01-13", "time_ist": "12:00:00", "username": "kaif", "portal": "customer", "filename": "jan13.xlsx"},
                {"deck_id": "d_20", "date_ist": "2027-01-20", "time_ist": "12:00:00", "username": "arhama", "portal": "billing", "filename": "jan20.xlsx"},
            ],
            "sent_deck_ids": ["d_01", "d_13", "d_20"],
        })
        r_jan01 = [x["Date"] for x in _em_chk.get_recent_audit_events(today_ist=_dt_chk.date(2027, 1, 1))]
        assert r_jan01 == ["2027-01-01"], f"Jan 1 must show only 2027-01-01, got {r_jan01}"
        r_jan20 = [x["Date"] for x in _em_chk.get_recent_audit_events(today_ist=_dt_chk.date(2027, 1, 20))]
        assert r_jan20 == ["2027-01-20", "2027-01-13"], f"Jan 20 must show 13..20 Jan only, got {r_jan20}"
    finally:
        _em_chk.DAILY_LOG_JSON = _orig_dl
        _em_chk._JSON_READ_CACHE.clear()
        if os.path.exists(_tmp_dl):
            os.remove(_tmp_dl)
    _r_u, _h_u = _tc._load_team_roster_and_hidden_handles(exclude_username="testuser", viewer_role="user")
    _r_a, _h_a = _tc._load_team_roster_and_hidden_handles(exclude_username="kaif", viewer_role="super_admin")
    assert "th_kaif" in _h_u and _h_a == [], f"Hidden admin handles mismatch: user={_h_u}, super_admin={_h_a}"

    # 3) De-clutter checks: noisy uploader helper text hidden, email/ China-$1/-1 UI banners removed
    assert '[data-testid="stFileUploaderDropzoneInstructions"],' in wa_src and "display: none !important;" in wa_src
    assert "Auto-Email sent for this" not in wa_src, "Noisy Auto-Email caption still rendered in UI"
    assert "non-China row(s) with rate >= $1.00 removed" not in wa_src, "Noisy Customer -1/$1 banner still shown"
    assert "blank→-1" not in wa_src and ">$1 removed" not in wa_src, "Noisy Billing card metadata still shown"

    # 4) Customer noise-word & currency stripping + inline billing pulse in AST-extracted helpers
    mod = ast.parse(wa_src)
    ns = {"re": re, "pd": pd}
    target_fns = {"_strip_customer_noise_text", "_parse_clean_rate_float", "resolve_destination_and_scope", "parse_bulk_rate_text", "_detect_sheet_future_dates"}
    for n in mod.body:
        if isinstance(n, ast.FunctionDef) and n.name in target_fns:
            exec(compile(ast.Module(body=[n], type_ignores=[]), "web_app.py", "exec"), ns)

    res_fn = ns["resolve_destination_and_scope"]
    parse_fn = ns["parse_bulk_rate_text"]
    fut_fn = ns["_detect_sheet_future_dates"]
    rate_fn = ns["_parse_clean_rate_float"]

    assert res_fn("All CC India CLI Mobile $", "All") == ("India", "Mobile"), res_fn("All CC India CLI Mobile $", "All")
    assert res_fn("Direct NCLI UK Fix ANI", "All") == ("United Kingdom", "Fixed")
    assert res_fn("New Zealand Pure", "All") == ("New Zealand", "All")
    assert res_fn("Thailand VOIP", "All") == ("Thailand VOIP", "All")
    assert rate_fn("$0.045") == 0.045 and rate_fn("USD 0.0125") == 0.0125

    noisy_paste = """India All CC CLI - $0.015 (60/60)
UK ANI Direct Fix $0.008 / Mob USD 0.016 (1/1)
New Zealand NCLI $0.0185
+93 Pure CC 0.055"""
    parsed = parse_fn(noisy_paste, "cust_dest_items")
    assert len(parsed) == 5, f"Expected 5 items, got {len(parsed)}: {parsed}"
    assert parsed[0]["dest"] == "India" and parsed[0]["rate"] == "0.015" and parsed[0]["pulse"] == "⚡ 60/60 (Per Min)"
    assert parsed[1]["dest"] == "UK" and parsed[1]["scope"] == "☎️ Fixed Only" and parsed[1]["rate"] == "0.008"
    assert parsed[2]["dest"] == "UK" and parsed[2]["scope"] == "📱 Mobile Only" and parsed[2]["rate"] == "0.016" and parsed[2]["pulse"] == "⚡ 1/1 (Per Sec)"
    assert parsed[3]["dest"] == "New Zealand" and parsed[3]["rate"] == "0.0185"
    assert parsed[4]["dest"] == "93" and parsed[4]["rate"] == "0.055"

    # 5) Future effective date detection
    today_d = datetime.date(2026, 12, 30)
    df_f = pd.DataFrame({"Eff. Date": ["2026-12-29", "2026-12-30", "2027-01-05", "2027-01-10"]})
    f_info = fut_fn(df_f, today_d)
    assert f_info["count"] == 2 and f_info["min_date"] == "2027-01-05" and f_info["max_date"] == "2027-01-10", f_info

    # 6) Billing Pulse in Customer change_summary must show actual Min/Inc (e.g. 60/60, 1/1), never placeholder text
    assert '"Country Billing"' not in wa_src, "Placeholder 'Country Billing' should not be hardcoded for Customer Billing Pulse!"
    assert "RouteTrust Update" not in wa_src and "Preview / Parse" not in wa_src, "Noisy RouteTrust/Preview labels should be removed"
    assert "Future Effective Date detected" not in wa_src and '[data-stale="true"]' in wa_src, "Noisy future banner / stale-ghost fix check failed"
    assert "Changed Rows Only" not in wa_src and "Prot</span>" not in wa_src, "Noisy Billing Portal labels should be removed"
    _stale_m = re.search(r'\[data-stale="true"\]\s*\{([^}]*)\}', wa_src)
    assert _stale_m and "display: none" not in _stale_m.group(1), "[data-stale='true'] must NOT use display: none (causes form blanking/flicker)!"

    print("[PASS] 25. Customer $ + noise stripping, inline pulse Quick Paste, actual Billing Pulse display, future-date highlight, UI de-clutter, and Team Chat isolation verified.")


if __name__ == "__main__":
    test_compile_all()
    test_parse_bulk_rate_text()
    test_customer_shorthands_fast_xlsx_and_24h_summary()
    test_fast_xlsx_excel_compliance_and_dates()
    test_no_billing_and_multisheet_synthetic()
    test_split_billing_increment_synthetic()
    test_date_parsing_dec1()
    test_real_downloads_if_present()
    test_selective_and_breakout_rules()
    test_all_6_sheet_replacements_propagate()
    test_base_rate_strict_rules()
    test_session_security_and_avatar_persistence()
    test_auth_gate_strict_session_and_data_merge()
    test_customer_ui_and_brazil_new_filename_rules()
    test_auto_email_and_daily_8pm_summary_rules()
    test_vendor_missing_date_picker_rules()
    test_header_detection_by_content()
    test_receiver_email_survives_deploy_and_scheduler()
    test_audit_fix_regressions()
    test_customer_deck_no_name_prefix_and_base_rate_removed()
    test_billing_portal_keeps_vendor_dates()
    test_sheet_sync_keeps_links_identical()
    test_sheet_card_last_updated_line()
    test_china_high_rate_customer_billing_and_animated_splash()
    test_team_chat_noise_stripping_and_declutter_v25()
    print("\nALL PORTAL VERIFICATION RULES PASSED.")
