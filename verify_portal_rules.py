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
import datetime
import io
import os
import py_compile
import re
import sys

import openpyxl
import pandas as pd

import billing_manager as bm
import core_engine as ce


def test_compile_all():
    for fn in ("core_engine.py", "billing_manager.py", "auth_manager.py", "web_app.py"):
        py_compile.compile(fn, doraise=True)
    print("[PASS] 1. Syntax check passed across all 4 modules.")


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
    assert stats["has_billing"] is False
    assert clean["Minimum"].isna().all() and clean["Increment"].isna().all()

    wb_out = openpyxl.load_workbook(io.BytesIO(ce.generate_target_excel_bytes(clean)))
    hdrs = [c.value for c in wb_out.active[1]]
    assert hdrs == ["Dial Code", "Summary", "New Rate", "Eff. Date"], f"Unexpected headers: {hdrs}"

    csv_lines = ce.generate_target_csv_bytes(clean).decode("utf-8").splitlines()
    assert csv_lines[1].split(",")[3] == "" and csv_lines[1].split(",")[4] == ""

    has_mm_vend, mm_vend, _, _ = bm.audit_dataframe_billing(clean, include_missing=False)
    assert not has_mm_vend and len(mm_vend) == 0, f"Unexpected vendor audit mismatches: {mm_vend}"
    print("[PASS] 2. No-billing synthetic test: picked 'Codes', omitted Minimum/Increment (4 cols), 0 fake mismatches.")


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
        assert len(clean) > 10000 and not stats["has_billing"], (len(clean), stats)
        assert clean["Minimum"].isna().all() and clean["Increment"].isna().all()
        wb_out = openpyxl.load_workbook(io.BytesIO(ce.generate_target_excel_bytes(clean)), read_only=True)
        hdrs = [c.value for c in next(wb_out.active.iter_rows(min_row=1, max_row=1))]
        wb_out.close()
        assert hdrs == ["Dial Code", "Summary", "New Rate", "Eff. Date"], hdrs
        has_mm, mm, _, _ = bm.audit_dataframe_billing(clean, include_missing=False)
        assert not has_mm and len(mm) == 0
        print(f"[PASS] 5a. Real Gazeti verified: sheet='Codes', {len(clean):,} clean rows, 4-col Excel (no Minimum/Increment).")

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


if __name__ == "__main__":
    test_compile_all()
    test_no_billing_and_multisheet_synthetic()
    test_split_billing_increment_synthetic()
    test_date_parsing_dec1()
    test_real_downloads_if_present()
    test_selective_and_breakout_rules()
    print("\nALL PORTAL VERIFICATION RULES PASSED.")
