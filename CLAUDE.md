# Telecom Hub Rate & Billing Portal — Project Rules for Claude

## 1. Git, Branch, Deployment & Mirror Sync Workflow
- **Workspace root:** `C:\Kaif_Website_Files`
- **Live Deployments (Must Stay 100% Identical):** Every push to `origin main` auto-deploys to **both** `https://telecom-hub.expresspin.com/` (Kaif's dedicated Windows Server `http://70.36.107.109:8501/` behind Cloudflare, auto-pulling from GitHub `main`) AND **Streamlit Community Cloud**. Both sites MUST always match cleanly and behave identically: never push untested/broken code to `main`, never use Streamlit APIs unavailable across the two runtimes (`streamlit>=1.35.0`), and always preserve dual `st.secrets` + environment variable lookups (`SMTP_PASSWORD`, `SESSION_HMAC_SECRET`, optional `GITHUB_TOKEN` / `MASTER_TOTP_SECRET`) which live in `.streamlit/secrets.toml` on the server/cloud.
- **Branch rule:** Work directly on `main` and commit + push directly to `origin main`. Never create `claude/...` feature branches or pull requests.
- **No secrets in Git:** Never commit `.streamlit/secrets.toml`, `SMTP_PASSWORD`, `SESSION_HMAC_SECRET`, `GITHUB_TOKEN`, `server_sessions.json`, or `used_totp.json`.
- **GitHub workflow scope note:** Do not `git add .github/` unless the configured GitHub token has `workflow` OAuth scope.
- **Desktop mirror sync:** After modifying any tracked file in `C:\Kaif_Website_Files`, copy the updated files to both mirror folders and verify identical MD5 hashes before pushing:
  - `C:\Users\Windows 10 Pro\Desktop\Kaif_Website_Files`
  - `C:\Users\Windows 10 Pro\Desktop\github_upload_ready`

## 2. Mandatory Verification Before Pushing
- Run the full regression suite **sequentially** (never run concurrent Excel writes against `templates/`):
  ```powershell
  cd C:\Kaif_Website_Files
  python -B -u verify_portal_rules.py
  ```
- Confirm `ALL PORTAL VERIFICATION RULES PASSED` (exit code `0`) after your final edit before committing/pushing.
- When editing `web_app.py`, also run a quick `Streamlit AppTest` smoke check on login + affected portal screens.

## 3. UI & Code Standards
- **Clean English UI only:** Every UI message, label, button, tooltip, warning, and error in `.py` files must be clear English (never Hinglish).
- **Sidebar layout:** Keep the simple `PORTALS` radio (`Vendor Portal`, `Customer Portal`, `Billing Portal`, `Super Admin`), lazy-loaded `Official Templates` expander, and bottom-pinned executive initial badge + `Logout` (`sb_btn_logout`). Do not re-add `CookieController`, image avatar pickers, or `assets/avatars/`.
- **Performance:** Use `core_engine` fast vectorized paths and calamine Excel loading; avoid `iterrows()` and avoid loading large blobs on every rerun.

## 4. Non-Negotiable Feature Invariants
- **Vendor Portal (`core_engine.py`, `web_app.py`):**
  - Never invent `1/1` billing/pulse when omitted; export 4 columns (omit `Minimum` and `Increment`).
  - **When vendor sheet omits billing columns entirely: auto-fill Minimum & Increment from Country Billing.xlsx across df_clean; export 6-column Excel (Dial Code, Summary, New Rate, Eff. Date, Minimum, Increment) AND Switch CSV (initial_increment, subsequent_increment) with these pulses; set `stats['billing_mode'] = "Country Billing (Vendor Omitted)"` and `stats['billing_from_country_fallback'] = True`; show info banner in executive card.**
  - Pair split Billing + Increment columns cleanly and preserve multi-sheet dial-code tab selection (`Codes`, never summary tabs).
  - Preserve Country Billing LPM rules (`billing_manager.py`).
  - Only show the manual Effective Date picker when an uploaded vendor sheet has no date (`date_missing = True`); when shown and applied, update both Excel (`Eff. Date`) and CSV (`effective_date`) while preserving Country Billing fallback pulses.
- **Customer Portal (`web_app.py`, `base_rate_manager.py`):**
  - Base Rate popover filters strictly to active destination(s) entered.
  - Show `If missing in sheet:` import controls only when entered destination(s) are absent from the sheet.
  - Keep `<dest> new` naming on missing-destination import and single rate input box.
  - Support 12 shorthand destination aliases (`aus`→Australia, `bd`→Bangladesh, `kazak`→Kazakhstan, `kyrg`→Kyrgyzstan, `luxe`→Luxembourg, `HK`→Hong Kong, `NZ`→New Zealand, `PHILIP`→Philippines, `SK`→South Korea, `SWISS`→Switzerland, `UAE`→United Arab Emirates, `UK`→United Kingdom).
- **Auto-Email (`email_manager.py`, `send_daily_summary.py`, `templates/email_config.json`):**
  - Zero-cost Gmail SMTP (`telecomhub431@gmail.com`) sending 1 email per processed & downloaded deck with both `.xlsx` and `.csv` attached, deduplicated by `deck_id`.
  - Scheduled 8:00 PM IST daily summary reports trailing **24 hours** (always merging `data` branch log before pushing so neither site overwrites the other); manual `Send Today's Summary Now` reports full cumulative same-day totals.
  - Keep receiver email(s) and `daily_summary_time_ist` live-editable in **Super Admin -> Auto-Email** (synced to GitHub `data` branch).
  - Do not re-add the `Today's Activity` preview card in `Super Admin -> Auto-Email`.
- **Auth & Security (`auth_gate.py`, `auth_manager.py`):**
  - `users_db.json` must never contain plaintext `password` or `totp_secret`.
  - GitHub `data` branch accepts only strictly whitelisted non-secret JSONs (`user_cosmetics.json`, `email_config.json`, `daily_download_log.json`).
