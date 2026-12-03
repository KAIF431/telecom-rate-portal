#!/usr/bin/env python3
"""
Standalone runner invoked by GitHub Actions every 15 minutes, checking the saved
daily_summary_time_ist in templates/email_config.json (default 20:00 = 08:00 PM IST)
and sending today's user-wise Vendor/Customer/Billing summary email once when due.
"""
import sys
import email_manager as em

_BENIGN_SKIP_PREFIXES = (
    "Not due yet",
    "Daily summary for",
    "Daily summary is disabled",
)


def main() -> int:
    force = "--force" in sys.argv[1:]
    d_str = em.ist_now().strftime("%Y-%m-%d")
    ok, detail = em.send_daily_summary_email(target_date_ist=d_str, force=force)
    print(f"[daily_summary {d_str}] ok={ok} :: {detail}")
    if ok:
        return 0
    if any(str(detail).startswith(pfx) for pfx in _BENIGN_SKIP_PREFIXES):
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
