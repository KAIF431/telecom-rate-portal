#!/usr/bin/env python3
"""
Standalone runner invoked by GitHub Actions daily at 08:00 PM IST (14:30 UTC),
or manually to send today's user-wise Vendor/Customer/Billing summary email.
"""
import sys
import email_manager as em


def main() -> int:
    force = "--force" in sys.argv[1:]
    d_str = em.ist_now().strftime("%Y-%m-%d")
    ok, detail = em.send_daily_summary_email(target_date_ist=d_str, force=force)
    print(f"[daily_summary {d_str}] ok={ok} :: {detail}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
