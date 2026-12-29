# VCB Stage 3.1: unattended local runner

Copy ONLY vcb_runner.py, VCB.bat, vcb_config.json to your EXISTING VCB_REPORT_APP. Keep .venv, V8, Oracle config, and other files unchanged.

This runner is LOCAL ONLY. It never calls V9 or Email Service. The JSON must contain publish=false and send_email=false.

Initial test (report dated 2026-12-17 already exists):
  .\VCB.bat --date 2026-12-17
Expected ALREADY_PROCESSED_LOCAL (exit 0), no changes.

Dry-run for new date (e.g. 2026-12-18):
  .\VCB.bat --date 2026-12-18 --dry-run
Expected DRY RUN PASSED; no report created.

Then local real generation only after inspecting paths:
  .\VCB.bat --date 2026-12-18

Default without --date uses today's date. Seed is an existing template under test_root. The runner does not prompt, but keyring and Oracle connectivity must work in the scheduled user's Windows session. The existence check is local only and NOT proof of publication/email. Existing one-sided output blocks execution. The lock prevents concurrent runs; a crash can leave a lock requiring manual investigation.

Not ready for scheduled production: publishing, email, recovery, and Windows Task Scheduler context remain unvalidated. No credentials in JSON.
