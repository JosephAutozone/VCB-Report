# Stage 5.2: VCB runner + Email Service DRY RUN

Copy ONLY vcb_runner.py and vcb_config.json to your EXISTING VCB_REPORT_APP. Keep vcb_email_adapter.py from Stage 5.1, V8, V9, .venv, and VCB.bat unchanged. Backup existing files first.

The runner invokes Email Adapter ONLY after verifying both published files match local sources. If already published and verified, it still invokes Email Adapter dry run. No email can be sent: adapter hardcodes dry_run=True; runner config requires email_mode=dry_run and send_email=false. Publishing remains restricted to local VCB_* directories.

First safe test:
  .\VCB.bat --date 2026-12-19
Expected ALREADY_PUBLISHED_VERIFIED, PROFILE: vcb_report, EMAIL RESULT status: DRY_RUN, RUNNER SUCCESS. No Oracle processing, no new publication, no email.

Next test after success:
  .\VCB.bat --date 2026-12-20 --dry-run
  .\VCB.bat --date 2026-12-20
This second command writes to local test folders, invokes V9, and then Email DRY RUN. Repeat to confirm already-published path. Do not schedule or use corporate share yet.
