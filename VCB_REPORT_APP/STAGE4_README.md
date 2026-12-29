# Stage 4: V9 integrated into runner (LOCAL ONLY)

Copy ONLY vcb_runner.py and vcb_config.json into your existing VCB_REPORT_APP. Keep .venv, V8, V9 and VCB.bat unchanged. Backup the previous runner and config.

The runner ONLY permits test_root and publish_root to be separate existing VCB_* folders INSIDE this project. Email always disabled. No corporate share access.

1. Existing 2026-12-18 pair was already published in your test: .\VCB.bat --date 2026-12-18
   Expected ALREADY_PUBLISHED_VERIFIED (SHA256 comparison), no writes.
2. New date simulation: .\VCB.bat --date 2026-12-19 --dry-run
   If local report does not exist, only V8 planning runs; publication requires a generated report.
3. New date local generation and publication: .\VCB.bat --date 2026-12-19
   Requires Oracle access. Verify both pairs, hashes, and FY folders.
4. Repeat command to check idempotency; should return ALREADY_PUBLISHED_VERIFIED.

Failures: one missing published file blocks with PARTIAL_PUBLICATION. A stale .vcb_runner.lock must be inspected before manual removal. V9 may leave a partial file after interruption. Never send email from this stage.
