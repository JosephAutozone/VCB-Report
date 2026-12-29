# Stage 5: Email adapter dry run

Copy ONLY vcb_email_adapter.py into existing VCB_REPORT_APP. Do NOT change runner, V8, V9, or config. No real email sending is possible from this adapter version (dry_run=True is hardcoded).

From PowerShell in VCB_REPORT_APP, run:
.\.venv\Scripts\python.exe vcb_email_adapter.py --report "VCB_PUBLISH_TEST\VCB List Report FY 27\Freight VCB List Report 12-19-2026 - P4 FY27.xlsx" --source "VCB_ORACLE_TEST\VCB List Report FY 27\Freight VCB List Report 12-19-2026 - P4 FY27.xlsx"

This validates both report and audit, compares SHA256 against the source pair, checks profile vcb_report, and calls the public send_email API with dry_run=True. Observe returned status, operation_id and detail. No real email is requested. The variable registry is not passed until the installed API contract is confirmed. Do not modify Email Service internals.
