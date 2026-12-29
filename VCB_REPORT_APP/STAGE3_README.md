# Stage 3: Windows GUI local testing

Copy ONLY vcb_gui.py and Launch_VCB.bat to your existing VCB_REPORT_APP. Do not replace your .venv or working scripts.

Run Launch_VCB.bat by double click. Check configuration uses SELECT 1 FROM dual. Configure Oracle stores password using keyring and user/DSN under LOCALAPPDATA. Dry run only plans paths. Generate local requires explicit confirmation and writes exclusively under a VCB_* test folder within VCB_REPORT_APP.

Prepare VCB_ORACLE_TEST/preview_shared_v6 and select the previous report as seed; set report date 2026-12-17 for your existing test. Do not run twice with same date: existing destinations are blocked. Publish and email buttons intentionally disabled.

Windows Tkinter GUI not tested here; syntax checked. Validate manually before use by other users. Keep original V8 and V9 unchanged.
