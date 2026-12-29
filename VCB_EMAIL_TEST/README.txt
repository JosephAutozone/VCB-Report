VCB email attachment test - synthetic Excel only.

1. Extract VCB_EMAIL_TEST folder beside VCB_REPORT_APP (not inside corporate share).
2. Confirm vcb_report_test To is only your authorized test mailbox, CC/BCC empty, subject begins TEST.
3. From VCB_REPORT_APP PowerShell:
   .\.venv\Scripts\python.exe "..\VCB_EMAIL_TEST\test_email_attachment.py"
   This is DRY RUN, no email.
4. Only after reviewing configuration and dry-run, real send:
   .\.venv\Scripts\python.exe "..\VCB_EMAIL_TEST\test_email_attachment.py" --send --approval SEND_TEST
5. Repeat same real-send command to test DUPLICATE_BLOCKED.

No VCB financial report is attached. No runner or corporate folder changes.
