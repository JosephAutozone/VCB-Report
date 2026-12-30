"""Controlled test-only email sender; never attaches a VCB production report."""
import argparse
from pathlib import Path
from finance_email_service import check_configuration, send_email

ROOT = Path(__file__).resolve().parent
PROFILE = 'vcb_report_test'

def main():
    p = argparse.ArgumentParser()
    p.add_argument('--date', required=True)
    p.add_argument('--approval', required=True)
    args = p.parse_args()
    if args.approval != 'SEND_TEST':
        raise ValueError('Explicit SEND_TEST approval required')
    attachment = (ROOT.parent / 'VCB_EMAIL_TEST' / 'VCB_EMAIL_TEST_SYNTHETIC.xlsx').resolve()
    if not attachment.is_file() or attachment.name != 'VCB_EMAIL_TEST_SYNTHETIC.xlsx':
        raise FileNotFoundError('Synthetic test attachment missing')
    if not check_configuration(PROFILE):
        raise RuntimeError('Test profile not configured')
    key = f'vcb_report_test:runner:{args.date}:controlled-test-01'
    print('PROFILE:', PROFILE, 'ATTACHMENT:', attachment.name, 'KEY:', key, flush=True)
    result = send_email(PROFILE, attachments=[str(attachment)], dry_run=False, idempotency_key=key)
    print('STATUS:', result.status, 'OPERATION:', result.operation_id, 'DETAIL:', result.detail, flush=True)
    if result.status not in ('FOUND_IN_SENT', 'DUPLICATE_BLOCKED'):
        raise RuntimeError(f'Unexpected email result: {result.status}')
    return 0

if __name__ == '__main__':
    raise SystemExit(main())
