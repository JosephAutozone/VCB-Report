"""Controlled email attachment test. No VCB report or corporate share access."""
import argparse
from pathlib import Path
from finance_email_service import check_configuration,send_email

ROOT=Path(__file__).resolve().parent
KEY='vcb_report_test:attachment:controlled-test-01'

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--send',action='store_true',help='Explicitly authorize real email')
    p.add_argument('--approval',default='')
    a=p.parse_args()
    if a.approval and not a.send:raise ValueError('Approval without --send is invalid')
    if a.send and a.approval!='SEND_TEST':raise ValueError('Real sending requires --send --approval SEND_TEST')
    file=ROOT/'VCB_EMAIL_TEST_SYNTHETIC.xlsx'
    if not file.is_file():raise FileNotFoundError(file)
    if not check_configuration('vcb_report_test'):raise RuntimeError('Test profile not ready')
    print('PROFILE: vcb_report_test')
    print('ATTACHMENT:',file.name)
    print('IDEMPOTENCY KEY:',KEY)
    print('MODE:', 'REAL SEND' if a.send else 'DRY RUN')
    result=send_email('vcb_report_test',attachments=(str(file),),dry_run=not a.send,idempotency_key=KEY)
    print('STATUS:',result.status)
    print('OPERATION:',result.operation_id)
    print('DETAIL:',result.detail)

if __name__=='__main__':
    try:main()
    except Exception as exc:
        print('TEST STOPPED:',exc)
        raise SystemExit(1)
