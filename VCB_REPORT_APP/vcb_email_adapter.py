"""VCB Email Service adapter: SAFE DRY RUN ONLY; no real sending."""
import argparse
from datetime import date
from pathlib import Path
from fiscal_calendar import get_autozone_fiscal
from vcb_publish_v7 import ensure_report, check_audit
from vcb_publish_v9 import sha
from finance_email_service import check_configuration, send_email

ROOT=Path(__file__).resolve().parent
PROFILE='vcb_report'

def prepare(report, source):
    report=report.resolve(strict=True)
    source=source.resolve(strict=True)
    if not report.is_file() or not source.is_file():raise ValueError('Report or source missing')
    day,info,count=ensure_report(report)
    published_audit=check_audit(report)
    local_audit=check_audit(source)
    if report.name!=source.name or sha(report)!=sha(source) or sha(published_audit)!=sha(local_audit):
        raise ValueError('Published report/audit do not match validated local sources')
    fy=f'FY{info["fiscal_year"]%100:02d}'
    period=f'P{info["fiscal_period"]}'
    variables={
        'report_date':day.strftime('%m/%d/%Y'),
        'fiscal_period':period,
        'fiscal_year':fy,
        'vendor_count':str(count),
        'report_filename':report.name,
    }
    key=f'vcb_report:{day.isoformat()}:{period}:{fy}'
    return variables,key

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--report',required=True,type=Path,help='Published LOCAL report')
    parser.add_argument('--source',required=True,type=Path,help='Original LOCAL report')
    args=parser.parse_args()
    root=(ROOT/'VCB_PUBLISH_TEST').resolve()
    source_root=(ROOT/'VCB_ORACLE_TEST').resolve()
    report=args.report.resolve(strict=True);source=args.source.resolve(strict=True)
    if root not in report.parents or source_root not in source.parents:
        raise ValueError('Only existing local VCB_PUBLISH_TEST and VCB_ORACLE_TEST files allowed')
    variables,key=prepare(report,source)
    print('PROFILE:',PROFILE)
    print('IDEMPOTENCY KEY:',key)
    print('VARIABLES:',variables)
    print('ATTACHMENT:',report.name)
    if not check_configuration(PROFILE):
        raise RuntimeError('Email profile is not ready. Configure vcb_report first.')
    result=send_email(PROFILE,variables=variables,attachments=(str(report),),dry_run=True,idempotency_key=key)
    print('EMAIL RESULT status:',result.status)
    print('EMAIL RESULT operation_id:',result.operation_id)
    print('EMAIL RESULT detail:',result.detail)
    print('EMAIL ADAPTER DRY RUN COMPLETE: no real email requested')

if __name__=='__main__':
    try:main()
    except Exception as exc:
        print('EMAIL ADAPTER STOPPED:',exc)
        raise SystemExit(1)
