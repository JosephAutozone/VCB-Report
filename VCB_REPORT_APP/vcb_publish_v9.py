"""V9 guarded publisher for a reviewed V8 report. No delete/overwrite/email.
Default is dry run. Only --publish --approval PUBLISH permits writing.
For first testing use --reports-root on an explicitly authorized test share.
"""
import argparse
import hashlib
import os
import re
import shutil
import sys
from pathlib import Path
from datetime import date
from openpyxl import load_workbook

FY_RE = re.compile(r'^VCB List Report FY (\d{2})$',re.I)
REPORT_RE = re.compile(r'^Freight VCB List Report (\d{2}-\d{2}-\d{4}) - P(\d{1,2}) FY(\d{2})\.xlsx$',re.I)
DEFAULT_ROOT = r'\\AZ\ssc\Finance\Common\Vendor Relations\VCB List Report'

def sha(p):
    h=hashlib.sha256()
    with p.open('rb') as f:
        for block in iter(lambda:f.read(1024*1024),b''):h.update(block)
    return h.hexdigest()

def exclusive_copy(src,dst):
    with src.open('rb') as f, dst.open('xb') as o:
        shutil.copyfileobj(f,o,1024*1024)
        o.flush();os.fsync(o.fileno())
    if sha(src)!=sha(dst):
        raise RuntimeError('Hash mismatch: incomplete file retained for manual review: '+str(dst))

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--report',required=True,type=Path)
    p.add_argument('--reports-root',type=Path,default=Path(DEFAULT_ROOT))
    p.add_argument('--publish',action='store_true')
    p.add_argument('--approval',default='')
    p.add_argument('--allow-create-fy',action='store_true',help='Permit creating ONLY missing FY directory during approved publication')
    a=p.parse_args()
    if a.approval and not a.publish:raise ValueError('Approval requires --publish')
    if a.publish and a.approval!='PUBLISH':raise ValueError('Publication requires --publish --approval PUBLISH')
    report=a.report.resolve(strict=True)
    if not report.is_file():raise ValueError('Report is not a file')
    m=REPORT_RE.fullmatch(report.name)
    if not m:raise ValueError('Invalid report filename')
    from datetime import datetime
    stamp=datetime.strptime(m.group(1),'%m-%d-%Y').date()
    from fiscal_calendar import get_autozone_fiscal
    fiscal=get_autozone_fiscal(stamp)
    fy=fiscal['fiscal_year']%100
    if int(m.group(2))!=fiscal['fiscal_period'] or int(m.group(3))!=fy:
        raise ValueError('Fiscal date does not match filename')
    # Reuse V7's complete APV/worksheet and audit validation.
    from vcb_publish_v7 import ensure_report,check_audit
    _,_,count=ensure_report(report)
    audit=check_audit(report)
    root=a.reports_root.resolve(strict=True)
    if not root.is_dir():raise ValueError('Reports root is not a directory')
    if report==root or root in report.parents or root in audit.parents:
        raise ValueError('Source must be outside the publication root')
    fy_folder=root/f'VCB List Report FY {fy:02d}'
    if fy_folder.exists() and not fy_folder.is_dir():raise ValueError('FY path exists but is not a folder')
    if not fy_folder.exists() and not a.allow_create_fy:
        raise ValueError('FY folder missing. Explicit --allow-create-fy required')
    dest=fy_folder/report.name
    audit_dest=fy_folder/audit.name
    if dest.exists() or audit_dest.exists():raise FileExistsError('Publication blocked: destination report or audit exists')
    # Check latest published report strictly predates candidate; ignore audits.
    latest=None
    for candidate in root.rglob('*.xlsx'):
        cm=REPORT_RE.fullmatch(candidate.name)
        if not cm:continue
        try: cd=datetime.strptime(cm.group(1),'%m-%d-%Y').date()
        except ValueError:continue
        if latest is None or cd>latest[0]:latest=(cd,candidate)
    if latest and latest[0]>=stamp:raise ValueError('Existing published report is same date or newer: '+str(latest[1]))
    print('MODE:', 'PUBLISH' if a.publish else 'DRY RUN')
    print('SOURCE:',report)
    print('AUDIT SOURCE:',audit)
    print('TARGET:',dest)
    print('AUDIT TARGET:',audit_dest)
    print('FY FOLDER:', 'existing' if fy_folder.exists() else 'to be created')
    print('APV:',count,'SHA256:',sha(report))
    if not a.publish:
        print('DRY RUN PASSED: no files or folders modified')
        return
    if not fy_folder.exists():fy_folder.mkdir(exist_ok=False)
    # Exclusive creation: if interrupted, partial file remains and future runs stop.
    exclusive_copy(report,dest)
    exclusive_copy(audit,audit_dest)
    print('PUBLISHED AND HASH VERIFIED:',dest)
    print('AUDIT PUBLISHED:',audit_dest)
    print('No existing files removed or overwritten. No email sent.')

if __name__=='__main__':
    try:main()
    except Exception as e:
        print('PUBLICATION STOPPED:',e,file=sys.stderr)
        sys.exit(1)
