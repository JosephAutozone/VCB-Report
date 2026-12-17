"""VCB V7: guarded, opt-in publication of an already reviewed local preview.
Default is dry-run. Never deletes, renames, overwrites or creates shared directories.

Examples:
 py vcb_publish_v7.py --report "preview_shared_v6\\Freight VCB List Report 12-16-2026 - P4 FY27.xlsx"
 py vcb_publish_v7.py --report "preview_shared_v6\\Freight VCB List Report 12-16-2026 - P4 FY27.xlsx" --publish --approval PUBLISH
"""
import argparse
import hashlib
import os
import re
import shutil
import sys
from datetime import date,datetime
from pathlib import Path
from zipfile import is_zipfile
from openpyxl import load_workbook
from fiscal_calendar import get_autozone_fiscal
from vcb_shared_v6 import DEFAULT_ROOT,find_reports,inspect_template,NAME_RE

FY_DIR_RE=re.compile(r'^VCB List Report FY\s*(\d{2})$',re.I)

def digest(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for block in iter(lambda:f.read(1024*1024),b''):h.update(block)
    return h.hexdigest()

def ensure_report(path):
    if not path.is_file() or not is_zipfile(path):raise ValueError('Report missing or invalid XLSX')
    m=NAME_RE.fullmatch(path.name)
    if not m:raise ValueError('Report filename must exactly match Freight VCB List Report MM-dd-YYYY - Pn FYnn.xlsx')
    day=datetime.strptime(m.group(1),'%m-%d-%Y').date()
    info=get_autozone_fiscal(day)
    if int(m.group(2))!=info['fiscal_period'] or int(m.group(3))!=info['fiscal_year']%100:
        raise ValueError('Filename fiscal period does not match fiscal_calendar.py')
    inspect_template(path)
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        prefix=day.strftime('%m_%d_%Y')+'_'
        if not all(ws.title.startswith(prefix) for ws in wb):
            raise ValueError('Worksheet dates do not match report filename')
        v=next(ws for ws in wb if ws.title.endswith('_VCB LIST'))
        # Ignore only empty/whitespace-only trailing template rows.
        # A blank inside the actual vendor list remains a blocking error.
        entries = []
        for row_number, row in enumerate(v.iter_rows(min_row=2, max_col=2, values_only=True), start=2):
            apv_value, name_value = row
            apv_blank = apv_value is None or (isinstance(apv_value, str) and not apv_value.strip())
            name_blank = name_value is None or (isinstance(name_value, str) and not name_value.strip())
            if apv_blank and name_blank:
                entries.append((row_number, None))
                continue
            if isinstance(apv_value, bool):
                raise ValueError(f'Invalid APV at A{row_number}: boolean value')
            if isinstance(apv_value, int):
                normalized = apv_value
            elif isinstance(apv_value, float) and apv_value.is_integer():
                normalized = int(apv_value)
            elif isinstance(apv_value, str) and apv_value.strip().isascii() and apv_value.strip().isdecimal():
                normalized = int(apv_value.strip())
            else:
                raise ValueError(f'Invalid APV at A{row_number}: {apv_value!r}')
            if normalized <= 0:
                raise ValueError(f'Invalid APV at A{row_number}: must be positive')
            if name_blank:
                raise ValueError(f'Missing vendor name at B{row_number}')
            entries.append((row_number, normalized))
        while entries and entries[-1][1] is None:
            entries.pop()
        if not entries:
            raise ValueError('VCB LIST has no vendors')
        for row_number, value in entries:
            if value is None:
                raise ValueError(f'Blank APV inside vendor list at A{row_number}')
        ids = [value for _, value in entries]
        if ids != sorted(set(ids)):
            raise ValueError('APV values are not unique and ascending')
    finally:wb.close()
    return day,info,len(ids)

def select_folder(root,fy):
    if not root.is_dir():raise FileNotFoundError('Shared root not accessible: '+str(root))
    matches=[p for p in root.iterdir() if p.is_dir() and (m:=FY_DIR_RE.fullmatch(p.name)) and int(m.group(1))==fy%100]
    if len(matches)!=1:
        raise RuntimeError(f'Expected one existing FY{fy%100:02d} folder; found {len(matches)}. No folder will be created automatically.')
    return matches[0]

def check_audit(report):
    audit=report.with_name(report.stem+'_AUDIT.xlsx')
    if not audit.is_file():raise FileNotFoundError('Required audit workbook missing: '+str(audit))
    wb=load_workbook(audit,read_only=True,data_only=True)
    try:
        if 'Summary' not in wb.sheetnames or 'Change Details' not in wb.sheetnames:
            raise ValueError('Audit must contain Summary and Change Details')
        summary=wb['Summary']
        pairs={str(r[0]).strip():r[1] for r in summary.iter_rows(min_row=2,max_col=2,values_only=True) if r[0] is not None}
        conflicts=pairs.get('ALERT_NAME_CONFLICT')
        if conflicts is None or not isinstance(conflicts,(int,float)) or conflicts!=0:
            raise ValueError('Audit name-conflict count is missing or nonzero; publication blocked')
        if pairs.get('Status')!='NO NAME CONFLICTS':
            raise ValueError('Audit status is not NO NAME CONFLICTS')
    finally:wb.close()
    return audit

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--report',required=True,type=Path,help='Previously reviewed local preview XLSX')
    p.add_argument('--reports-root',type=Path,default=Path(DEFAULT_ROOT))
    p.add_argument('--publish',action='store_true',help='Explicitly request publication')
    p.add_argument('--approval',default='',help='Must be PUBLISH with --publish')
    a=p.parse_args()
    report=a.report.resolve()
    day,info,count=ensure_report(report)
    audit=check_audit(report)
    folder=select_folder(a.reports_root,info['fiscal_year'])
    dest=folder/report.name
    if dest.exists():raise FileExistsError('Publication blocked; destination already exists: '+str(dest))
    # Ensure the preview is based on a report not older than the current latest.
    matches=find_reports(a.reports_root,day)
    if not matches:raise ValueError('No prior report found in shared root')
    latest_day,latest=matches[0]
    if latest_day>=day:raise ValueError('A report dated on or after the preview already exists. Stop and regenerate.')
    print('SOURCE (local):',report)
    print('AUDIT (local only):',audit)
    print('TARGET (shared):',dest)
    print('Fiscal period: P{} FY{:02d}'.format(info['fiscal_period'],info['fiscal_year']%100))
    print('APV records:',count)
    print('Most recent shared report:',latest)
    print('SHA256:',digest(report))
    if not a.publish:
        print('DRY RUN PASSED. No shared files were modified.')
        return
    if a.approval!='PUBLISH':raise ValueError('Publication requires --publish --approval PUBLISH')
    # Exclusive-create mode is atomic for normal Windows file servers: never truncate existing target.
    # If copying fails after creation, leave the incomplete file in place for administrator review.
    expected=report.stat().st_size
    with report.open('rb') as src:
        with dest.open('xb') as dst:
            shutil.copyfileobj(src,dst,1024*1024)
            dst.flush();os.fsync(dst.fileno())
    if dest.stat().st_size!=expected or digest(dest)!=digest(report):
        raise RuntimeError('Copy verification failed. Destination retained for manual investigation; do not distribute.')
    print('PUBLISHED AND VERIFIED:',dest)
    print('Audit remains local. No existing shared files were changed.')

if __name__=='__main__':
    try:main()
    except Exception as exc:
        print('PUBLICATION STOPPED:',exc,file=sys.stderr)
        sys.exit(1)
