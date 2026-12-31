"""Local-only near-final VCB workflow. Never writes to a UNC/network destination."""
import argparse
import os
import shutil
import tempfile
from datetime import date,datetime
from pathlib import Path
from vcb_shared_v6 import find_reports, inspect_template, NAME_RE
from vcb_report_v4 import run
from vcb_report_v5 import update_sheet_dates
from vcb_publish_v7 import ensure_report, check_audit, digest
from fiscal_calendar import get_autozone_fiscal

def copy_exclusive(src,dst):
    with src.open('rb') as f, dst.open('xb') as out:
        shutil.copyfileobj(f,out)
        out.flush();os.fsync(out.fileno())
    if digest(src)!=digest(dst):
        raise RuntimeError('Copy hash mismatch; partial destination retained for inspection: '+str(dst))

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--test-root',required=True,type=Path)
    ap.add_argument('--seed-report',type=Path,help='Existing report to seed an empty test root')
    ap.add_argument('--template-report',type=Path,help='Explicit read-only template with priority over local reports')
    ap.add_argument('--date',type=date.fromisoformat,default=date.today())
    ap.add_argument('--source',choices=['oracle','workbook'],default='oracle')
    ap.add_argument('--sql',type=Path,default=Path(__file__).with_name('VCBList.sql'))
    ap.add_argument('--apply',action='store_true',help='Write ONLY into local test-root; default is dry-run')
    a=ap.parse_args()
    raw=str(a.test_root)
    if raw.startswith(('\\\\','//')) or raw.startswith(('\\','/')) and os.name=='nt':
        raise ValueError('Network/UNC test roots are prohibited')
    root=a.test_root.resolve()
    if os.name=='nt' and str(root).startswith('\\\\'):
        raise ValueError('UNC root is prohibited')
    if not root.is_dir():raise ValueError('Create an empty local test-root directory first: '+str(root))
    info=get_autozone_fiscal(a.date); fy=info['fiscal_year']%100
    folder=root/f'VCB List Report FY {fy:02d}'

    matches=find_reports(root,a.date)
    prior=[(d,p) for d,p in matches if d<a.date]

    if a.template_report:
        template=a.template_report.resolve(strict=True)
        seed_needed=not folder.exists()
    elif prior:
        template=prior[0][1]
        seed_needed=not folder.exists()
    elif a.seed_report:
        template=a.seed_report.resolve(strict=True)
        seed_needed=not folder.exists()
    else:
        raise ValueError('No earlier report found; provide --seed-report')

    m=NAME_RE.fullmatch(template.name)
    if not m:raise ValueError('Seed must be a correctly named VCB report')
    template_date=datetime.strptime(m.group(1),'%m-%d-%Y').date()
    if template_date>=a.date:raise ValueError('Template must predate the new report')
    inspect_template(template)
    if folder.exists() and not folder.is_dir():raise ValueError('FY target is not a directory')
    name=f'Freight VCB List Report {a.date:%m-%d-%Y} - P{info["fiscal_period"]} FY{fy:02d}'
    report=folder/(name+'.xlsx');audit=folder/(name+'_AUDIT.xlsx')
    if report.exists() or audit.exists():raise FileExistsError('Target already exists; no overwrite permitted')
    print('MODE:', 'LOCAL APPLY' if a.apply else 'DRY RUN')
    print('SOURCE TEMPLATE:',template)
    print('FY FOLDER:',folder,'(new)' if seed_needed else '(existing)')
    print('NEW REPORT:',report)
    print('NEW AUDIT:',audit)
    if not a.apply:
        print('DRY RUN PASSED: no files or folders modified')
        return
    # Complete the computational work before creating any FY directory.
    with tempfile.TemporaryDirectory(prefix='vcb_local_v8_') as tmp:
        stage=Path(tmp)
        run(template,a.source,a.sql,stage)
        generated=stage/(template.stem+"_V4_PREVIEW.xlsx")
        generated_audit=stage/(template.stem+"_V4_AUDIT.xlsx")
        update_sheet_dates(generated,a.date)
        # The V4 filename is renamed locally so the V7 validator checks its fiscal metadata.
        staged_report=stage/(name+'.xlsx');generated.rename(staged_report)
        staged_audit=stage/(name+'_AUDIT.xlsx');generated_audit.rename(staged_audit)
        day,got_info,count=ensure_report(staged_report)
        check_audit(staged_report)
        if seed_needed:
            folder.mkdir(exist_ok=False)
        copy_exclusive(staged_report,report)
        copy_exclusive(staged_audit,audit)
    print('LOCAL TEST PASSED | APV:',count)
    print('REPORT:',report)
    print('AUDIT:',audit)
    print('Original reports preserved. No network files modified. No email sent.')
if __name__=='__main__':
    try:main()
    except Exception as e:
        print('STOPPED:',e)
        raise SystemExit(1)
