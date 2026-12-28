"""VCB Report v5: calculated fiscal calendar + safe local file preparation.
Examples:
 py vcb_report_v5.py --source workbook --template "Freight VCB List Report 11-02-2026 - P3 FY27.xlsx" --date 2026-12-15
 py vcb_report_v5.py --source oracle --template "Freight VCB List Report 11-02-2026 - P3 FY27.xlsx" --date 2026-12-15
 py vcb_report_v5.py --source oracle --reports-root "C:\\...\\VCB List Report" --date 2026-12-15
Always writes only to local --output-dir. No changes to reports-root or template.
"""
import argparse
import re
import tempfile
from datetime import date, datetime
from pathlib import Path
from openpyxl import load_workbook
from vcb_report_v4 import run as process_report
from fiscal_calendar import get_autozone_fiscal

PATTERN=re.compile(r'^Freight VCB List Report (\d{2}-\d{2}-\d{4}) - P(\d{1,2}) FY(\d{2})\.xlsx$',re.I)

def period_for(day):
    info = get_autozone_fiscal(day)
    if not (1 <= info['fiscal_period'] <= 13):
        raise ValueError('Fiscal period outside 1-13')
    if not (info['period_start'] <= day <= info['period_end']):
        raise ValueError('Fiscal date does not fall within calculated period')
    fy = f"FY{info['fiscal_year'] % 100:02d}"
    period = f"P{info['fiscal_period']}"
    return fy, period

def latest_template(root,day):
    if not root.is_dir():raise FileNotFoundError(root)
    candidates=[]
    for p in root.rglob('*.xlsx'):
        if p.name.startswith('~$'):continue
        m=PATTERN.fullmatch(p.name)
        if not m:continue
        file_day=datetime.strptime(m.group(1),'%m-%d-%Y').date()
        if file_day<=day:candidates.append((file_day,p))
    if not candidates:raise FileNotFoundError('No prior matching report found under reports-root')
    return max(candidates,key=lambda pair:(pair[0],str(pair[1])))[1]

def update_sheet_dates(report_path,day):
    wb=load_workbook(report_path)
    prefix=day.strftime('%m_%d_%Y')
    suffixes=('VCB LIST','INCONSISTENT','DONOTINCLUDE','QRY_RESULTS')
    if len(wb.worksheets)!=4:raise ValueError('Unexpected sheet count; report not renamed')
    for ws in wb:
        matched=next((suffix for suffix in suffixes if ws.title.endswith('_'+suffix)),None)
        if not matched:raise ValueError('Unexpected worksheet name: '+ws.title)
        ws.title=prefix+'_'+matched
    wb.save(report_path)
    check=load_workbook(report_path,read_only=True)
    assert all(s.title.startswith(prefix+'_') for s in check)
    check.close()

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--source',choices=('workbook','oracle'),default='workbook')
    group=p.add_mutually_exclusive_group(required=True)
    group.add_argument('--template',type=Path)
    group.add_argument('--reports-root',type=Path,help='Read-only directory containing prior reports')
    p.add_argument('--date',type=date.fromisoformat,default=date.today(),help='YYYY-MM-DD; default today')
    p.add_argument('--sql',type=Path,default=Path(__file__).with_name('VCBList.sql'))
    p.add_argument('--output-dir',type=Path,default=Path('preview_fiscal'))
    args=p.parse_args()
    fy,period=period_for(args.date)
    template=args.template if args.template else latest_template(args.reports_root,args.date)
    if not template.is_file():p.error('Template not found: '+str(template))
    outdir=args.output_dir.resolve();outdir.mkdir(parents=True,exist_ok=True)
    name=f'Freight VCB List Report {args.date:%m-%d-%Y} - {period} {fy}'
    report=outdir/(name+'.xlsx');audit=outdir/(name+'_AUDIT.xlsx')
    if report.exists() or audit.exists():raise FileExistsError('Output already exists; choose a different output directory')
    # Build in an isolated directory. Final destination is only created after all checks pass.
    with tempfile.TemporaryDirectory(prefix='vcb_stage_',dir=outdir) as d:
        stage=Path(d)
        process_report(template.resolve(),args.source,args.sql.resolve(),stage)
        temp_report=stage/(template.stem+'_V4_PREVIEW.xlsx')
        temp_audit=stage/(template.stem+'_V4_AUDIT.xlsx')
        update_sheet_dates(temp_report,args.date)
        temp_report.replace(report)
        temp_audit.replace(audit)
    print('Fiscal period:',period,fy)
    print('Template (read-only):',template.resolve())
    print('Report:',report)
    print('Audit:',audit)
    print('NOTE: no shared folders were modified; no email was sent.')

if __name__=='__main__':main()
