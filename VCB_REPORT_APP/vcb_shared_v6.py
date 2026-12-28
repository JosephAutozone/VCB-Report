"""VCB List Report: read-only shared-folder discovery and optional local preview.
Run on Windows with access to the UNC share. Never writes to the share.
Examples:
 py vcb_shared_v6.py --scan-only
 py vcb_shared_v6.py --generate --source oracle --output-dir preview_shared_v6
 py vcb_shared_v6.py --scan-only --reports-root "C:\\test\\VCB List Report"
"""
import argparse
import json
import re
import sys
from datetime import date, datetime
from pathlib import Path
from zipfile import is_zipfile
from openpyxl import load_workbook
from fiscal_calendar import get_autozone_fiscal

DEFAULT_ROOT=r'\\AZ\ssc\Finance\Common\Vendor Relations\VCB List Report'
NAME_RE=re.compile(r'^Freight VCB List Report (\d{2}-\d{2}-\d{4}) - P(\d{1,2}) FY(\d{2})\.xlsx$',re.I)
SUFFIXES={'VCB LIST','INCONSISTENT','DONOTINCLUDE','QRY_RESULTS'}

def find_reports(root, as_of):
    if not root.is_dir():
        raise FileNotFoundError(f'Shared folder not accessible: {root}. Check VPN, permissions and UNC path.')
    candidates=[]
    for path in root.rglob('*.xlsx'):
        if path.name.startswith('~$') or '_AUDIT' in path.stem.upper():continue
        match=NAME_RE.fullmatch(path.name)
        if not match:continue
        try:stamp=datetime.strptime(match.group(1),'%m-%d-%Y').date()
        except ValueError:continue
        if stamp>as_of:continue
        fiscal=get_autozone_fiscal(stamp)
        if int(match.group(2))!=fiscal['fiscal_period'] or int(match.group(3))!=fiscal['fiscal_year']%100:
            continue
        candidates.append((stamp,path))
    candidates.sort(key=lambda x:(x[0],str(x[1]).lower()),reverse=True)
    return candidates

def inspect_template(path):
    if not is_zipfile(path):raise ValueError('Latest report is not a valid XLSX: '+str(path))
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        found={}
        for ws in wb:
            matches=[suffix for suffix in SUFFIXES if ws.title.endswith('_'+suffix)]
            if len(matches)!=1:raise ValueError('Unexpected worksheet: '+ws.title)
            found[matches[0]]=ws
        if set(found)!=SUFFIXES or len(wb.worksheets)!=4:
            raise ValueError('Latest report must have exactly four expected worksheets')
        if [found['VCB LIST'].cell(1,c).value for c in (1,2)]!=['APV','NAME']:
            raise ValueError('VCB LIST header mismatch')
        if [found['QRY_RESULTS'].cell(1,c).value for c in range(1,11)]!=[
            'POV','DC','APV','NAME','POV ACTIVE','APV ACTIVE','FRT PMT','FRT INSTRUCTIONS','VCB LIST','INCONSISTENT']:
            raise ValueError('QRY_RESULTS header mismatch')
    finally:wb.close()

def main():
    p=argparse.ArgumentParser(description=__doc__)
    modes=p.add_mutually_exclusive_group(required=True)
    modes.add_argument('--scan-only',action='store_true',help='Only inspect the share; no Oracle connection or output files')
    modes.add_argument('--generate',action='store_true',help='Generate a local preview using the latest shared template')
    p.add_argument('--reports-root',type=Path,default=Path(DEFAULT_ROOT))
    p.add_argument('--date',type=date.fromisoformat,default=date.today())
    p.add_argument('--source',choices=('oracle','workbook'),default='oracle')
    p.add_argument('--output-dir',type=Path,default=Path('preview_shared_v6'))
    a=p.parse_args()
    matches=find_reports(a.reports_root,a.date)
    if not matches:raise SystemExit('No matching dated reports found. Check folder structure and report filenames.')
    stamp,latest=matches[0]
    inspect_template(latest)
    info=get_autozone_fiscal(a.date)
    print('SHARED FOLDER: READ ONLY')
    print('Fiscal period: P{} FY{:02d}'.format(info['fiscal_period'],info['fiscal_year']%100))
    print('Selected template:',latest)
    print('Template date:',stamp.isoformat())
    print('Matching dated reports:',len(matches))
    if a.scan_only:
        print('SCAN PASSED: no files were created or modified.')
        return
    # Delegate to the tested v5 workflow; output is always local.
    from vcb_report_v5 import main as generate
    original=sys.argv
    try:
        sys.argv=['vcb_report_v5.py','--source',a.source,'--template',str(latest),
                  '--date',a.date.isoformat(),'--output-dir',str(a.output_dir)]
        generate()
    finally:sys.argv=original

if __name__=='__main__':main()
