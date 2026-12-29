"""VCB unattended LOCAL runner. No publication or email."""
import argparse
import json
import os
import re
import subprocess
import sys
import time
from datetime import date
from pathlib import Path
from fiscal_calendar import get_autozone_fiscal

ROOT=Path(__file__).resolve().parent
CONFIG=ROOT/'vcb_config.json'
REPORT_RE=re.compile(r'^Freight VCB List Report (\d{2}-\d{2}-\d{4}) - P\d{1,2} FY\d{2}\.xlsx$',re.I)

def run():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--date',type=date.fromisoformat,default=date.today(),help='Testing only: YYYY-MM-DD')
    p.add_argument('--dry-run',action='store_true')
    args=p.parse_args()
    cfg=json.loads(CONFIG.read_text(encoding='utf-8'))
    if cfg.get('schema_version')!=1 or cfg.get('mode')!='local_test' or cfg.get('publish') is not False or cfg.get('send_email') is not False:
        raise ValueError('Only local_test with publish=false and send_email=false is supported')
    raw=cfg.get('test_root')
    if not isinstance(raw,str) or not raw.strip():raise ValueError('Missing test_root')
    folder=(ROOT/raw).resolve()
    if ROOT not in folder.parents or not folder.name.startswith('VCB_') or not folder.is_dir():
        raise ValueError('test_root must be an existing VCB_* directory inside project')
    seed_raw=cfg.get('seed_report','')
    if not isinstance(seed_raw,str):raise ValueError('seed_report must be text')
    seed=(ROOT/seed_raw).resolve() if seed_raw else None
    if seed and (not seed.is_file() or folder not in seed.parents):raise ValueError('Seed must exist inside test_root')
    info=get_autozone_fiscal(args.date)
    name=f'Freight VCB List Report {args.date:%m-%d-%Y} - P{info["fiscal_period"]} FY{info["fiscal_year"]%100:02d}'
    target=folder/f'VCB List Report FY {info["fiscal_year"]%100:02d}'
    report=target/(name+'.xlsx');audit=target/(name+'_AUDIT.xlsx')
    if report.exists() and audit.exists():
        print('ALREADY_PROCESSED_LOCAL: report and audit exist; no action taken')
        return 0
    if report.exists() or audit.exists():
        raise RuntimeError('INCOMPLETE_LOCAL_OUTPUT: only one destination exists; manual review required')
    lock=folder/'.vcb_runner.lock'
    fd=None; owned=False
    try:
        try:fd=os.open(str(lock),os.O_CREAT|os.O_EXCL|os.O_WRONLY,0o600)
        except FileExistsError:raise RuntimeError('RUN_IN_PROGRESS: lock exists; inspect before removing')
        owned=True;os.write(fd,f'pid={os.getpid()} time={time.time()}\n'.encode());os.close(fd);fd=None
        cmd=[sys.executable,str(ROOT/'vcb_local_v8.py'),'--test-root',str(folder),'--date',args.date.isoformat(),'--source','oracle']
        if seed:cmd+=['--seed-report',str(seed)]
        if not args.dry_run:cmd.append('--apply')
        print('MODE:', 'DRY RUN' if args.dry_run else 'LOCAL APPLY',flush=True)
        proc=subprocess.run(cmd,cwd=str(ROOT),check=False)
        if proc.returncode:raise RuntimeError(f'VCB core exited with code {proc.returncode}')
        if not args.dry_run and (not report.is_file() or not audit.is_file()):
            raise RuntimeError('Expected report/audit not found after successful core exit')
        print('RUNNER PASSED: local only; no network publication; no email')
        return 0
    finally:
        if fd is not None:os.close(fd)
        if owned and lock.exists():lock.unlink()

if __name__=='__main__':
    try:sys.exit(run())
    except Exception as exc:
        print('RUNNER STOPPED:',exc,file=sys.stderr)
        sys.exit(1)
