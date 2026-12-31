"""VCB unattended runner: local generation + guarded LOCAL V9 publication. No email."""
import argparse
from html import parser
import json
import os
import subprocess
import sys
import time
from datetime import date
from pathlib import Path
from fiscal_calendar import get_autozone_fiscal

ROOT=Path(__file__).resolve().parent

def child(script,args):
    command=[sys.executable,str(ROOT/script),*args]
    print('STEP:',script,flush=True)
    result=subprocess.run(command,cwd=str(ROOT),check=False)
    if result.returncode:
        raise RuntimeError(f'{script} failed (exit {result.returncode}); review output before retrying')

def run():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--date',type=date.fromisoformat,default=date.today())
    parser.add_argument('--dry-run',action='store_true')
    parser.add_argument('--send-test',action='store_true')
    parser.add_argument('--approval',default='')
    args=parser.parse_args()

    if args.send_test and (args.dry_run or args.approval != 'SEND_TEST'):
        raise ValueError('--send-test requires --approval SEND_TEST and cannot use --dry-run')
    if args.approval and not args.send_test:
        raise ValueError('--approval requires --send-test')
    
    cfg=json.loads((ROOT/'vcb_config.json').read_text(encoding='utf-8'))
    if cfg.get('schema_version')!=2 or cfg.get('mode')!='local_test' or cfg.get('send_email') is not False or cfg.get('publish') is not True:
        raise ValueError('Requires local_test schema 2, publish=true, send_email=false')
    if cfg.get('email_mode')!='dry_run':
        raise ValueError('Only email_mode=dry_run is permitted')
    def local_dir(key):
        value=cfg.get(key)
        if not isinstance(value,str) or not value.strip():raise ValueError(f'Missing {key}')
        path=(ROOT/value).resolve()
        if ROOT not in path.parents or not path.name.startswith('VCB_') or not path.is_dir():
            raise ValueError(f'{key} must be an existing VCB_* folder inside VCB_REPORT_APP')
        return path
    source=local_dir('test_root');destination=local_dir('publish_root')
    if source==destination or source in destination.parents or destination in source.parents:
        raise ValueError('Source and destination must be separate directories')
    seed_value=cfg.get('seed_report','')
    if not isinstance(seed_value,str):raise ValueError('seed_report must be text')
    seed=(ROOT/seed_value).resolve() if seed_value else None
    if seed and (not seed.is_file() or source not in seed.parents):raise ValueError('Seed must exist inside test_root')
    # Stage 6.5: corporate template discovery only. No change to V8 arguments.
    from vcb_shared_v6 import find_reports, inspect_template
    corporate_root = Path(r'\\AZ\ssc\Finance\Common\Vendor Relations\VCB List Report')
    corporate_candidates = [(stamp, path) for stamp, path in find_reports(corporate_root, args.date) if stamp < args.date]
    if not corporate_candidates:
        raise RuntimeError('NO_CORPORATE_TEMPLATE: no prior corporate report found')
    corporate_template = corporate_candidates[0][1]
    inspect_template(corporate_template)
    print('CORPORATE TEMPLATE SELECTED:', corporate_template, flush=True)
    fiscal=get_autozone_fiscal(args.date)
    fy=fiscal['fiscal_year']%100
    stem=f'Freight VCB List Report {args.date:%m-%d-%Y} - P{fiscal["fiscal_period"]} FY{fy:02d}'
    local_folder=source/f'VCB List Report FY {fy:02d}'
    published_folder=destination/f'VCB List Report FY {fy:02d}'
    report=local_folder/(stem+'.xlsx');audit=local_folder/(stem+'_AUDIT.xlsx')
    pub_report=published_folder/report.name;pub_audit=published_folder/audit.name
    lock=source/'.vcb_runner.lock';owned=False;fd=None
    try:
        try:fd=os.open(str(lock),os.O_CREAT|os.O_EXCL|os.O_WRONLY,0o600);owned=True
        except FileExistsError:raise RuntimeError('RUN_IN_PROGRESS or stale lock; investigate before removing')
        os.write(fd,f'pid={os.getpid()} time={time.time()}\n'.encode());os.close(fd);fd=None
        if pub_report.exists() and pub_audit.exists():
            # Presence alone is not proof of integrity; compare against locally validated sources.
            if not report.is_file() or not audit.is_file():raise RuntimeError('Published pair exists but local sources missing; review manually')
            from vcb_publish_v9 import sha
            from vcb_publish_v7 import ensure_report,check_audit
            ensure_report(report);check_audit(report)
            if sha(report)!=sha(pub_report) or sha(audit)!=sha(pub_audit):
                raise RuntimeError('Published files differ from local sources; review manually')
            print('ALREADY_PUBLISHED_VERIFIED: matching report and audit; no publication needed')
            child('vcb_email_adapter.py',['--report',str(pub_report),'--source',str(report)])
            if args.send_test:
                        child(
                            'vcb_email_test_send.py',
                            ['--date', args.date.isoformat(), '--approval', args.approval]
                        )
            #print('RUNNER SUCCESS: publication already verified; email DRY RUN completed. No email sent.')
            if args.send_test:
                print('RUNNER SUCCESS: publication verified; controlled test email processed.')
            else:
                print('RUNNER SUCCESS: publication verified; email DRY RUN completed. No email sent.')
            return 0
        if pub_report.exists() or pub_audit.exists():
            raise RuntimeError('PARTIAL_PUBLICATION: only one destination exists; no automatic repair')
        if report.exists()!=audit.exists():
            raise RuntimeError('PARTIAL_LOCAL_OUTPUT: only one local file exists; manual review')
        if not report.exists():
            cmd=['--test-root',str(source),'--date',args.date.isoformat(),'--source','oracle']
            cmd+=['--template-report',str(corporate_template)]
            if seed:cmd+=['--seed-report',str(seed)]
            if not args.dry_run:cmd.append('--apply')
            child('vcb_local_v8.py',cmd)
        else:
            print('LOCAL_PAIR_EXISTS: reusing previously generated report and audit')
        if args.dry_run and not report.exists():
            print('DRY RUN: publication cannot validate a report that has not been generated yet')
            return 0
        cmd=['--report',str(report),'--reports-root',str(destination),'--allow-create-fy']
        if not args.dry_run:cmd+=['--publish','--approval','PUBLISH']
        child('vcb_publish_v9.py',cmd)
        if not args.dry_run:
            from vcb_publish_v9 import sha
            if not pub_report.is_file() or not pub_audit.is_file() or sha(report)!=sha(pub_report) or sha(audit)!=sha(pub_audit):
                raise RuntimeError('Publication not complete or hash mismatch; no email')
            child('vcb_email_adapter.py',['--report',str(pub_report),'--source',str(report)])
            if args.send_test:
                child(
                    'vcb_email_test_send.py',
                    ['--date', args.date.isoformat(), '--approval', args.approval]
                )
            #print('RUNNER SUCCESS: local publication verified; email DRY RUN completed. No email sent.')
            if args.send_test:
                print('RUNNER SUCCESS: local publication verified; controlled test email processed.')
            else:
                print('RUNNER SUCCESS: local publication verified; email DRY RUN completed. No email sent.')
        else:print('RUNNER DRY RUN PASSED: no publication or email')
        return 0
    finally:
        if fd is not None:os.close(fd)
        if owned and lock.exists():lock.unlink()

if __name__=='__main__':
    try:sys.exit(run())
    except Exception as exc:
        print('RUNNER STOPPED:',exc,file=sys.stderr)
        sys.exit(1)
