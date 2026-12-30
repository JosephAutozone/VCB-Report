"""Corporate VCB test publisher. Default simulation; real write requires explicit approval."""
import argparse
import hashlib
import subprocess
import sys
from datetime import date
from pathlib import Path
from fiscal_calendar import get_autozone_fiscal
from vcb_publish_v9 import DEFAULT_ROOT

ROOT = Path(__file__).resolve().parent
CORPORATE = Path(r'\\AZ\ssc\Finance\Common\Vendor Relations\VCB List Report')

def digest(path):
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1048576), b''):
            h.update(chunk)
    return h.hexdigest()

def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--date', type=date.fromisoformat, required=True)
    p.add_argument('--publish-test', action='store_true')
    p.add_argument('--approval', default='')
    args = p.parse_args()
    if args.publish_test:
        if args.date.isoformat() != '2027-01-21' or args.approval != 'PUBLISH_CORPORATE_TEST':
            p.error('Real test requires --date 2027-01-21 --approval PUBLISH_CORPORATE_TEST')
    elif args.approval:
        p.error('--approval is only valid with --publish-test')
    fiscal = get_autozone_fiscal(args.date)
    fy = fiscal['fiscal_year'] % 100
    period = fiscal['fiscal_period']
    stem = f'Freight VCB List Report {args.date:%m-%d-%Y} - P{period} FY{fy:02d}'
    folder = f'VCB List Report FY {fy:02d}'
    src = ROOT / 'VCB_ORACLE_TEST' / folder / (stem + '.xlsx')
    audit = src.with_name(stem + '_AUDIT.xlsx')
    target_dir = CORPORATE / folder
    dest = target_dir / src.name
    dest_audit = target_dir / audit.name
    print('MODE:', 'AUTHORIZED CORPORATE TEST' if args.publish_test else 'CORPORATE SIMULATION', flush=True)
    print('SOURCE:', src)
    print('TARGET:', dest)
    print('AUDIT TARGET:', dest_audit)
    if not target_dir.is_dir():
        raise RuntimeError('Corporate FY folder missing or inaccessible')
    if dest.exists() or dest_audit.exists():
        print('PUBLICATION_BLOCKED: target report or audit already exists; no changes made')
        return 2
    if not src.is_file() or not audit.is_file():
        raise RuntimeError('Local report/audit pair missing')
    # Require exact same resolved target as V9 before any invocation.
    if CORPORATE.resolve(strict=True) != Path(DEFAULT_ROOT).resolve(strict=True):
        raise RuntimeError('ROOT_ALIAS_MISMATCH: corporate paths differ; no changes made')
    cmd = [sys.executable, str(ROOT / 'vcb_publish_v9.py'), '--report', str(src), '--reports-root', str(CORPORATE)]
    print('STEP: V9 DRY RUN', flush=True)
    if subprocess.run(cmd, cwd=ROOT, check=False).returncode:
        print('V9_VALIDATION_FAILED: no changes made')
        return 2
    if not args.publish_test:
        print('READY_FOR_PUBLICATION: dry run passed; no changes made')
        return 0
    if dest.exists() or dest_audit.exists():
        raise RuntimeError('Destination changed after preflight; stopped')
    print('STEP: V9 APPROVED TEST PUBLICATION', flush=True)
    if subprocess.run(cmd + ['--publish', '--approval', 'PUBLISH'], cwd=ROOT, check=False).returncode:
        raise RuntimeError('Publication failed; inspect share before retrying')
    if not dest.is_file() or not dest_audit.is_file():
        raise RuntimeError('Partial publication; manual review required')
    if digest(src) != digest(dest) or digest(audit) != digest(dest_audit):
        raise RuntimeError('Hash mismatch; manual review required')
    print('CORPORATE_TEST_PUBLISHED_AND_VERIFIED: report and audit SHA256 match')
    print('MANUAL_CLEANUP_REQUIRED:', dest)
    print('MANUAL_CLEANUP_REQUIRED:', dest_audit)
    return 0

if __name__ == '__main__':
    try:
        sys.exit(main())
    except Exception as exc:
        print('CORPORATE PUBLISHER STOPPED:', exc, file=sys.stderr)
        sys.exit(2)
