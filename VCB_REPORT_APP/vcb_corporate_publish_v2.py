"""VCB Corporate Publisher V2: read-only preflight and V9 dry-run.

This version has NO write or publish operation. It never creates directories,
files, or locks, and never calls the publication engine.
"""
import argparse
import hashlib
import sys
import subprocess
from datetime import date
from pathlib import Path
from zipfile import ZipFile, BadZipFile

from fiscal_calendar import get_autozone_fiscal

ROOT = Path(__file__).resolve().parent
CORPORATE_ROOT = Path(r'\\AZ\ssc\Finance\Common\Vendor Relations\VCB List Report')
LOCAL_ROOT = ROOT / 'VCB_ORACLE_TEST'


def sha256(path):
    digest = hashlib.sha256()
    with path.open('rb') as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def check_xlsx(path):
    if not path.is_file():
        return False
    try:
        with ZipFile(path, 'r') as archive:
            return archive.testzip() is None and '[Content_Types].xml' in archive.namelist()
    except (OSError, BadZipFile):
        return False


def run():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--date', type=date.fromisoformat, required=True)
    parser.add_argument('--check', action='store_true', help='Only inspect the destination')
    parser.add_argument('--simulate', action='store_true', help='Inspect and invoke V9 without --publish')
    args = parser.parse_args()
    if args.check == args.simulate:
        parser.error('Choose exactly one of --check or --simulate')
    fiscal = get_autozone_fiscal(args.date)
    fy = fiscal['fiscal_year'] % 100
    period = fiscal['fiscal_period']
    stem = f'Freight VCB List Report {args.date:%m-%d-%Y} - P{period} FY{fy:02d}'
    folder = f'VCB List Report FY {fy:02d}'
    local_report = LOCAL_ROOT / folder / (stem + '.xlsx')
    local_audit = LOCAL_ROOT / folder / (stem + '_AUDIT.xlsx')
    target_dir = CORPORATE_ROOT / folder
    target_report = target_dir / local_report.name
    target_audit = target_dir / local_audit.name

    print('MODE:', 'CORPORATE V9 SIMULATION' if args.simulate else 'CORPORATE READ-ONLY CHECK')
    print('DATE:', args.date.isoformat(), 'PERIOD:', f'P{period} FY{fy:02d}')
    print('CORPORATE ROOT:', CORPORATE_ROOT)
    print('TARGET REPORT:', target_report)
    print('TARGET AUDIT:', target_audit)
    if not CORPORATE_ROOT.is_dir():
        print('ACCESS_DENIED_OR_MISSING: corporate root unavailable')
        return 2
    if not target_dir.is_dir():
        print('TARGET_FY_MISSING: fiscal folder does not exist; no changes made')
        return 2
    try:
        report_exists = target_report.exists()
        audit_exists = target_audit.exists()
        if report_exists and not target_report.is_file() or audit_exists and not target_audit.is_file():
            print('TARGET_CONFLICT: target name is not a regular file')
            return 2
        print('CORPORATE REPORT EXISTS:', report_exists)
        print('CORPORATE AUDIT EXISTS:', audit_exists)
        if report_exists != audit_exists:
            print('PARTIAL_PUBLICATION: exactly one corporate file exists; no changes made')
            return 0
        if not check_xlsx(local_report) or not check_xlsx(local_audit):
            print('LOCAL_SOURCE_MISSING_OR_INVALID: both valid local XLSX files required')
            return 2
        print('LOCAL SOURCE PAIR: valid XLSX containers')
        if report_exists:
            if not check_xlsx(target_report) or not check_xlsx(target_audit):
                print('CORPORATE_FILE_INVALID: no changes made')
                return 2
            if sha256(local_report) == sha256(target_report) and sha256(local_audit) == sha256(target_audit):
                print('ALREADY_PUBLISHED_VERIFIED: matching SHA256; no changes made')
            else:
                print('EXISTING_REPORT_CONFLICT: existing pair differs; no changes made')
        else:
            print('NEW_REPORT_CANDIDATE: target names free; no changes made')
            if args.simulate:
                command = [sys.executable, str(ROOT / 'vcb_publish_v9.py'),
                           '--report', str(local_report), '--reports-root', str(CORPORATE_ROOT)]
                print('STEP: V9 DRY RUN (no --publish, no --approval, no --allow-create-fy)', flush=True)
                result = subprocess.run(command, cwd=str(ROOT), check=False)
                if result.returncode:
                    print('V9_VALIDATION_FAILED: no changes made')
                    return 2
                print('READY_FOR_PUBLICATION: V9 dry run passed; no changes made')
        return 0
    except (OSError, PermissionError) as exc:
        print('ACCESS_ERROR:', type(exc).__name__, str(exc))
        return 2


if __name__ == '__main__':
    try:
        sys.exit(run())
    except Exception as exc:
        print('CHECK STOPPED:', exc, file=sys.stderr)
        sys.exit(2)
