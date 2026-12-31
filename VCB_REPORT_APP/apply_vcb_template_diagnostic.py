"""One-time, guarded patch: add read-only corporate template diagnostic to VCB runner."""
from pathlib import Path
import ast
import shutil

root = Path(__file__).resolve().parent
runner = root / 'vcb_runner.py'
if not runner.is_file():
    raise SystemExit('STOP: vcb_runner.py not found beside patch script')
source = runner.read_text(encoding='utf-8')
marker = 'CORPORATE TEMPLATE SELECTED:'
if marker in source:
    raise SystemExit('STOP: diagnostic already installed; no changes')
anchor = "    fiscal=get_autozone_fiscal(args.date)"
if source.count(anchor) != 1:
    raise SystemExit('STOP: expected fiscal anchor not found exactly once; no changes')
block = '''    # Stage 6.5: corporate template discovery only. No change to V8 arguments.
    from vcb_shared_v6 import find_reports, inspect_template
    corporate_root = Path(r'\\\\AZ\\ssc\\Finance\\Common\\Vendor Relations\\VCB List Report')
    corporate_candidates = [(stamp, path) for stamp, path in find_reports(corporate_root, args.date) if stamp < args.date]
    if not corporate_candidates:
        raise RuntimeError('NO_CORPORATE_TEMPLATE: no prior corporate report found')
    corporate_template = corporate_candidates[0][1]
    inspect_template(corporate_template)
    print('CORPORATE TEMPLATE SELECTED:', corporate_template, flush=True)
'''
updated = source.replace(anchor, block + anchor)
ast.parse(updated)
backup = root / 'vcb_runner.py.before_stage65.bak'
if backup.exists():
    raise SystemExit('STOP: backup already exists; no changes')
shutil.copy2(runner, backup)
runner.write_text(updated, encoding='utf-8')
print('PATCH APPLIED: corporate template diagnostic only')
print('BACKUP:', backup.name)
print('V8 template selection unchanged; local publication and email behavior unchanged')
