"""VCB List Report v4. Oracle or workbook, local preview only.
Requires: openpyxl, oracledb (only for Oracle mode).
Environment: VCB_ORACLE_USER, VCB_ORACLE_PASSWORD, VCB_ORACLE_DSN.
"""
import argparse
import os
import re
from collections import Counter, defaultdict
from copy import copy
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HEADERS=['POV','DC','APV','NAME','POV ACTIVE','APV ACTIVE','FRT PMT','FRT INSTRUCTIONS','VCB LIST','INCONSISTENT']
EXCLUDED_APV={'58356','186004','144173','144367','195432','144628','30125','186396'}
EXCLUDED_NAMES=('SHERWIN WILLIAMS','OBSOLECEN','MOVERAS','HEWLETT PACKARD','LKQ','ROTEX','WETHERILL','MAGNAFLOW','BOSAL','FEDERAL MOGUL MOTOR PARTS','POWER TRAIN','FCS')
ACTIONS=('ADDED','REMOVED','NAME_UPDATED','KEPT','EXCLUDED','ALERT_NAME_CONFLICT')

def norm(value):return ' '.join(str(value or '').upper().split())
def plain(value):return re.sub(r'[^A-Z0-9]+',' ',norm(value)).strip()
def apv(value):
    if value is None or isinstance(value,bool):return None
    s=str(value).strip()
    if re.fullmatch(r'[0-9]+(?:\.0+)?',s):return str(int(s.split('.')[0]))
    return None

def sheet(wb,suffix):
    found=[s for s in wb if s.title.endswith('_'+suffix)]
    if len(found)!=1:raise ValueError('Se esperaba una hoja: '+suffix)
    return found[0]

def oracle_rows(sql_path):
    import oracledb
    vals=[os.getenv(k) for k in ('VCB_ORACLE_USER','VCB_ORACLE_PASSWORD','VCB_ORACLE_DSN')]
    if not all(vals):raise ValueError('Faltan variables VCB_ORACLE_USER, PASSWORD o DSN')
    client=os.getenv('VCB_ORACLE_CLIENT_LIB_DIR')
    if client:oracledb.init_oracle_client(lib_dir=client)
    sql=sql_path.read_text(encoding='utf-8-sig').strip().rstrip(';')
    if not sql.upper().startswith('WITH VCB AS'):raise ValueError('SQL inesperado')
    with oracledb.connect(user=vals[0],password=vals[1],dsn=vals[2]) as conn:
        with conn.cursor() as cur:
            cur.execute(sql)
            names=[d[0].upper() for d in cur.description]
            if names!=HEADERS:raise ValueError('Columnas Oracle inesperadas: '+repr(names))
            rows=[]
            while True:
                batch=cur.fetchmany(2000)
                if not batch:break
                rows.extend(tuple(r) for r in batch)
    return rows

def write_sheet(ws,rows,width):
    styles=[copy(ws.cell(2,j)._style) for j in range(1,width+1)] if ws.max_row>1 else [copy(ws.cell(1,j)._style) for j in range(1,width+1)]
    if ws.max_row>1:ws.delete_rows(2,ws.max_row-1)
    for i,row in enumerate(rows,2):
        for j,value in enumerate(row,1):
            c=ws.cell(i,j,value);c._style=copy(styles[j-1])
    ws.auto_filter.ref=f'A1:{get_column_letter(width)}{len(rows)+1}'
    ws.auto_filter.filterColumn=[]

def audit_file(path,changes,counts,rows_count,final_count,conflicts):
    aw=Workbook();detail=aw.active;detail.title='Change Details'
    detail.append(['APV','OLD_NAME','NEW_NAME','ACTION','DETAIL'])
    for row in changes:detail.append([int(row[0]),*row[1:]])
    summary=aw.create_sheet('Summary')
    summary.append(['VCB LIST REPORT - AUDIT SUMMARY'])
    summary.append(['Action','Count'])
    for action in ACTIONS:summary.append([action,counts[action]])
    summary.append(['TOTAL ACTIONS',len(changes)])
    summary.append([])
    summary.append(['QRY_RESULTS Rows',rows_count])
    summary.append(['Final VCB LIST Vendors',final_count])
    summary.append(['APVs with Name Conflicts',len(conflicts)])
    summary.append(['Status','REVIEW NAME CONFLICTS' if conflicts else 'NO NAME CONFLICTS'])
    summary.append(['Note','Exclusions and vendor names are based on the current query. Review before distribution.'])
    for ws in (detail,summary):
        ws.freeze_panes='A2' if ws==detail else 'B3'
        ws.sheet_view.showGridLines=False
        for c in ws[1 if ws==detail else 2]:
            c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='17365D')
            c.alignment=Alignment(wrap_text=True)
    detail.auto_filter.ref=f'A1:E{detail.max_row}'
    for col,width in {'A':15,'B':43,'C':43,'D':25,'E':80}.items():detail.column_dimensions[col].width=width
    summary.column_dimensions['A'].width=43;summary.column_dimensions['B'].width=78
    summary['A1'].font=Font(bold=True,size=15,color='17365D')
    if conflicts:
        for row in detail.iter_rows(min_row=2):
            if row[3].value=='ALERT_NAME_CONFLICT':
                for c in row:c.fill=PatternFill('solid',fgColor='FFCCCC')
    aw.save(path)

def run(template,source,sql,output_dir):
    wb=load_workbook(template)
    q=sheet(wb,'QRY_RESULTS');d=sheet(wb,'DONOTINCLUDE');inc=sheet(wb,'INCONSISTENT');v=sheet(wb,'VCB LIST')
    for ws in (q,d,inc):
        if [ws.cell(1,j).value for j in range(1,11)]!=HEADERS:raise ValueError('Encabezados invalidos en '+ws.title)
    if [v['A1'].value,v['B1'].value]!=['APV','NAME']:raise ValueError('Encabezados invalidos VCB LIST')
    old={}
    for a,n in v.iter_rows(min_row=2,max_col=2,values_only=True):
        key=apv(a)
        if key and key not in old:old[key]=str(n or '').strip()
    rows=oracle_rows(sql) if source=='oracle' else [tuple(r) for r in q.iter_rows(min_row=2,max_col=10,values_only=True) if any(x is not None for x in r)]
    if not rows:raise ValueError('La consulta no devolvio registros')
    excluded_rows=[r for r in rows if norm(r[8])=='DO NOT INCLUDE']
    inconsistent_rows=[r for r in rows if norm(r[9])=='INCONSISTENT']
    candidates=defaultdict(set);invalid=[]
    for r in rows:
        if norm(r[8])=='VCB LIST' and not norm(r[9]):
            key=apv(r[2]);name=str(r[3] or '').strip()
            if not key or not name:invalid.append((r[2],name))
            else:candidates[key].add(name)
    if invalid:raise ValueError(f'{len(invalid)} candidatos con APV o NAME invalido')
    final={};exceptions={};conflicts={}
    for key,names in candidates.items():
        ordered=sorted(names,key=lambda n:(norm(n),n))
        if len({norm(n) for n in names})>1:conflicts[key]=ordered
        reason='APV' if key in EXCLUDED_APV else ('NAME' if any(any(plain(pattern) in plain(n) for pattern in EXCLUDED_NAMES) for n in names) else '')
        if reason:exceptions[key]=reason
        else:final[key]=ordered[0]
    changes=[]
    for key in sorted(set(old)|set(candidates),key=int):
        prev=old.get(key,'')
        if key in exceptions:
            changes.append((key,prev,' | '.join(sorted(candidates[key])),'EXCLUDED',exceptions[key]))
        elif key not in final:
            changes.append((key,prev,'','REMOVED','No longer eligible'))
        elif key in conflicts:
            changes.append((key,prev,final[key],'ALERT_NAME_CONFLICT',' | '.join(conflicts[key])))
        else:
            action='ADDED' if key not in old else ('NAME_UPDATED' if norm(prev)!=norm(final[key]) else 'KEPT')
            changes.append((key,prev,final[key],action,''))
    for key in sorted(set(conflicts)&set(exceptions),key=int):
        changes.append((key,old.get(key,''),' | '.join(conflicts[key]),'ALERT_NAME_CONFLICT','Excluded APV'))
    output_dir.mkdir(parents=True,exist_ok=True)
    report=output_dir/(template.stem+'_V4_PREVIEW.xlsx')
    audit=output_dir/(template.stem+'_V4_AUDIT.xlsx')
    if report.exists() or audit.exists():raise FileExistsError('Archivos de salida existentes; usa otra carpeta')
    write_sheet(q,rows,10);write_sheet(d,excluded_rows,10);write_sheet(inc,inconsistent_rows,10)
    write_sheet(v,[(int(key),final[key]) for key in sorted(final,key=int)],2)
    wb.save(report)
    check=load_workbook(report,read_only=True)
    actual=[sheet(check,n).max_row-1 for n in ('QRY_RESULTS','DONOTINCLUDE','INCONSISTENT','VCB LIST')]
    expected=[len(rows),len(excluded_rows),len(inconsistent_rows),len(final)]
    check.close()
    if actual!=expected:
        report.unlink(missing_ok=True);raise RuntimeError(f'Validacion fallida: {actual} != {expected}')
    counts=Counter(r[3] for r in changes)
    audit_file(audit,changes,counts,len(rows),len(final),conflicts)
    print('VALIDATION PASSED:',actual)
    print('Actions:',dict(counts))
    print('Name conflict alerts:',len(conflicts))
    if conflicts:print('REVIEW REQUIRED before distribution')
    print('Report:',report,'\nExcel Audit:',audit)

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--source',choices=('oracle','workbook'),default='workbook')
    p.add_argument('--template',required=True,type=Path)
    p.add_argument('--sql',type=Path,default=Path(__file__).with_name('VCBList.sql'))
    p.add_argument('--output-dir',type=Path,default=Path('preview'))
    a=p.parse_args();run(a.template.resolve(),a.source,a.sql.resolve(),a.output_dir.resolve())
