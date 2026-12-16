"""VCB List Report v1 - procesamiento local seguro.
Uso: python vcb_report_v1.py --template "reporte.xlsx" [--data-csv "VCBList.csv"] [--output-dir "preview"]
No conecta Oracle, no renombra fechas, no envia correo, no modifica el original.
"""
import argparse
import csv
import re
from collections import Counter, defaultdict
from copy import copy
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

HEADERS = ('POV','DC','APV','NAME','POV ACTIVE','APV ACTIVE','FRT PMT','FRT INSTRUCTIONS','VCB LIST','INCONSISTENT')
# Reglas provisionales; confirmar con Deyanira antes de produccion.
EXCLUDED_APV = {'58356','186004','144173','144367','195432','144628','30125','186396'}
EXCLUDED_NAME_PATTERNS = ('SHERWIN WILLIAMS','OBSOLECEN','MOVERAS','HEWLETT PACKARD','LKQ','ROTEX','WETHERILL','MAGNAFLOW','BOSAL','FEDERAL MOGUL MOTOR PARTS','POWER TRAIN','FCS')

def normalized(value):
    return re.sub(r'\s+',' ',str(value or '').strip()).upper()

def apv(value):
    if value is None or isinstance(value,bool):return None
    s=str(value).strip()
    if re.fullmatch(r'[0-9]+(?:\.0+)?',s):return str(int(s.split('.')[0]))
    return None

def get_sheet(wb,suffix):
    found=[s for s in wb if s.title.endswith('_'+suffix)]
    if len(found)!=1:raise ValueError(f'Se esperaba una hoja para {suffix}, encontradas {len(found)}')
    return found[0]

def extract_data(ws, data_csv):
    if data_csv:
        with data_csv.open(encoding='utf-8-sig',newline='') as f:
            reader=csv.reader(f)
            if tuple(next(reader,[]))!=HEADERS:raise ValueError('CSV: encabezados diferentes a los esperados')
            rows=[tuple(r) for r in reader]
    else:
        rows=[tuple(r) for r in ws.iter_rows(min_row=2,max_col=10,values_only=True) if any(v is not None for v in r)]
    if not rows or any(len(r)!=10 for r in rows):raise ValueError('Consulta vacia o filas con columnas incorrectas')
    return rows

def replace_rows(ws, rows, width):
    style=[copy(ws.cell(2,c)._style) for c in range(1,width+1)] if ws.max_row>1 else [copy(ws.cell(1,c)._style) for c in range(1,width+1)]
    if ws.max_row>1:ws.delete_rows(2,ws.max_row-1)
    for i,row in enumerate(rows,2):
        for j,value in enumerate(row,1):
            cell=ws.cell(i,j,value)
            cell._style=copy(style[j-1])
    ws.auto_filter.ref=f'A1:{ws.cell(1,width).column_letter}{max(1,len(rows)+1)}'
    # limpiar criterios anteriores
    ws.auto_filter.filterColumn=[]

def run(template, data_csv, output_dir):
    if not template.is_file():raise FileNotFoundError(template)
    if data_csv and not data_csv.is_file():raise FileNotFoundError(data_csv)
    wb=load_workbook(template)
    q=get_sheet(wb,'QRY_RESULTS'); d=get_sheet(wb,'DONOTINCLUDE'); inc=get_sheet(wb,'INCONSISTENT'); v=get_sheet(wb,'VCB LIST')
    for ws in (q,d,inc):
        if tuple(ws.cell(1,i).value for i in range(1,11))!=HEADERS:raise ValueError(f'Encabezados invalidos: {ws.title}')
    if (v['A1'].value,v['B1'].value)!=('APV','NAME'):raise ValueError('Encabezados invalidos: VCB LIST')
    old=defaultdict(list)
    for row in v.iter_rows(min_row=2,max_col=2,values_only=True):
        k=apv(row[0]); name=str(row[1] or '').strip()
        if k:old[k].append(name)
    rows=extract_data(q,data_csv)
    excluded_rows=[r for r in rows if normalized(r[8])=='DO NOT INCLUDE']
    inconsistent_rows=[r for r in rows if normalized(r[9])=='INCONSISTENT']
    candidates=defaultdict(set); invalid=[]
    for r in rows:
        if normalized(r[8])=='VCB LIST' and not normalized(r[9]):
            k=apv(r[2]); name=str(r[3] or '').strip()
            if not k or not name:invalid.append((r[2],r[3]))
            else:candidates[k].add(name)
    if invalid:raise ValueError(f'{len(invalid)} filas candidatas con APV/NAME invalido')
    eligible={}; exceptions={}; conflicts={}
    for k,names in candidates.items():
        ordered=sorted(names,key=lambda n:(normalized(n),n))
        if len({normalized(n) for n in names})>1:conflicts[k]=ordered
        clean=lambda t:re.sub(r'[^A-Z0-9]+',' ',normalized(t)).strip()
        reason='APV' if k in EXCLUDED_APV else ('NAME' if any(any(clean(pattern) in clean(name) for pattern in EXCLUDED_NAME_PATTERNS) for name in names) else '')
        if reason:exceptions[k]=reason
        else:eligible[k]=ordered
    final={k:names[0] for k,names in eligible.items()}
    changes=[]
    for k in sorted(set(old)|set(candidates),key=int):
        previous=old.get(k,[]);old_name=previous[0] if previous else ''
        if k in exceptions:
            changes.append((k,old_name,' | '.join(sorted(candidates[k])),'EXCLUDED',exceptions[k]));continue
        if k not in final:
            changes.append((k,old_name,'','REMOVED','Not present in current eligible query results'));continue
        current=final[k]
        if k in conflicts:
            changes.append((k,old_name,current,'ALERT_NAME_CONFLICT','MULTIPLE ORACLE NAMES: '+' | '.join(conflicts[k])));continue
        action='ADDED' if not previous else ('NAME_UPDATED' if normalized(old_name)!=normalized(current) else 'KEPT')
        changes.append((k,old_name,current,action,''))
    for k in sorted(set(conflicts)&set(exceptions),key=int):
        changes.append((k,old[k][0] if k in old else '', ' | '.join(conflicts[k]), 'ALERT_NAME_CONFLICT', 'Excluded APV; multiple Oracle names'))
    output_dir.mkdir(parents=True,exist_ok=True)
    out=output_dir/(template.stem+'_V3_PREVIEW.xlsx')
    audit=output_dir/(template.stem+'_V3_AUDIT.csv')
    if out.exists() or audit.exists():raise FileExistsError('Salida existente: usa otro directorio de preview para evitar sobrescribir')
    replace_rows(q,rows,10)
    replace_rows(d,excluded_rows,10)
    replace_rows(inc,inconsistent_rows,10)
    replace_rows(v,[(int(k),final[k]) for k in sorted(final,key=int,reverse=True)],2)
    wb.save(out)
    check=load_workbook(out,read_only=True,data_only=True)
    counts=[get_sheet(check,s).max_row-1 for s in ('QRY_RESULTS','DONOTINCLUDE','INCONSISTENT','VCB LIST')]
    expected=[len(rows),len(excluded_rows),len(inconsistent_rows),len(final)]
    check.close()
    if counts!=expected:
        out.unlink(missing_ok=True);raise RuntimeError(f'Validacion fallida: {counts} != {expected}')
    with audit.open('w',newline='',encoding='utf-8-sig') as f:
        writer=csv.writer(f);writer.writerow(['APV','OLD_NAME','NEW_NAME','ACTION','DETAIL']);writer.writerows(changes)
    print('VALIDACION OK | filas QRY, DO NOT INCLUDE, INCONSISTENT, VCB:',counts)
    print('Acciones:',dict(Counter(r[3] for r in changes)))
    print('ALERTA APV con multiples NAME:',len(conflicts))
    if conflicts:print('REVISION OBLIGATORIA antes de distribuir')
    print('Excel:',out,'\nAuditoria:',audit)

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--template',required=True,type=Path)
    p.add_argument('--data-csv',type=Path,help='Exportacion de VCBList con 10 columnas; si se omite, usa QRY_RESULTS del Excel')
    p.add_argument('--output-dir',type=Path,default=Path('preview'))
    a=p.parse_args()
    run(a.template.resolve(),a.data_csv.resolve() if a.data_csv else None,a.output_dir.resolve())
