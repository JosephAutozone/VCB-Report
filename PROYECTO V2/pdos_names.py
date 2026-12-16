"""Genera CSV de diferencias NAME por APV sin modificar Excel.
Ejemplos:
 py vcb_name_review.py --source audit --audit "preview_oracle_v2\Freight VCB List Report 11-02-2026 - P3 FY27_V1_AUDIT.csv"
 py vcb_name_review.py --source oracle --template "Freight VCB List Report 11-02-2026 - P3 FY27.xlsx"
 py vcb_name_review.py --source workbook --template "Freight VCB List Report 11-02-2026 - P3 FY27.xlsx"
"""
import argparse
import csv
import tempfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook

FIELDS=['APV','NOMBRE_ANTERIOR','NOMBRE_ORACLE','TIPO_DIFERENCIA','DECISION_DEYA','COMENTARIOS']

def norm(s):return ' '.join(str(s or '').upper().split())

def apv(value):
    if value is None:return None
    s=str(value).strip()
    if s.isdigit():return str(int(s))
    if s.endswith('.0') and s[:-2].isdigit():return str(int(s[:-2]))
    return None

def classify(old,new):
    if norm(old)==norm(new):return 'SOLO_ESPACIOS_MAYUSCULAS'
    import re
    simple=lambda s:re.sub('[^A-Z0-9]','',norm(s))
    if simple(old)==simple(new):return 'PUNTUACION_FORMATO'
    return 'REVISAR_NOMBRE'

def from_audit(path):
    with path.open(encoding='utf-8-sig',newline='') as f:
        reader=csv.DictReader(f)
        needed={'APV','OLD_NAME','NEW_NAME','ACTION'}
        if not needed.issubset(reader.fieldnames or []):raise ValueError('CSV de auditoria con encabezados incorrectos')
        return [(r['APV'],r['OLD_NAME'],r['NEW_NAME']) for r in reader if r['ACTION']=='NAME_DIFFERENCE']

def from_workbook(template, csv_path=None):
    wb=load_workbook(template,read_only=True,data_only=True)
    old_sheet=next((s for s in wb if s.title.endswith('_VCB LIST')),None)
    qry=next((s for s in wb if s.title.endswith('_QRY_RESULTS')),None)
    if old_sheet is None or qry is None:raise ValueError('Faltan hojas VCB LIST o QRY_RESULTS')
    old=defaultdict(set)
    for r in old_sheet.iter_rows(min_row=2,max_col=2,values_only=True):
        k=apv(r[0]);name=str(r[1] or '').strip()
        if k and name:old[k].add(name)
    current=defaultdict(set)
    if csv_path:
        with csv_path.open(encoding='utf-8-sig',newline='') as f:
            reader=csv.reader(f);headers=next(reader,None)
            if headers!=['POV','DC','APV','NAME','POV ACTIVE','APV ACTIVE','FRT PMT','FRT INSTRUCTIONS','VCB LIST','INCONSISTENT']:
                raise ValueError('Encabezados de VCBList inesperados')
            rows=reader
            for r in rows:
                if len(r)!=10:raise ValueError('Fila de consulta con numero de columnas inesperado')
                if norm(r[8])=='VCB LIST' and not norm(r[9]):
                    k=apv(r[2]);name=str(r[3] or '').strip()
                    if k and name:current[k].add(name)
    else:
        for r in qry.iter_rows(min_row=2,max_col=10,values_only=True):
            if norm(r[8])=='VCB LIST' and not norm(r[9]):
                k=apv(r[2]);name=str(r[3] or '').strip()
                if k and name:current[k].add(name)
    wb.close()
    result=[]
    for k in sorted(set(old)&set(current),key=int):
        before=sorted(old[k]);after=sorted(current[k]);before_norm={norm(x) for x in before}
        if not any(norm(x) in before_norm for x in after):
            for new in after:
                result.append((k,' | '.join(before),new))
    return result

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--source',choices=['audit','workbook','oracle'],required=True)
    p.add_argument('--audit',type=Path)
    p.add_argument('--template',type=Path)
    p.add_argument('--sql',type=Path,default=Path(__file__).with_name('VCBList.sql'))
    p.add_argument('--output',type=Path,default=Path('VCB_NAME_REVIEW.csv'))
    a=p.parse_args()
    if a.output.exists():p.error('El archivo de salida ya existe; indica otro --output para evitar sobrescribir')
    if a.source=='audit':
        if not a.audit or not a.audit.is_file():p.error('--source audit requiere --audit existente')
        differences=from_audit(a.audit)
    else:
        if not a.template or not a.template.is_file():p.error('Se requiere --template existente')
        if a.source=='oracle':
            from vcb_report_v2 import oracle_export
            with tempfile.TemporaryDirectory(prefix='vcb_names_') as d:
                temp=Path(d)/'vcb.csv'
                oracle_export(a.sql,temp)
                differences=from_workbook(a.template,temp)
        else:differences=from_workbook(a.template)
    a.output.parent.mkdir(parents=True,exist_ok=True)
    with a.output.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f);w.writerow(FIELDS)
        for k,old,new in differences:w.writerow([k,old,new,classify(old,new),'',''])
    print(f'Diferencias encontradas: {len(differences)}')
    print(f'CSV para revision: {a.output.resolve()}')
    print('No se modificaron archivos Excel ni se enviaron correos.')
if __name__=='__main__':main()
