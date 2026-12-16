"""VCB Report v2: datos de Excel, CSV u Oracle, siempre en preview local.
Requisitos: pip install openpyxl oracledb
Oracle: definir VCB_ORACLE_USER, VCB_ORACLE_PASSWORD y VCB_ORACLE_DSN
Uso: python vcb_report_v2.py --source oracle --template "reporte.xlsx" --output-dir preview_oracle
     python vcb_report_v2.py --source workbook --template "reporte.xlsx" --output-dir preview_local
"""
import argparse
import csv
import os
import tempfile
from pathlib import Path
from vcb_report_v1 import HEADERS, run

def oracle_export(sql_path, destination):
    try:
        import oracledb
    except ImportError as exc:
        raise RuntimeError('Instala python-oracledb: pip install oracledb') from exc
    user=os.environ.get('VCB_ORACLE_USER')
    password=os.environ.get('VCB_ORACLE_PASSWORD')
    dsn=os.environ.get('VCB_ORACLE_DSN')
    if not all((user,password,dsn)):
        raise RuntimeError('Faltan variables VCB_ORACLE_USER, VCB_ORACLE_PASSWORD o VCB_ORACLE_DSN')
    client_dir=os.environ.get('VCB_ORACLE_CLIENT_LIB_DIR')
    if client_dir:oracledb.init_oracle_client(lib_dir=client_dir)
    sql=sql_path.read_text(encoding='utf-8-sig').strip().rstrip(';')
    if not sql.upper().startswith('WITH VCB AS'):
        raise ValueError('El archivo SQL no contiene la consulta VCBList esperada')
    with oracledb.connect(user=user,password=password,dsn=dsn) as conn:
        with conn.cursor() as cursor:
            cursor.execute(sql)
            cols=tuple(str(d[0]).upper() for d in cursor.description)
            if cols!=HEADERS:raise ValueError(f'Columnas Oracle inesperadas: {cols!r}')
            count=0
            with destination.open('w',encoding='utf-8-sig',newline='') as file:
                writer=csv.writer(file);writer.writerow(HEADERS)
                while True:
                    batch=cursor.fetchmany(2000)
                    if not batch:break
                    writer.writerows(batch);count+=len(batch)
            if count==0:raise ValueError('Oracle devolvio cero registros; no se genera reporte')
    print('Oracle VCBList: filas extraidas:',count)

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source',choices=['workbook','csv','oracle'],default='workbook')
    parser.add_argument('--template',type=Path,required=True)
    parser.add_argument('--data-csv',type=Path)
    parser.add_argument('--sql',type=Path,default=Path(__file__).with_name('VCBList.sql'))
    parser.add_argument('--output-dir',type=Path,default=Path('preview'))
    args=parser.parse_args()
    if args.source=='csv':
        if not args.data_csv:parser.error('--source csv requiere --data-csv')
        run(args.template.resolve(),args.data_csv.resolve(),args.output_dir.resolve())
    elif args.source=='oracle':
        with tempfile.TemporaryDirectory(prefix='vcb_oracle_') as tmp:
            csv_path=Path(tmp)/'VCBList.csv'
            oracle_export(args.sql.resolve(),csv_path)
            run(args.template.resolve(),csv_path,args.output_dir.resolve())
    else:
        run(args.template.resolve(),None,args.output_dir.resolve())

if __name__=='__main__':main()
