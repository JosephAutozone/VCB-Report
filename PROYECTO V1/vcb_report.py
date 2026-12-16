# -*- coding: utf-8 -*-
"""
VCB List Report - generacion automatica por periodo fiscal.

Uso:
    python vcb_report.py --setup            (una vez por usuario: guarda credenciales Oracle)
    python vcb_report.py --dry-run          (genera el Excel en .\\preview, no toca la carpeta de red ni envia correo)
    python vcb_report.py                    (corrida normal; idempotente por periodo)
    python vcb_report.py --force            (regenera aunque ya exista el archivo del periodo)
    python vcb_report.py --date 2026-11-02  (simula otra fecha)
    python vcb_report.py --email draft|send|none

Codigos de salida: 0 = OK u omitido (ya existia), 1 = error, 2 = OK con advertencias (correo forzado a borrador).
"""
from __future__ import annotations

import argparse
import configparser
import csv
import logging
import re
import shutil
import sys
import tempfile
from copy import copy
from datetime import date, datetime, timedelta
from decimal import Decimal
from logging.handlers import RotatingFileHandler
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
CONFIG_PATH = APP_DIR / "config.ini"
EXCEPTIONS_PATH = APP_DIR / "exceptions.csv"
SQL_PATH = APP_DIR / "sql" / "VCBList.sql"
BODY_PATH = APP_DIR / "email_body.txt"
LOG_DIR = APP_DIR / "logs"
PREVIEW_DIR = APP_DIR / "preview"

KEYRING_SERVICE = "VCBListReport"
FILE_PREFIX = "Freight VCB List Report"
HEADERS = ["POV", "DC", "APV", "NAME", "POV ACTIVE", "APV ACTIVE",
           "FRT PMT", "FRT INSTRUCTIONS", "VCB LIST", "INCONSISTENT"]
I_APV = HEADERS.index("APV")
I_NAME = HEADERS.index("NAME")
I_VCB = HEADERS.index("VCB LIST")
I_INC = HEADERS.index("INCONSISTENT")

FILE_DATE_RE = re.compile(r"(\d{2})-(\d{2})-(\d{4})")
SHEET_RE = re.compile(r"^\d{2}_\d{2}_\d{4}_(.+)$")
YEAR_IN_NAME_RE = re.compile(r"(?<!\d)(20\d{2}|\d{2})(?!\d)")
ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

log = logging.getLogger("vcb")


# --------------------------------------------------------------------------- utilidades
def setup_logging() -> None:
    LOG_DIR.mkdir(exist_ok=True)
    log.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    fh = RotatingFileHandler(LOG_DIR / "vcb_report.log", maxBytes=1_000_000,
                             backupCount=5, encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    log.addHandler(fh)
    log.addHandler(sh)


def load_config() -> configparser.ConfigParser:
    if not CONFIG_PATH.exists():
        raise RuntimeError(f"No existe {CONFIG_PATH}")
    cfg = configparser.ConfigParser(interpolation=None)
    cfg.read(CONFIG_PATH, encoding="utf-8")
    return cfg


def to_int(v):
    try:
        if v is None or isinstance(v, bool):
            return None
        if isinstance(v, int):
            return v
        if isinstance(v, (float, Decimal)):
            return int(v) if v == int(v) else None
        return int(str(v).strip())
    except (ValueError, OverflowError, ArithmeticError):
        return None


def clean_cell(v):
    if isinstance(v, Decimal):
        return int(v) if v == v.to_integral_value() else float(v)
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        return ILLEGAL_XML_RE.sub("", v)
    return v


def norm_name(s) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


# --------------------------------------------------------------------------- calendario fiscal
def fiscal_start(year: int) -> date:
    """El ano fiscal termina el ultimo sabado de agosto; inicia el domingo siguiente."""
    d = date(year, 8, 31)
    while d.weekday() != 5:
        d -= timedelta(days=1)
    return d + timedelta(days=1)


def fiscal_info(d: date):
    start = fiscal_start(d.year)
    if d < start:
        start = fiscal_start(d.year - 1)
    fy = start.year + 1
    period = min(13, (d - start).days // 28 + 1)
    return fy, period, start


# --------------------------------------------------------------------------- carpetas y archivos
def folder_year(name: str) -> int:
    m = YEAR_IN_NAME_RE.search(name)
    return int(m.group(1)) % 100 if m else -1


def find_fy_folder(base: Path, fy: int):
    yy = f"{fy % 100:02d}"
    pat = re.compile(rf"(?<!\d)(?:{fy}|{yy})(?!\d)")
    for sub in sorted(p for p in base.iterdir() if p.is_dir()):
        if pat.search(sub.name):
            return sub
    return None


def derive_folder_name(latest_name: str, fy: int) -> str:
    def rep(m):
        return str(fy) if len(m.group(1)) == 4 else f"{fy % 100:02d}"
    return YEAR_IN_NAME_RE.sub(rep, latest_name, count=1)


def newest_report(folder: Path, exclude_tag: str = ""):
    best, best_key = None, None
    for f in folder.glob("*.xlsx"):
        if f.name.startswith("~$") or (exclude_tag and f"- {exclude_tag}" in f.name):
            continue
        m = FILE_DATE_RE.search(f.name)
        if not m:
            continue
        mm, dd, yyyy = (int(x) for x in m.groups())
        try:
            d = date(yyyy, mm, dd)
        except ValueError:
            continue
        key = (d, f.stat().st_mtime)
        if best_key is None or key > best_key:
            best, best_key = f, key
    return best


def pick_template(base: Path, target, tag: str):
    folders = [target] if target is not None and target.exists() else []
    others = sorted((p for p in base.iterdir() if p.is_dir() and p != target),
                    key=lambda p: folder_year(p.name), reverse=True)
    for folder in folders + others:
        t = newest_report(folder, exclude_tag=tag)
        if t:
            return t
    return None


# --------------------------------------------------------------------------- Oracle
def get_credentials():
    import os
    user = os.environ.get("VCB_ORA_USER")
    pwd = os.environ.get("VCB_ORA_PASSWORD")
    if user and pwd:
        return user, pwd
    import keyring
    user = keyring.get_password(KEYRING_SERVICE, "oracle_user")
    pwd = keyring.get_password(KEYRING_SERVICE, "oracle_password")
    if not user or not pwd:
        raise RuntimeError("No hay credenciales guardadas. Ejecuta setup.bat (o: python vcb_report.py --setup).")
    return user, pwd


def oracle_connect(cfg):
    import oracledb
    lib = cfg.get("oracle", "client_lib_dir", fallback="").strip()
    if lib:
        oracledb.init_oracle_client(lib_dir=lib)
    user, pwd = get_credentials()
    dsn = cfg.get("oracle", "dsn").strip()
    return oracledb.connect(user=user, password=pwd, dsn=dsn)


def run_main_query(conn):
    if not SQL_PATH.exists():
        raise RuntimeError(f"Falta el archivo de la consulta: {SQL_PATH}")
    sql = SQL_PATH.read_text(encoding="utf-8-sig").strip().rstrip(";").strip()
    with conn.cursor() as cur:
        cur.arraysize = 5000
        cur.execute(sql)
        cols = [d[0].strip().upper() for d in cur.description]
        raw = cur.fetchall()
    if all(h in cols for h in HEADERS):
        idx = [cols.index(h) for h in HEADERS]
    elif len(cols) == len(HEADERS):
        log.warning("Los nombres de columna de la consulta no coinciden; se usa el orden por posicion: %s", cols)
        idx = list(range(len(HEADERS)))
    else:
        raise RuntimeError(f"La consulta devolvio columnas inesperadas: {cols}")
    return [tuple(clean_cell(r[i]) for i in idx) for r in raw]


def fetch_vendor_names(conn, apvs, chunk: int = 500):
    """Equivale a la consulta POV_APV: todos los nombres de proveedor por APV."""
    out = {}
    with conn.cursor() as cur:
        for i in range(0, len(apvs), chunk):
            part = apvs[i:i + chunk]
            binds = ",".join(f":{j + 1}" for j in range(len(part)))
            cur.execute(
                f"SELECT AP_REF, VENDOR_NAME FROM XS.VAZVEND WHERE AP_REF IN ({binds})", part)
            for apv, name in cur:
                apv, nm = to_int(apv), str(name or "").strip()
                if apv is not None and nm:
                    out.setdefault(apv, []).append(nm)
    return out


# --------------------------------------------------------------------------- reglas del negocio
def classify(rows):
    dni, inc, ok = [], [], []
    for r in rows:
        vcb = str(r[I_VCB] or "").strip().upper()
        incon = str(r[I_INC] or "").strip().upper()
        if vcb == "DO NOT INCLUDE":
            dni.append(r)
        if incon == "INCONSISTENT":
            inc.append(r)
        if vcb == "VCB LIST" and incon == "":
            ok.append(r)
    return dni, inc, ok


def load_exceptions():
    apvs, pats = set(), []
    with open(EXCEPTIONS_PATH, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            apv = to_int((row.get("apv") or "").strip())
            pat = (row.get("name_pattern") or "").strip()
            if apv is not None:
                apvs.add(apv)
            if pat:
                pats.append(re.compile(pat, re.IGNORECASE))
    return apvs, pats


def build_list(current, ok_rows, key_mode, expand, scope, exc, conn):
    exc_apvs, exc_pats = exc

    def is_exc(a, n):
        return a in exc_apvs or any(p.search(n or "") for p in exc_pats)

    q_pairs, seen = [], set()
    for r in ok_rows:
        a, n = to_int(r[I_APV]), str(r[I_NAME] or "").strip()
        if a is None:
            continue
        k = (a, norm_name(n))
        if k not in seen:
            seen.add(k)
            q_pairs.append((a, n))
    q_apvs = {a for a, _ in q_pairs}
    q_name = {}
    for a, n in q_pairs:
        q_name.setdefault(a, n)

    if key_mode == "apv":
        cur_apvs = {a for a, _ in current}
        kept = [(a, n) for a, n in current if a in q_apvs]
        removed = [(a, n) for a, n in current if a not in q_apvs]
        cand = [(a, q_name[a]) for a in sorted(q_apvs - cur_apvs)]
    else:
        q_keys = {(a, norm_name(n)) for a, n in q_pairs}
        c_keys = {(a, norm_name(n)) for a, n in current}
        kept = [(a, n) for a, n in current if (a, norm_name(n)) in q_keys]
        removed = [(a, n) for a, n in current if (a, norm_name(n)) not in q_keys]
        cand = [(a, n) for a, n in q_pairs if (a, norm_name(n)) not in c_keys]

    excluded_new, added = [], []
    for a, n in cand:
        (excluded_new if is_exc(a, n) else added).append((a, n))

    excluded_kept = []
    if scope == "all":
        keep2 = []
        for a, n in kept:
            (excluded_kept if is_exc(a, n) else keep2).append((a, n))
        kept = keep2

    no_names, merged = [], 0
    if expand and added:
        apvs = sorted({a for a, _ in added})
        names = fetch_vendor_names(conn, apvs)
        expanded = []
        for a in apvs:
            lst = names.get(a)
            if not lst:
                no_names.append(a)
                expanded.append((a, q_name.get(a, "")))
                continue
            uniq = {}
            for nm in sorted(lst, key=str.upper):
                k = norm_name(nm)
                if k in uniq:
                    merged += 1
                else:
                    uniq[k] = nm
            expanded.extend((a, nm) for nm in uniq.values())
        added = expanded

    final, seen2 = [], set()
    for a, n in kept + added:
        k = (a, n.strip().upper())
        if k not in seen2:
            seen2.add(k)
            final.append((a, n))
    final.sort(key=lambda x: (-x[0], x[1].upper()))   # APV de mayor a menor

    return {"final": final, "removed": removed, "excluded_new": excluded_new,
            "excluded_kept": excluded_kept, "added": added, "no_names": no_names,
            "merged": merged, "q_apvs": q_apvs, "kept": kept}


# --------------------------------------------------------------------------- Excel
def map_sheets(wb):
    out = {}
    for ws in wb.worksheets:
        m = SHEET_RE.match(ws.title)
        base = m.group(1) if m else ws.title
        out[re.sub(r"[^A-Z]", "", base.upper())] = ws
    need = {"VCBLIST", "INCONSISTENT", "DONOTINCLUDE", "QRYRESULTS"}
    miss = need - set(out)
    if miss:
        raise RuntimeError(f"El archivo base no tiene las hojas esperadas: faltan {sorted(miss)}")
    return out


def read_current_list(ws):
    cur = []
    for apv, name in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        a = to_int(apv)
        if a is None:
            if apv not in (None, ""):
                log.warning("APV no numerico en VCB LIST, se ignora: %r", apv)
            continue
        cur.append((a, str(name or "").strip()))
    return cur


def write_rows(ws, rows, ncols, with_filter):
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.filters import AutoFilter
    proto = None
    if ws.max_row >= 2:
        proto = [copy(ws.cell(row=2, column=c)._style) for c in range(1, ncols + 1)]
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for k in [k for k in ws.row_dimensions if k >= 2]:
        del ws.row_dimensions[k]
    ws.auto_filter = AutoFilter()
    for r_i, row in enumerate(rows, start=2):
        for c_i, val in enumerate(row, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=val)
            if proto:
                cell._style = copy(proto[c_i - 1])
    if with_filter and rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}{len(rows) + 1}"


def build_workbook(wb, sheets, rep_date, qry_rows, dni, inc, final, out_path):
    prefix = rep_date.strftime("%m_%d_%Y")
    write_rows(sheets["QRYRESULTS"], qry_rows, len(HEADERS), True)
    write_rows(sheets["DONOTINCLUDE"], dni, len(HEADERS), False)
    write_rows(sheets["INCONSISTENT"], inc, len(HEADERS), False)
    write_rows(sheets["VCBLIST"], final, 2, True)
    for ws in wb.worksheets:
        m = SHEET_RE.match(ws.title)
        if m:
            ws.title = f"{prefix}_{m.group(1)}"
        else:
            log.warning("La hoja '%s' no tenia prefijo de fecha; no se renombra.", ws.title)
    wb.save(out_path)


def verify_output(path, sheets_expected):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        for key, n in sheets_expected.items():
            ws = next(w for w in wb.worksheets if re.sub(r"[^A-Z]", "", SHEET_RE.sub(r"\1", w.title).upper()) == key)
            rows = sum(1 for _ in ws.iter_rows(min_row=2, max_col=1, values_only=True))
            if rows != n:
                raise RuntimeError(f"Verificacion fallida en hoja {ws.title}: {rows} filas, esperadas {n}")
    finally:
        wb.close()


# --------------------------------------------------------------------------- correo
def send_email(cfg, attachment: Path, period: int, fy_yy: str, mode: str):
    import win32com.client
    to = cfg.get("email", "to", fallback="").strip()
    if mode == "send" and (not to or "CHANGE_ME" in to.upper()):
        raise RuntimeError("Configura [email] to en config.ini antes de enviar.")
    body = BODY_PATH.read_text(encoding="utf-8").format(period=f"P{period}", fy=f"FY{fy_yy}")
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = to
    mail.CC = cfg.get("email", "cc", fallback="").strip()
    mail.Subject = cfg.get("email", "subject", fallback="VCB List Report {period} {fy}").format(
        period=f"P{period}", fy=f"FY{fy_yy}")
    mail.Body = body.replace("\r\n", "\n").replace("\n", "\r\n")
    mail.Attachments.Add(str(attachment))
    if mode == "draft":
        mail.Save()
        log.info("Correo guardado como borrador en Outlook.")
        return
    sub = cfg.get("email", "save_sent_in_inbox_subfolder", fallback="").strip()
    if sub:
        try:
            inbox = outlook.GetNamespace("MAPI").GetDefaultFolder(6)
            mail.SaveSentMessageFolder = inbox.Folders[sub]
        except Exception as exc:  # carpeta inexistente: queda en Elementos enviados
            log.warning("No se encontro la subcarpeta '%s' en la bandeja de entrada (%s).", sub, exc)
    mail.Send()
    log.info("Correo enviado a %s", to)


# --------------------------------------------------------------------------- flujo principal
def setup_credentials():
    import getpass
    import keyring
    user = input("Usuario de Oracle: ").strip()
    pwd = getpass.getpass("Contrasena de Oracle (no se muestra): ")
    keyring.set_password(KEYRING_SERVICE, "oracle_user", user)
    keyring.set_password(KEYRING_SERVICE, "oracle_password", pwd)
    print("Credenciales guardadas en el Administrador de credenciales de Windows (solo para tu usuario).")
    conn = oracle_connect(load_config())
    with conn.cursor() as cur:
        cur.execute("SELECT 1 FROM dual")
        cur.fetchone()
    conn.close()
    print("Conexion a Oracle verificada correctamente.")


def run(args) -> int:
    cfg = load_config()
    base = Path(cfg.get("general", "base_folder"))
    if not base.exists():
        raise RuntimeError(f"No se puede acceder a la carpeta base: {base}")
    mode = cfg.get("general", "mode", fallback="instructivo").strip().lower()
    key_mode, expand = ("apv", True) if mode == "instructivo" else ("apv_name", False)
    scope = cfg.get("general", "exceptions_scope", fallback="new_only").strip().lower()
    max_change = cfg.getfloat("general", "max_change_pct", fallback=10.0)
    email_mode = (args.email or cfg.get("email", "mode", fallback="draft")).strip().lower()

    today = args.date or date.today()
    fy, period, _ = fiscal_info(today)
    yy = f"{fy % 100:02d}"
    tag = f"P{period} FY{yy}"
    out_name = f"{FILE_PREFIX} {today:%m-%d-%Y} - {tag}.xlsx"
    log.info("Fecha %s -> %s | modo=%s | correo=%s", today, tag, mode, email_mode)

    target = find_fy_folder(base, fy)
    if target is not None and not args.force:
        done = [f for f in target.glob("*.xlsx") if f"- {tag}" in f.name and not f.name.startswith("~$")]
        if done:
            log.info("Ya existe el reporte de %s (%s). Nada que hacer.", tag, done[0].name)
            return 0
    if target is None:
        latest = max((p for p in base.iterdir() if p.is_dir()), key=lambda p: folder_year(p.name), default=None)
        target = base / (derive_folder_name(latest.name, fy) if latest else f"FY{yy}")
        log.info("La carpeta del ano fiscal no existe; se creara: %s", target)

    template = pick_template(base, target, tag)
    if template is None:
        raise RuntimeError("No se encontro un reporte anterior para usar como base.")
    log.info("Archivo base: %s", template)

    import openpyxl
    conn = oracle_connect(cfg)
    try:
        qry_rows = run_main_query(conn)
        if not qry_rows:
            raise RuntimeError("La consulta VCBList no devolvio filas; se aborta.")
        dni, inc, ok = classify(qry_rows)
        if not ok:
            raise RuntimeError("Ninguna fila califica como VCB LIST sin inconsistencia; se aborta.")

        wb = openpyxl.load_workbook(template)
        sheets = map_sheets(wb)
        current = read_current_list(sheets["VCBLIST"])
        res = build_list(current, ok, key_mode, expand, scope, load_exceptions(), conn)
    finally:
        conn.close()

    final = res["final"]
    prev_apvs = {a for a, _ in current}
    changed = len(res["removed"]) + len({a for a, _ in res["added"]})
    change_pct = 100.0 * changed / max(1, len(prev_apvs))
    warnings = []
    if change_pct > max_change:
        warnings.append(f"Cambio de {change_pct:.1f}% vs la lista anterior (limite {max_change:.0f}%): revisar antes de enviar.")

    with tempfile.TemporaryDirectory() as tmp:
        tmp_file = Path(tmp) / out_name
        build_workbook(wb, sheets, today, qry_rows, dni, inc, final, tmp_file)
        verify_output(tmp_file, {"QRYRESULTS": len(qry_rows), "DONOTINCLUDE": len(dni),
                                 "INCONSISTENT": len(inc), "VCBLIST": len(final)})
        dest_dir = PREVIEW_DIR if args.dry_run else target
        dest_dir.mkdir(parents=True, exist_ok=True)
        dest = dest_dir / out_name
        shutil.copy2(tmp_file, dest)
    log.info("Archivo generado: %s", dest)

    summary = [
        f"VCB List Report {tag} - {today:%Y-%m-%d}",
        f"Archivo: {dest}",
        f"Base: {template.name}",
        f"Filas consulta: {len(qry_rows)} | DO NOT INCLUDE: {len(dni)} | INCONSISTENT: {len(inc)} | Califican (filas): {len(ok)}",
        f"Lista anterior: {len(current)} filas / {len(prev_apvs)} APV",
        f"APV eliminados (ya no califican): {len(res['removed'])}",
        f"APV nuevos omitidos por excepcion: {len(res['excluded_new'])}",
        f"Filas agregadas: {len(res['added'])} | nombres fusionados por duplicado: {res['merged']}",
        f"Lista final: {len(final)} filas / {len({a for a, _ in final})} APV",
    ]
    if res["excluded_kept"]:
        summary.append(f"Excepciones aplicadas tambien a la lista existente: {res['excluded_kept']}")
    if res["no_names"]:
        summary.append(f"APV sin nombre en XS.VAZVEND (se uso el nombre de la consulta): {res['no_names']}")
    for label, key in (("Eliminados", "removed"), ("Omitidos por excepcion", "excluded_new"), ("Agregados", "added")):
        if res[key]:
            summary.append(f"{label}: " + "; ".join(f"{a} {n}" for a, n in res[key][:50]))
    summary += [f"ADVERTENCIA: {w}" for w in warnings]
    text = "\n".join(summary)
    log.info("\n%s", text)
    (LOG_DIR / f"summary_{today:%Y%m%d}.txt").write_text(text, encoding="utf-8")

    if args.dry_run or email_mode == "none":
        return 2 if warnings else 0
    if warnings and email_mode == "send":
        log.warning("Se fuerza el correo a BORRADOR por las advertencias.")
        email_mode = "draft"
    send_email(cfg, dest, period, yy, email_mode)
    return 2 if warnings else 0


def main() -> int:
    ap = argparse.ArgumentParser(description="VCB List Report")
    ap.add_argument("--setup", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--email", choices=["draft", "send", "none"])
    ap.add_argument("--date", type=lambda s: datetime.strptime(s, "%Y-%m-%d").date())
    args = ap.parse_args()
    setup_logging()
    try:
        if args.setup:
            setup_credentials()
            return 0
        return run(args)
    except Exception:
        log.exception("Error en la ejecucion")
        return 1


if __name__ == "__main__":
    sys.exit(main())
