"""VCB-only Oracle credentials: password stored in OS keyring, DSN in local config."""
import argparse
import getpass
import json
import os
from pathlib import Path

SERVICE = "VCBListReport.Oracle.v1"
CONFIG = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "VCBListReport" / "oracle.json"

def read_config():
    if not CONFIG.is_file():
        raise RuntimeError("Oracle not configured. Run: python vcb_oracle_config.py setup")
    data = json.loads(CONFIG.read_text(encoding="utf-8"))
    if not data.get("user") or not data.get("dsn"):
        raise RuntimeError("Oracle configuration missing user or DSN")
    return data

def credentials():
    import keyring
    data = read_config()
    password = keyring.get_password(SERVICE, data["user"])
    if not password:
        raise RuntimeError("Oracle password missing in Windows Credential Manager; run setup")
    return data["user"], password, data["dsn"]

def connect():
    import oracledb
    user, password, dsn = credentials()
    return oracledb.connect(user=user, password=password, dsn=dsn)

def setup():
    import keyring
    user = input("Oracle user: ").strip()
    dsn = input("Oracle DSN (host:port/service): ").strip()
    if not user or not dsn or any(c.isspace() for c in dsn):
        raise ValueError("User and valid DSN are required")
    password = getpass.getpass("Oracle password (hidden): ")
    if not password:
        raise ValueError("Password cannot be empty")
    # Save password first. Config file contains no secrets.
    keyring.set_password(SERVICE, user, password)
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    CONFIG.write_text(json.dumps({"user": user, "dsn": dsn}, indent=2), encoding="utf-8")
    print("Oracle credentials saved for this Windows user. Password not written to JSON.")

def check():
    with connect() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT 1 FROM dual")
            if cur.fetchone()[0] != 1:
                raise RuntimeError("Oracle connectivity check returned unexpected result")
    print("ORACLE CONNECTION PASSED")

def main():
    p = argparse.ArgumentParser(description="VCB Oracle user setup")
    p.add_argument("action", choices=["setup", "check", "status"])
    args = p.parse_args()
    if args.action == "setup": setup()
    elif args.action == "check": check()
    else:
        data = read_config()
        import keyring
        print("User:", data["user"], "DSN:", data["dsn"])
        print("Password stored:", bool(keyring.get_password(SERVICE, data["user"])))

if __name__ == "__main__":
    try: main()
    except Exception as exc:
        print("ORACLE CONFIG STOPPED:", exc)
        raise SystemExit(1)
