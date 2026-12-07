"""Copy all Acumatica Generic Inquiries that are published to OData into SQLite.

Usage:
    python sync.py --list                 # show the inquiries that your login can read
    python sync.py                        # copy all inquiries
    python sync.py "AR-Customers" GL-TBs  # copy only these inquiries
    python sync.py --force GL-TBs         # replace the data even if the row count drops a lot
"""
import os
import re
import sys
import json
import sqlite3
import time
import datetime as dt
import xml.etree.ElementTree as ET
from urllib.parse import quote

import requests
from dotenv import load_dotenv

load_dotenv()

def env(name, default=""):
    """Read ODATA_<name>; the old ACUMATICA_<name> still works as a fallback."""
    return os.getenv(f"ODATA_{name}", os.getenv(f"ACUMATICA_{name}", default))


BASE = env("URL").rstrip("/")
TENANT = env("TENANT").strip()
USER = env("USER")
PASSWORD = env("PASSWORD")
PAGE_SIZE = int(os.getenv("PAGE_SIZE", "500"))
DB_PATH = os.getenv("DB_PATH", "data/supreme.db")
SKIP = {s.strip() for s in os.getenv("SKIP_INQUIRIES", "").split(",") if s.strip()}
RETRIES = int(os.getenv("RETRIES", "3"))            # extra tries after a timeout or network error
MIN_KEEP_RATIO = float(os.getenv("MIN_KEEP_RATIO", "0.5"))  # keep old data if new rows < 50% of last time

ODATA_ROOT = f"{BASE}/odata/{quote(TENANT)}" if TENANT else f"{BASE}/odata"


def session() -> requests.Session:
    s = requests.Session()
    s.auth = (USER, PASSWORD)
    return s


def check(r: requests.Response):
    if r.status_code == 401:
        sys.exit("401 Unauthorized: check ODATA_USER, ODATA_PASSWORD and ODATA_TENANT in .env.")
    r.raise_for_status()


class RowDropError(Exception):
    """The new copy has far fewer rows than the last good copy."""


def get(s, url, **kw):
    """GET with retries after timeouts, network errors and 5xx server errors (not after 401/403/404)."""
    for attempt in range(RETRIES + 1):
        try:
            r = s.get(url, **kw)
            if r.status_code >= 500 and attempt < RETRIES:
                raise requests.HTTPError(f"{r.status_code} Server Error", response=r)
            return r
        except (requests.Timeout, requests.ConnectionError, requests.HTTPError,
                requests.exceptions.ChunkedEncodingError) as e:
            if attempt == RETRIES:
                raise
            wait = 10 * (attempt + 1)
            print(f"\n    retry {attempt + 1}/{RETRIES} in {wait}s ({type(e).__name__}) ... ", end="", flush=True)
            time.sleep(wait)


def list_inquiries(s) -> list[str]:
    """Read the OData service document. It lists every published inquiry."""
    r = get(s, ODATA_ROOT, timeout=60)
    check(r)
    ns = {"app": "http://www.w3.org/2007/app", "atom": "http://www.w3.org/2005/Atom"}
    root = ET.fromstring(r.content)
    return [c.find("atom:title", ns).text for c in root.iterfind(".//app:collection", ns)]


def fetch_rows(s, name: str):
    """Return all rows of one inquiry, one page at a time.

    Stops only at an EMPTY page (or when there is no next-page link), because Acumatica can send fewer
    rows per page than asked for. A short page is not a sign of the last page.
    """
    url = f"{ODATA_ROOT}/{quote(name)}"
    out, skip, first_keys = [], 0, set()
    next_url = None
    while True:
        if next_url:
            r = get(s, next_url, timeout=300)
        else:
            r = get(s, url, params={"$format": "json", "$top": PAGE_SIZE, "$skip": skip}, timeout=300)
        check(r)
        data = r.json()
        rows = data.get("value", [])
        if not rows:
            return out
        key = json.dumps(rows[0], sort_keys=True, default=str)
        if key in first_keys:  # the server ignored $skip and sent the same page again
            raise ValueError(f"paging error: page at row {skip} repeats an earlier page")
        first_keys.add(key)
        out.extend(rows)
        next_url = data.get("odata.nextLink") or data.get("@odata.nextLink")
        if next_url and not next_url.startswith("http"):
            next_url = f"{ODATA_ROOT}/{next_url}"
        skip += len(rows)


def table_name(name: str) -> str:
    """'AP-Bills and Adjustments' -> 'ap_bills_and_adjustments'"""
    return re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")


def clean(v):
    if isinstance(v, (dict, list)):
        return json.dumps(v, ensure_ascii=False)
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, str):
        if re.fullmatch(r"-?\d+\.\d+", v):  # OData v3 sends decimals as text, e.g. "12.5000"
            return float(v)
        m = re.fullmatch(r"/Date\((-?\d+)[+-]?\d*\)/", v)  # OData v3 date format
        if m:
            return dt.datetime.fromtimestamp(int(m.group(1)) / 1000, dt.timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    return v


def last_good_rows(con, table):
    r = con.execute("SELECT rows FROM _sync_log WHERE table_name=? AND rows IS NOT NULL", (table,)).fetchone()
    return r[0] if r else None


def save(con, name: str, rows: list, force=False):
    """Replace the table with the new rows, in one transaction.

    If the new copy has far fewer rows than the last good copy, keep the old data (unless force=True).
    """
    table = table_name(name)
    before = last_good_rows(con, table)
    if not force and before and before >= 100 and len(rows) < before * MIN_KEEP_RATIO:
        raise RowDropError(f"only {len(rows):,} rows now, {before:,} last time - old data kept "
                           f"(check, then run with --force to accept)")
    rows = [{k: clean(v) for k, v in row.items() if not k.startswith(("odata.", "@odata", "__"))} for row in rows]
    cols = list(dict.fromkeys(c for row in rows for c in row))
    q = lambda c: '"' + c.replace('"', '""') + '"'
    with con:
        if cols:
            con.execute(f"DROP TABLE IF EXISTS {q(table + '__new')}")
            con.execute(f"CREATE TABLE {q(table + '__new')} ({', '.join(q(c) for c in cols)})")
            con.executemany(
                f"INSERT INTO {q(table + '__new')} VALUES ({', '.join('?' for _ in cols)})",
                [[row.get(c) for c in cols] for row in rows],
            )
            con.execute(f"DROP TABLE IF EXISTS {q(table)}")
            con.execute(f"ALTER TABLE {q(table + '__new')} RENAME TO {q(table)}")
        con.execute(
            "INSERT OR REPLACE INTO _sync_log VALUES (?, ?, ?, ?, NULL)",
            (table, name, len(rows), dt.datetime.now().isoformat(timespec="seconds")),
        )
    return table, len(rows), len(cols)


def main():
    if not (BASE and USER and PASSWORD):
        sys.exit("Copy .env.example to .env and fill in ODATA_URL, ODATA_USER and ODATA_PASSWORD.")
    s = session()
    names = list_inquiries(s)

    if "--list" in sys.argv:
        for n in names:
            print(f"{n:45} -> {table_name(n)}{'   (skipped)' if n in SKIP else ''}")
        print(f"\n{len(names)} inquiries")
        return

    force = "--force" in sys.argv
    wanted = [a for a in sys.argv[1:] if not a.startswith("--")]
    if wanted:
        missing = [w for w in wanted if w not in names]
        if missing:
            sys.exit(f"Not found: {missing}. Run: python sync.py --list")
        names = wanted
    else:
        names = [n for n in names if n not in SKIP]

    os.makedirs(os.path.dirname(DB_PATH) or ".", exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.execute("""CREATE TABLE IF NOT EXISTS _sync_log(
        table_name TEXT PRIMARY KEY, inquiry TEXT, rows INTEGER, synced_at TEXT, error TEXT)""")

    failed = 0
    for i, name in enumerate(names, 1):
        print(f"[{i}/{len(names)}] {name} ... ", end="", flush=True)
        try:
            table, n_rows, n_cols = save(con, name, fetch_rows(s, name), force=force)
            print(f"{n_rows} rows, {n_cols} columns -> {table}")
        except RowDropError as e:
            failed += 1
            print(f"WARNING: {e}")
            with con:
                con.execute("UPDATE _sync_log SET error=? WHERE table_name=?", (f"WARNING: {e}"[:500], table_name(name)))
        except (requests.RequestException, ValueError) as e:
            failed += 1
            print(f"FAILED: {e}")
            with con:
                con.execute(
                    "INSERT INTO _sync_log(table_name, inquiry, synced_at, error) VALUES (?, ?, ?, ?) "
                    "ON CONFLICT(table_name) DO UPDATE SET synced_at=excluded.synced_at, error=excluded.error",
                    (table_name(name), name, dt.datetime.now().isoformat(timespec="seconds"), str(e)[:500]),
                )
    con.close()
    print(f"\nDone. {len(names) - failed} copied, {failed} failed. Database: {DB_PATH}")


if __name__ == "__main__":
    main()
