#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Batch SQLite → Excel Converter (no parameters)
- Scans ./input_base for *.db / *.sqlite / *.sqlite3
- Writes Excel workbooks to ./output_base with the same base name + .xlsx
- One sheet per table, plus SUMMARY sheet
- No command-line args needed; just double-click or run this script.
"""
import os, sys, re, sqlite3, traceback, glob, datetime, subprocess
from contextlib import closing

# --- Try to ensure dependencies are available ---
NEEDED = ("pandas", "openpyxl")
def ensure_dependencies():
    missing = []
    for mod in NEEDED:
        try:
            __import__(mod)
        except Exception:
            missing.append(mod)
    if missing:
        print(f"[INFO] Missing dependencies: {', '.join(missing)}. Attempting to install...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])
            print("[OK] Dependencies installed.")
        except Exception as e:
            print("[ERROR] Failed to auto-install dependencies. Please run:")
            print(f"    {sys.executable} -m pip install " + " ".join(missing))
            sys.exit(1)

ensure_dependencies()

import pandas as pd
from openpyxl.utils.dataframe import dataframe_to_rows

INVALID_SHEET_CHARS = r'[:\\/?*\[\]]'

def sanitize_sheet_name(name: str, existing: set) -> str:
    clean = re.sub(INVALID_SHEET_CHARS, "_", str(name))
    clean = clean[:31] if len(clean) > 31 else clean
    base = clean if clean.strip() else "Sheet"
    i = 1
    candidate = base
    while candidate in existing or not candidate.strip():
        suffix = f"_{i}"
        candidate = (base[: (31 - len(suffix))] + suffix) if len(base) + len(suffix) > 31 else base + suffix
        i += 1
    return candidate

def list_tables(conn: sqlite3.Connection) -> list:
    cur = conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name;")
    tables = [r[0] for r in cur.fetchall()]
    if not tables:
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name;")
        tables = [r[0] for r in cur.fetchall()]
    return tables

def count_rows(conn: sqlite3.Connection, table: str):
    try:
        return pd.read_sql(f"SELECT COUNT(*) AS cnt FROM '{table}'", conn).iloc[0, 0]
    except Exception:
        try:
            return pd.read_sql(f'SELECT COUNT(*) AS cnt FROM "{table}"', conn).iloc[0, 0]
        except Exception:
            return None

def autosize_worksheet(ws, sample_rows: int = 200, max_width: int = 60):
    from openpyxl.utils import get_column_letter
    widths = {}
    idx = 0
    for row in ws.iter_rows(values_only=True):
        idx += 1
        for c, val in enumerate(row, start=1):
            txt = "" if val is None else str(val)
            w = len(txt)
            if w > widths.get(c, 0):
                widths[c] = w
        if idx >= sample_rows:
            break
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = min(max_width, w + 2)

def export_table_to_excel(conn: sqlite3.Connection, table: str, writer: pd.ExcelWriter, chunk_size: int = 50000):
    used = getattr(writer, "_used_sheet_names", set())
    sheet = sanitize_sheet_name(table, used)
    used.add(sheet)
    writer._used_sheet_names = used

    total = 0
    first = True
    try:
        for chunk in pd.read_sql_query(f'SELECT * FROM "{table}"', conn, chunksize=chunk_size):
            if first:
                chunk.to_excel(writer, sheet_name=sheet, index=False)
                first = False
            else:
                ws = writer.sheets[sheet]
                for row in dataframe_to_rows(chunk, index=False, header=False):
                    ws.append(row)
            total += len(chunk)
        ws = writer.sheets[sheet]
        autosize_worksheet(ws)
    except Exception:
        # fallback
        df = pd.read_sql_query(f"SELECT * FROM '{table}'", conn)
        df.to_excel(writer, sheet_name=sheet, index=False)
        ws = writer.sheets[sheet]
        autosize_worksheet(ws)
        total = len(df)
    return sheet, total

def convert_db_to_excel(db_path: str, out_xlsx: str) -> dict:
    summary = []
    with closing(sqlite3.connect(db_path)) as conn:
        tables = list_tables(conn)
        if not tables:
            # still write an empty workbook with SUMMARY
            with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
                s_df = pd.DataFrame([{"table": "(none)", "rows": 0}])
                s_df.to_excel(writer, sheet_name="SUMMARY", index=False)
                autosize_worksheet(writer.sheets["SUMMARY"])
            return {"db": db_path, "tables": 0, "rows": 0, "note": "no tables"}

        rows_total = 0
        with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
            writer._used_sheet_names = set()
            for t in tables:
                print(f"    - {t}")
                _, cnt_est = export_table_to_excel(conn, t, writer)
                rcount = count_rows(conn, t)
                summary.append({"table": t, "rows": rcount if rcount is not None else cnt_est})
                rows_total += (rcount if rcount is not None else cnt_est)

            if summary:
                sum_df = pd.DataFrame(sorted(summary, key=lambda r: r["table"]))
                sum_df.to_excel(writer, sheet_name="SUMMARY", index=False)
                autosize_worksheet(writer.sheets["SUMMARY"])

    return {"db": db_path, "tables": len(summary), "rows": rows_total}

def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    in_dir = os.path.join(base_dir, "input_base")
    out_dir = os.path.join(base_dir, "output_base")
    os.makedirs(in_dir, exist_ok=True)
    os.makedirs(out_dir, exist_ok=True)

    print("[INFO] Looking for databases in:", in_dir)
    patterns = ("*.db", "*.sqlite", "*.sqlite3")
    files = []
    for pat in patterns:
        files.extend(glob.glob(os.path.join(in_dir, pat)))
    files = sorted(set(files))

    if not files:
        print("[WARN] No .db files found in input_base.")
        print("      Put your SQLite files into the 'input_base' folder next to this script and run again.")
        return 0

    print(f"[INFO] Found {len(files)} file(s).")
    ok, fail = 0, 0
    log_lines = []
    start_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"[INFO] Start: {start_ts}")

    for db in files:
        try:
            base = os.path.splitext(os.path.basename(db))[0]
            out_xlsx = os.path.join(out_dir, f"{base}.xlsx")
            print(f"[INFO] Converting: {os.path.basename(db)} → {os.path.basename(out_xlsx)}")
            stats = convert_db_to_excel(db, out_xlsx)
            ok += 1
            line = f"OK  | {os.path.basename(db)} | tables={stats.get('tables', 0)} rows≈{stats.get('rows', 0)}"
            print("   ", line)
            log_lines.append(line)
        except Exception as e:
            fail += 1
            err = f"ERR | {os.path.basename(db)} | {e}"
            print("   ", err)
            log_lines.append(err)
            traceback.print_exc()

    end_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    summary = f"[INFO] Done: {ok} OK, {fail} failed. Output folder: {out_dir}"
    print(summary)
    # write log
    try:
        with open(os.path.join(out_dir, "last_run.log"), "w", encoding="utf-8") as f:
            f.write(f"Started: {start_ts}\nFinished: {end_ts}\n")
            for ln in log_lines:
                f.write(ln + "\n")
            f.write(summary + "\n")
    except Exception:
        pass

if __name__ == "__main__":
    try:
        main()
        # Pause if launched by double-click on Windows (no args)
        if getattr(sys, "frozen", False) or (len(sys.argv) == 1 and os.name == "nt"):
            try:
                input("\nГотово. Нажмите Enter, чтобы закрыть окно...")
            except Exception:
                pass
    except KeyboardInterrupt:
        print("\n[INFO] Interrupted by user.")
