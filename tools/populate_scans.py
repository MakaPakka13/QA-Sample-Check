#!/usr/bin/env python3
"""Populate a ScanRepository XLSX with random scan codes for stress testing.
Usage: python tools\populate_scans.py [count] [db_path]
Defaults: count=10000, db_path=./stress_scans.xlsx

This script uses the same `ScanRepository.add_scan()` API as the app so behaviour
matches real usage. It writes to a separate test file by default to avoid
modifying your application database.
"""
import sys
import os
import random
import string
import time
from pathlib import Path

from qa_scanner.storage import ScanRepository


def random_scan_code():
    # Build a 10-char code matching parse expectations:
    # [0] any letter, [1] polarity A/C, [2-6] digits (5), [7] letter, [8] process marker (C/R/other), [9] digit
    c0 = random.choice(string.ascii_uppercase)
    polarity = random.choice(["A", "C"])  # Anoda/Katoda
    digits = ''.join(random.choices(string.digits, k=5))
    mid = random.choice(string.ascii_uppercase)
    process = random.choice(["C", "R", "X"])  # C=Coating, R=Roll Press, X->Slitting
    last = random.choice(string.digits)
    return f"{c0}{polarity}{digits}{mid}{process}{last}"


def main():
    count = int(sys.argv[1]) if len(sys.argv) >= 2 else 10000
    db_path = sys.argv[2] if len(sys.argv) >= 3 else os.path.join(os.getcwd(), "stress_scans.xlsx")

    print(f"Populating {count} scans into: {db_path}")
    repo = ScanRepository(db_path)

    start = time.perf_counter()
    last_print = 0
    for i in range(1, count + 1):
        code = random_scan_code()
        try:
            repo.add_scan(code)
        except Exception as e:
            print(f"Error inserting {code} at #{i}: {e}")
            break
        if i - last_print >= 1000:
            elapsed = time.perf_counter() - start
            print(f"Inserted {i}/{count} (elapsed {elapsed:.1f}s)")
            last_print = i

    total = time.perf_counter() - start
    print(f"Done. Inserted up to {i} records in {total:.1f}s")

    # Quick verification: count rows in workbook
    try:
        from openpyxl import load_workbook
        wb = load_workbook(db_path, read_only=True)
        ws = wb.active
        rows = sum(1 for _ in ws.iter_rows(min_row=2, values_only=True))
        wb.close()
        print(f"Workbook row count (excluding header): {rows}")
    except Exception as e:
        print(f"Could not read back workbook: {e}")


if __name__ == '__main__':
    main()
