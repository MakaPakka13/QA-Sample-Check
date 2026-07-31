#!/usr/bin/env python3
"""Fast populate stress_scans_fast.xlsx using openpyxl directly (no per-row saves).
Usage: python tools/fast_populate.py [count] [db_path]
Defaults: count=10000, db_path=./stress_scans_fast.xlsx
This produces a workbook compatible with the app's expected columns.
"""
import sys
import os
import random
import string
from datetime import datetime
from openpyxl import Workbook


def random_scan_code():
    c0 = random.choice(string.ascii_uppercase)
    polarity = random.choice(["A","C"]) 
    digits = ''.join(random.choices(string.digits, k=5))
    mid = random.choice(string.ascii_uppercase)
    process = random.choice(["C","R","X"]) 
    last = random.choice(string.digits)
    return f"{c0}{polarity}{digits}{mid}{process}{last}"


def main():
    count = int(sys.argv[1]) if len(sys.argv) >= 2 else 10000
    db_path = sys.argv[2] if len(sys.argv) >= 3 else os.path.join(os.getcwd(), "stress_scans_fast.xlsx")
    print(f"Creating {count} rows in {db_path}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Scans"
    headers = ["ID","DateTime","ScanCode","Polarity","Process","LargeLot","Occurrence"]
    ws.append(headers)

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for i in range(1, count + 1):
        code = random_scan_code()
        polarity = "Anoda" if code[1] == "A" else "Katoda"
        process = {"C":"Coating","R":"Roll Press"}.get(code[8], "Slitting") if len(code) > 8 else "Slitting"
        large_lot = code[:7]
        occurrence = 1
        ws.append([i, now, code, polarity, process, large_lot, occurrence])
        if i % 1000 == 0:
            print(f"Wrote {i} / {count}")

    wb.save(db_path)
    print("Saved workbook.")

if __name__ == '__main__':
    main()
