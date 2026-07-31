#!/usr/bin/env python3
import sys
import os
import shutil
import time

if len(sys.argv) < 2:
    print("Usage: python tools/replace_db.py <source_xlsx>")
    raise SystemExit(1)

src = sys.argv[1]
if not os.path.exists(src):
    print(f"Source file not found: {src}")
    raise SystemExit(2)

docs_dir = os.path.join(os.path.expanduser('~'), 'Documents', 'QA Sample Check')
os.makedirs(docs_dir, exist_ok=True)

dst = os.path.join(docs_dir, 'scans.xlsx')

# Backup existing
if os.path.exists(dst):
    bak = dst + '.backup.' + time.strftime('%Y%m%d%H%M%S')
    shutil.copy2(dst, bak)
    print('Backed up existing DB to:', bak)
else:
    print('No existing DB found, skipping backup.')

# Copy new file
shutil.copy2(src, dst)
print('Copied', src, '->', dst)

# Print final size
print('New DB size (bytes):', os.path.getsize(dst))
