import sys
import os

# Ensure project root is on sys.path so `qa_scanner` package can be imported
sys.path.insert(0, os.getcwd())

from tools.populate_scans import main

if __name__ == '__main__':
    # forward args to main
    main()
