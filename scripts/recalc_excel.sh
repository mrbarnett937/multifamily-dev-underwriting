#!/usr/bin/env bash
# Open a workbook in Microsoft Excel (macOS), force a full recalculation, save, close.
# After this, openpyxl can read Excel's own computed values (data_only=True),
# which is what tests/test_excel_matches_python.py compares against the Python engine.
set -euo pipefail
f="$(cd "$(dirname "$1")" && pwd)/$(basename "$1")"
osascript <<EOF
tell application "Microsoft Excel"
    set wb to open workbook workbook file name (POSIX file "$f" as text)
    calculate full
    save wb
    close wb saving no
end tell
EOF
echo "recalculated: $f"
