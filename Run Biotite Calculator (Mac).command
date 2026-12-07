#!/bin/bash
# Double-click to run on macOS. The first time, macOS may ask you to allow it:
# right-click the file > Open > Open.
cd "$(dirname "$0")" || exit 1
PY="$(command -v python3)"
if [ -z "$PY" ]; then
  echo "Python 3 was not found. Install it from https://www.python.org/downloads/ and try again."
  read -r -p "Press Return to close." _
  exit 1
fi
if ! "$PY" -c "import openpyxl" 2>/dev/null; then
  echo "Installing the openpyxl package (one time only)..."
  "$PY" -m pip install --user -r requirements.txt
fi
"$PY" biotite_calc.py "$@"
status=$?
if [ $status -ne 0 ]; then read -r -p "Something went wrong (see above). Press Return to close." _; fi
exit $status
