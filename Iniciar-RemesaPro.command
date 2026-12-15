#!/bin/sh
set -eu
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then
    python3 -m venv .venv
fi
.venv/bin/python -c 'import tkinter'
if ! .venv/bin/python -c 'import pandas, openpyxl, pypdf' 2>/dev/null; then
    echo "Preparando las dependencias de RemesaPro en esta carpeta. Se requiere Internet."
    .venv/bin/python -m pip install --disable-pip-version-check -r requirements.txt
fi
exec .venv/bin/python process_remesa.py
