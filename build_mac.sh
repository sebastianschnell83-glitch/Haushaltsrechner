#!/usr/bin/env bash
set -euo pipefail
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
pyinstaller --noconfirm --windowed --name "Haushaltsrechner 2025" --add-data "Haushaltsrechner_2025_Uebersicht_Neu.xlsx:." app.py
echo "Fertig: dist/Haushaltsrechner 2025.app"
