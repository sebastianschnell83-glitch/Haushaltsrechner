# Haushaltsrechner 2025 – Mac App

## Installation
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Start (lokal)
```bash
python app.py
```

Lege `Haushaltsrechner_2025_Uebersicht_Neu.xlsx` in denselben Ordner, oder wähle sie beim Start aus.

## Build als .app (PyInstaller)
```bash
pyinstaller --noconfirm --windowed --name "Haushaltsrechner 2025" --add-data "Haushaltsrechner_2025_Uebersicht_Neu.xlsx:." app.py
```

Die App liegt anschließend in `dist/Haushaltsrechner 2025.app`.
