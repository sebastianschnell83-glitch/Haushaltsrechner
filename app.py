#!/usr/bin/env python3
import sys
import os
from dataclasses import dataclass
from typing import Dict, Tuple
import pandas as pd
import numpy as np

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QTabWidget, QFileDialog, QMessageBox, QTableWidget, QTableWidgetItem,
    QHeaderView
)

# ----------------------------
# Konfiguration
# ----------------------------
MONTHS = [
    "Januar", "Februar", "März", "April", "Mai", "Juni",
    "Juli", "August", "September", "Oktober", "November", "Dezember"
]
FIX_SHEETS = ["Fixkosten A", "Fixkosten B"]

FIX_COLUMNS = ["Kategorie", "Beschreibung", "Einnahme (€)", "Ausgabe (€)", "Konto"]
MONTH_COLUMNS = [
    "Datum",
    "Kategorie A", "Beschreibung A", "Einnahme A (€)", "Ausgabe A (€)", "Konto A",
    "Kategorie B", "Beschreibung B", "Einnahme B (€)", "Ausgabe B (€)", "Konto B"
]

# ----------------------------
# Hilfsfunktionen für DataFrame <-> TableWidget
# ----------------------------
def df_to_table(table: QTableWidget, df: pd.DataFrame):
    table.clear()
    table.setRowCount(len(df))
    table.setColumnCount(len(df.columns))
    table.setHorizontalHeaderLabels([str(c) for c in df.columns])
    for r in range(len(df)):
        for c in range(len(df.columns)):
            val = df.iat[r, c]
            item = QTableWidgetItem("" if pd.isna(val) else str(val))
            if isinstance(val, (int, float)) and not pd.isna(val):
                item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            table.setItem(r, c, item)
    table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)

def table_to_df(table: QTableWidget) -> pd.DataFrame:
    cols = [table.horizontalHeaderItem(c).text() for c in range(table.columnCount())]
    rows = []
    for r in range(table.rowCount()):
        row = []
        empty_row = True
        for c in range(table.columnCount()):
            item = table.item(r, c)
            text = item.text().strip() if item else ""
            if text != "":
                empty_row = False
            row.append(text)
        if not empty_row:
            rows.append(row)
    df = pd.DataFrame(rows, columns=cols)

    # Numerische Felder sauber parsen
    def parse_num(x):
        if isinstance(x, (int, float)):
            return x
        s = str(x).strip().replace(" ", "").replace("€", "").replace(".", "").replace(",", ".")
        try:
            return float(s)
        except Exception:
            return np.nan

    # Typisierung nach bekannten Spalten
    for col in df.columns:
        if "(€)" in col or col.lower().startswith("summe"):
            df[col] = df[col].apply(parse_num)
        elif col.lower().startswith("datum") or col.lower() == "datum":
            try:
                df[col] = pd.to_datetime(df[col], errors="coerce").dt.date
            except Exception:
                pass
    return df

# ----------------------------
# Daten-Layer
# ----------------------------
@dataclass
class Workbook:
    path: str
    sheets: Dict[str, pd.DataFrame]

    @classmethod
    def load(cls, path: str) -> "Workbook":
        xls = pd.ExcelFile(path)
        sheets = {}
        for name in xls.sheet_names:
            try:
                df = pd.read_excel(path, sheet_name=name)
            except Exception:
                df = pd.DataFrame()
            sheets[name] = df
        return cls(path=path, sheets=sheets)

    def save_sheet(self, name: str, df: pd.DataFrame):
        self.sheets[name] = df.copy()

    def write_back(self):
        # Schreibe neue Datei mit gemanagten + unveränderten Blättern
        from openpyxl import load_workbook, Workbook as XLWB
        old_wb = load_workbook(self.path)
        new_wb = XLWB()
        # Entferne Standardblatt
        std = new_wb.active
        new_wb.remove(std)

        def add_df_sheet(wb, title, df):
            ws = wb.create_sheet(title)
            for j, col in enumerate(df.columns, start=1):
                ws.cell(row=1, column=j, value=str(col))
            for i, row in enumerate(df.itertuples(index=False), start=2):
                for j, val in enumerate(row, start=1):
                    if isinstance(val, float) and np.isnan(val):
                        v = None
                    else:
                        v = val
                    ws.cell(row=i, column=j, value=v)

        # Gemanagte Blätter
        for fs in FIX_SHEETS:
            df = self.sheets.get(fs, pd.DataFrame(columns=FIX_COLUMNS))
            df = df.reindex(columns=FIX_COLUMNS, fill_value=np.nan)
            add_df_sheet(new_wb, fs, df)
        for m in MONTHS:
            df = self.sheets.get(m, pd.DataFrame(columns=MONTH_COLUMNS))
            df = df.reindex(columns=MONTH_COLUMNS, fill_value=np.nan)
            add_df_sheet(new_wb, m, df)

        # Unmanaged übernehmen (z. B. "Übersicht")
        managed = set(FIX_SHEETS + MONTHS)
        for name in old_wb.sheetnames:
            if name in managed:
                continue
            ws_old = old_wb[name]
            ws_new = new_wb.create_sheet(name)
            for row in ws_old.iter_rows(values_only=False):
                ws_new.append([cell.value for cell in row])

        new_wb.save(self.path)

# ----------------------------
# Berechnungen
# ----------------------------
def compute_fix_sums(wb: Workbook) -> Tuple[float, float]:
    inc = 0.0
    exp = 0.0
    for fs in ["Fixkosten A", "Fixkosten B"]:
        df = wb.sheets.get(fs, pd.DataFrame(columns=FIX_COLUMNS)).reindex(columns=FIX_COLUMNS)
        inc += pd.to_numeric(df.get("Einnahme (€)", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()
        exp += pd.to_numeric(df.get("Ausgabe (€)", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()
    return inc, exp

def compute_monthly_sums(wb: Workbook) -> pd.DataFrame:
    rows = []
    fix_inc, fix_exp = compute_fix_sums(wb)
    for m in MONTHS:
        df = wb.sheets.get(m, pd.DataFrame(columns=MONTH_COLUMNS)).reindex(columns=MONTH_COLUMNS)
        inc_cols = ["Einnahme A (€)", "Einnahme B (€)"]
        exp_cols = ["Ausgabe A (€)", "Ausgabe B (€)"]
        var_inc = df[inc_cols].apply(pd.to_numeric, errors="coerce").fillna(0).sum().sum()
        var_exp = df[exp_cols].apply(pd.to_numeric, errors="coerce").fillna(0).sum().sum()

        einnahmen = fix_inc + var_inc
        fixkosten = fix_exp
        var_ausgaben = var_exp
        gesamt = fixkosten + var_ausgaben
        netto = einnahmen - gesamt
        sparquote = (netto / einnahmen * 100.0) if einnahmen != 0 else np.nan
        rows.append({
            "Monat": m,
            "Einnahmen": round(einnahmen, 2),
            "Fixkosten": round(fixkosten, 2),
            "Variable Ausgaben": round(var_ausgaben, 2),
            "Gesamt Ausgaben": round(gesamt, 2),
            "Netto (Übrig)": round(netto, 2),
            "Sparquote (%)": round(sparquote, 2) if not np.isnan(sparquote) else np.nan,
        })
    return pd.DataFrame(rows)

def compute_category_breakdown(wb: Workbook) -> pd.DataFrame:
    cat_sums = {}
    for m in MONTHS:
        df = wb.sheets.get(m, pd.DataFrame(columns=MONTH_COLUMNS)).reindex(columns=MONTH_COLUMNS)
        for side in ["A", "B"]:
            cat_col = f"Kategorie {side}"
            exp_col = f"Ausgabe {side} (€)"
            if cat_col in df.columns and exp_col in df.columns:
                vals = pd.to_numeric(df[exp_col], errors="coerce").fillna(0).tolist()
                cats = df[cat_col].tolist()
                for cat, val in zip(cats, vals):
                    if pd.isna(cat):
                        continue
                    cat_sums[cat] = cat_sums.get(cat, 0.0) + float(val)
    if not cat_sums:
        return pd.DataFrame(columns=["Kategorie", "Summe", "Anteil (%)"])
    total = sum(cat_sums.values())
    rows = []
    for k, v in sorted(cat_sums.items(), key=lambda x: -x[1]):
        share = (v / total * 100.0) if total else np.nan
        rows.append({"Kategorie": k, "Summe": round(v, 2), "Anteil (%)": round(share, 2) if not np.isnan(share) else np.nan})
    return pd.DataFrame(rows)

# ----------------------------
# UI
# ----------------------------
class OverviewTab(QWidget):
    def __init__(self, wb: Workbook):
        super().__init__()
        self.wb = wb
        self.layout = QVBoxLayout(self)

        top = QHBoxLayout()
        self.file_label = QLabel(f"Datei: {os.path.basename(self.wb.path)}")
        self.refresh_btn = QPushButton("Neu berechnen")
        self.refresh_btn.clicked.connect(self.refresh)
        top.addWidget(self.file_label)
        top.addStretch(1)
        top.addWidget(self.refresh_btn)
        self.layout.addLayout(top)

        self.tbl_months = QTableWidget()
        self.layout.addWidget(QLabel("Monatsübersicht"))
        self.layout.addWidget(self.tbl_months)

        self.tbl_cats = QTableWidget()
        self.layout.addWidget(QLabel("Kategorie‑Anteile (Ausgaben)"))
        self.layout.addWidget(self.tbl_cats)

        self.refresh()

    def refresh(self):
        df = compute_monthly_sums(self.wb)
        df_to_table(self.tbl_months, df)
        cats = compute_category_breakdown(self.wb)
        df_to_table(self.tbl_cats, cats)

class FixkostenTab(QWidget):
    def __init__(self, wb: Workbook):
        super().__init__()
        self.wb = wb
        layout = QHBoxLayout(self)
        self.tables = {}

        for name in FIX_SHEETS:
            sub = QVBoxLayout()
            sub.addWidget(QLabel(name))
            tbl = QTableWidget()
            self.tables[name] = tbl
            sub.addWidget(tbl)
            btns = QHBoxLayout()
            add_btn = QPushButton("Zeile hinzufügen")
            del_btn = QPushButton("Ausgewählte löschen")
            save_btn = QPushButton("Speichern")
            add_btn.clicked.connect(lambda _=None, t=tbl: t.insertRow(t.rowCount()))
            del_btn.clicked.connect(lambda _=None, t=tbl: self._delete_selected(t))
            save_btn.clicked.connect(lambda _=None, s=name, t=tbl: self._save_sheet(s, t))
            for b in (add_btn, del_btn, save_btn):
                btns.addWidget(b)
            sub.addLayout(btns)
            subw = QWidget()
            subw.setLayout(sub)
            layout.addWidget(subw)

        self.load()

    def load(self):
        for name, tbl in self.tables.items():
            df = self.wb.sheets.get(name, pd.DataFrame(columns=FIX_COLUMNS)).reindex(columns=FIX_COLUMNS)
            df_to_table(tbl, df)

    def _delete_selected(self, table: QTableWidget):
        rows = sorted(set(i.row() for i in table.selectedItems()), reverse=True)
        for r in rows:
            table.removeRow(r)

    def _save_sheet(self, name: str, table: QTableWidget):
        df = table_to_df(table)
        df = df.reindex(columns=FIX_COLUMNS, fill_value=np.nan)
        self.wb.save_sheet(name, df)
        QMessageBox.information(self, "Gespeichert", f"{name} übernommen (lokal in App). Gesamtspeichern schreibt in XLSX.")

class MonthsTab(QWidget):
    def __init__(self, wb: Workbook):
        super().__init__()
        self.wb = wb
        layout = QVBoxLayout(self)

        self.month_tabs = QTabWidget()
        self.tables = {}

        for m in MONTHS:
            tbl = QTableWidget()
            self.tables[m] = tbl
            page = QWidget()
            v = QVBoxLayout(page)
            v.addWidget(tbl)
            btns = QHBoxLayout()
            add_btn = QPushButton("Zeile hinzufügen")
            del_btn = QPushButton("Ausgewählte löschen")
            save_btn = QPushButton("Speichern")
            add_btn.clicked.connect(lambda _=None, t=tbl: t.insertRow(t.rowCount()))
            del_btn.clicked.connect(lambda _=None, t=tbl: self._delete_selected(t))
            save_btn.clicked.connect(lambda _=None, mon=m, t=tbl: self._save_sheet(mon, t))
            for b in (add_btn, del_btn, save_btn):
                btns.addWidget(b)
            v.addLayout(btns)
            self.month_tabs.addTab(page, m)

        layout.addWidget(self.month_tabs)
        self.load()

    def load(self):
        for m, tbl in self.tables.items():
            df = self.wb.sheets.get(m, pd.DataFrame(columns=MONTH_COLUMNS)).reindex(columns=MONTH_COLUMNS)
            df_to_table(tbl, df)

    def _delete_selected(self, table: QTableWidget):
        rows = sorted(set(i.row() for i in table.selectedItems()), reverse=True)
        for r in rows:
            table.removeRow(r)

    def _save_sheet(self, name: str, table: QTableWidget):
        df = table_to_df(table)
        df = df.reindex(columns=MONTH_COLUMNS, fill_value=np.nan)
        self.wb.save_sheet(name, df)
        QMessageBox.information(self, "Gespeichert", f"{name} übernommen (lokal in App). Gesamtspeichern schreibt in XLSX.")

class MainWindow(QWidget):
    def __init__(self, path: str):
        super().__init__()
        self.setWindowTitle("Haushaltsrechner 2025 – Mac App")
        self.resize(1200, 800)

        self.wb = Workbook.load(path)

        root = QVBoxLayout(self)

        top = QHBoxLayout()
        self.path_label = QLabel(os.path.basename(path))
        self.change_btn = QPushButton("Datei wechseln…")
        self.save_all_btn = QPushButton("Alles in XLSX schreiben")
        self.change_btn.clicked.connect(self.change_file)
        self.save_all_btn.clicked.connect(self.save_all)
        top.addWidget(QLabel("Aktuelle Datei:"))
        top.addWidget(self.path_label)
        top.addStretch(1)
        top.addWidget(self.change_btn)
        top.addWidget(self.save_all_btn)
        root.addLayout(top)

        tabs = QTabWidget()
        self.overview = OverviewTab(self.wb)
        self.fix_tab = FixkostenTab(self.wb)
        self.months_tab = MonthsTab(self.wb)
        tabs.addTab(self.overview, "Übersicht")
        tabs.addTab(self.fix_tab, "Fixkosten")
        tabs.addTab(self.months_tab, "Monate")
        root.addWidget(tabs)

    def change_file(self):
        fn, _ = QFileDialog.getOpenFileName(self, "Excel auswählen", os.path.expanduser("~"), "Excel Dateien (*.xlsx)")
        if fn:
            try:
                self.wb = Workbook.load(fn)
                self.path_label.setText(os.path.basename(fn))
                self.overview.wb = self.wb
                self.fix_tab.wb = self.wb
                self.months_tab.wb = self.wb
                self.overview.refresh()
                self.fix_tab.load()
                self.months_tab.load()
            except Exception as e:
                QMessageBox.critical(self, "Fehler", f"Konnte Datei nicht laden:\n{e}")

    def save_all(self):
        try:
            for name, tbl in self.fix_tab.tables.items():
                df = table_to_df(tbl)
                df = df.reindex(columns=FIX_COLUMNS, fill_value=np.nan)
                self.wb.save_sheet(name, df)
            for name, tbl in self.months_tab.tables.items():
                df = table_to_df(tbl)
                df = df.reindex(columns=MONTH_COLUMNS, fill_value=np.nan)
                self.wb.save_sheet(name, df)
            self.wb.write_back()
            QMessageBox.information(self, "Gespeichert", "Alle Daten wurden in die Excel-Datei geschrieben.")
        except Exception as e:
            QMessageBox.critical(self, "Fehler beim Speichern", str(e))

def main():
    app = QApplication(sys.argv)
    default_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "Haushaltsrechner_2025_Uebersicht_Neu.xlsx")
    path = default_path if os.path.exists(default_path) else None
    if path is None:
        mw_dummy = QWidget()
        fn, _ = QFileDialog.getOpenFileName(mw_dummy, "Excel auswählen", os.path.expanduser("~"), "Excel Dateien (*.xlsx)")
        if not fn:
            QMessageBox.information(mw_dummy, "Abbruch", "Keine Datei gewählt.")
            return
        path = fn
    w = MainWindow(path)
    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
