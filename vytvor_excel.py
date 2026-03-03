from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.styles.differential import DifferentialStyle
import datetime

wb = Workbook()

# ── LIST 1: Projekty ──────────────────────────────────────────────────────────
ws = wb.active
ws.title = "Projekty"

# Barvy
HEADER_FILL   = PatternFill("solid", fgColor="1F3864")   # tmavě modrá
SUBHEAD_FILL  = PatternFill("solid", fgColor="2E75B6")   # modrá
ALT_FILL      = PatternFill("solid", fgColor="EBF3FB")   # světle modrá
WHITE_FILL    = PatternFill("solid", fgColor="FFFFFF")

STAV_BARVY = {
    "Nový":        "FFF2CC",  # žlutá
    "V řešení":    "DDEEFF",  # modrá
    "Hotovo":      "D9EAD3",  # zelená
    "Pozastaveno": "F4CCCC",  # červená
}
PRIO_BARVY = {
    "Vysoká": "EA4335",
    "Střední": "FBBC04",
    "Nízká":  "34A853",
}

THIN = Side(style="thin", color="B7C9E2")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# Záhlaví titulku
ws.merge_cells("A1:J1")
title_cell = ws["A1"]
title_cell.value = "SPRÁVA PROJEKTŮ"
title_cell.font = Font(name="Calibri", bold=True, size=16, color="FFFFFF")
title_cell.fill = HEADER_FILL
title_cell.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 35

# Záhlaví sloupců
headers = [
    "ID", "Název projektu", "Stav", "Priorita",
    "Datum zahájení", "Deadline", "Odpovědná osoba",
    "Rozpočet (Kč)", "Hotovo (%)", "Poznámky"
]
col_widths = [6, 30, 14, 12, 16, 16, 22, 16, 12, 35]

for col, (header, width) in enumerate(zip(headers, col_widths), start=1):
    cell = ws.cell(row=2, column=col, value=header)
    cell.font = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
    cell.fill = SUBHEAD_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER
    ws.column_dimensions[get_column_letter(col)].width = width

ws.row_dimensions[2].height = 30

# Ukázková data
sample_data = [
    (1, "Nový web e-shopu",      "V řešení",   "Vysoká",  "2026-01-15", "2026-06-30", "Jana Nováková",  250000, 45,  "Čeká na grafický návrh"),
    (2, "CRM implementace",      "Nový",       "Vysoká",  "2026-03-01", "2026-09-30", "Petr Svoboda",   180000, 10,  "Výběr dodavatele"),
    (3, "Školení zaměstnanců",   "Hotovo",     "Střední", "2026-01-10", "2026-02-28", "Marie Kučerová", 35000,  100, "Úspěšně dokončeno"),
    (4, "Redesign loga",         "Pozastaveno","Nízká",   "2026-02-01", "2026-04-30", "Jan Dvořák",     20000,  30,  "Čeká na schválení vedení"),
    (5, "Migrace na cloud",      "V řešení",   "Vysoká",  "2026-02-15", "2026-07-31", "Tomáš Procházka",320000, 60,  "AWS migration probíhá"),
    (6, "Mobilní aplikace",      "Nový",       "Střední", "2026-04-01", "2026-12-31", "Lucie Marková",  450000, 0,   "Zahájení v dubnu"),
    (7, "Audit bezpečnosti",     "V řešení",   "Vysoká",  "2026-03-01", "2026-03-31", "Karel Novák",    55000,  70,  "Finální report"),
]

for i, row_data in enumerate(sample_data):
    row = i + 3
    fill = ALT_FILL if i % 2 == 0 else WHITE_FILL

    for col, value in enumerate(row_data, start=1):
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = Font(name="Calibri", size=10)
        cell.alignment = Alignment(vertical="center", wrap_text=(col == 10))
        cell.border = BORDER
        cell.fill = fill

    ws.row_dimensions[row].height = 22

    # Formát dat
    for date_col in [5, 6]:
        c = ws.cell(row=row, column=date_col)
        c.number_format = "DD.MM.YYYY"

    # Formát rozpočtu
    ws.cell(row=row, column=8).number_format = '#,##0 "Kč"'

    # Procento
    pct_cell = ws.cell(row=row, column=9)
    pct_cell.number_format = '0"%"'

    # Barva stavu
    stav = row_data[2]
    stav_cell = ws.cell(row=row, column=3)
    stav_cell.fill = PatternFill("solid", fgColor=STAV_BARVY.get(stav, "FFFFFF"))
    stav_cell.alignment = Alignment(horizontal="center", vertical="center")
    stav_cell.font = Font(name="Calibri", size=10, bold=True)

    # Barva priority
    prio = row_data[3]
    prio_cell = ws.cell(row=row, column=4)
    prio_cell.fill = PatternFill("solid", fgColor=PRIO_BARVY.get(prio, "FFFFFF"))
    prio_cell.alignment = Alignment(horizontal="center", vertical="center")
    prio_cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

# Ověření dat – Stav
dv_stav = DataValidation(
    type="list",
    formula1='"Nový,V řešení,Hotovo,Pozastaveno"',
    allow_blank=False,
    showDropDown=False,
    showErrorMessage=True,
    errorTitle="Neplatná hodnota",
    error="Vyber: Nový, V řešení, Hotovo nebo Pozastaveno"
)
ws.add_data_validation(dv_stav)
dv_stav.add(f"C3:C1000")

# Ověření dat – Priorita
dv_prio = DataValidation(
    type="list",
    formula1='"Vysoká,Střední,Nízká"',
    allow_blank=False,
    showDropDown=False,
    showErrorMessage=True,
    errorTitle="Neplatná hodnota",
    error="Vyber: Vysoká, Střední nebo Nízká"
)
ws.add_data_validation(dv_prio)
dv_prio.add("D3:D1000")

# Zmrazení záhlaví
ws.freeze_panes = "A3"

# Filtr
ws.auto_filter.ref = f"A2:J{2 + len(sample_data)}"

# ── LIST 2: Přehled / Dashboard ───────────────────────────────────────────────
ws2 = wb.create_sheet("Přehled")

ws2.merge_cells("A1:D1")
ws2["A1"].value = "PŘEHLED PROJEKTŮ"
ws2["A1"].font = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
ws2["A1"].fill = HEADER_FILL
ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[1].height = 30

summary_headers = ["Kategorie", "Počet", "Rozpočet celkem (Kč)", "Prům. hotovo (%)"]
for col, h in enumerate(summary_headers, 1):
    c = ws2.cell(row=2, column=col, value=h)
    c.font = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
    c.fill = SUBHEAD_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = BORDER

ws2.column_dimensions["A"].width = 18
ws2.column_dimensions["B"].width = 10
ws2.column_dimensions["C"].width = 22
ws2.column_dimensions["D"].width = 18

stavy = ["Nový", "V řešení", "Hotovo", "Pozastaveno"]
stav_data = {
    "Nový":        (2, 630000, 5),
    "V řešení":    (3, 625000, 58),
    "Hotovo":      (1, 35000,  100),
    "Pozastaveno": (1, 20000,  30),
}

for i, stav in enumerate(stavy):
    row = i + 3
    pocet, rozpocet, prumer = stav_data[stav]
    fill = PatternFill("solid", fgColor=STAV_BARVY[stav])

    data = [stav, pocet, rozpocet, prumer]
    for col, val in enumerate(data, 1):
        c = ws2.cell(row=row, column=col, value=val)
        c.fill = fill
        c.border = BORDER
        c.font = Font(name="Calibri", size=10)
        c.alignment = Alignment(horizontal="center", vertical="center")

    ws2.cell(row=row, column=3).number_format = '#,##0 "Kč"'
    ws2.cell(row=row, column=4).number_format = '0"%"'
    ws2.row_dimensions[row].height = 22

# Celkem řádek
total_row = len(stavy) + 3
ws2.cell(row=total_row, column=1, value="CELKEM").font = Font(bold=True, name="Calibri")
ws2.cell(row=total_row, column=2, value=7).font = Font(bold=True, name="Calibri")
ws2.cell(row=total_row, column=3, value=1310000).font = Font(bold=True, name="Calibri")
ws2.cell(row=total_row, column=3).number_format = '#,##0 "Kč"'
ws2.cell(row=total_row, column=4, value=45).font = Font(bold=True, name="Calibri")
ws2.cell(row=total_row, column=4).number_format = '0"%"'
for col in range(1, 5):
    ws2.cell(row=total_row, column=col).fill = PatternFill("solid", fgColor="D0D0D0")
    ws2.cell(row=total_row, column=col).border = BORDER
    ws2.cell(row=total_row, column=col).alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[total_row].height = 22

# ── LIST 3: Šablona ───────────────────────────────────────────────────────────
ws3 = wb.create_sheet("Šablona nového projektu")

ws3.merge_cells("A1:B1")
ws3["A1"].value = "NOVÝ PROJEKT – ŠABLONA"
ws3["A1"].font = Font(name="Calibri", bold=True, size=13, color="FFFFFF")
ws3["A1"].fill = HEADER_FILL
ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 28

fields = [
    ("Název projektu:", ""),
    ("Stav:", "Nový"),
    ("Priorita:", "Střední"),
    ("Datum zahájení:", datetime.date.today()),
    ("Deadline:", ""),
    ("Odpovědná osoba:", ""),
    ("Rozpočet (Kč):", 0),
    ("Hotovo (%):", 0),
    ("Poznámky:", ""),
]

ws3.column_dimensions["A"].width = 22
ws3.column_dimensions["B"].width = 35

for i, (label, value) in enumerate(fields, start=2):
    label_cell = ws3.cell(row=i, column=1, value=label)
    label_cell.font = Font(name="Calibri", bold=True, size=10)
    label_cell.fill = PatternFill("solid", fgColor="E8F0FE")
    label_cell.alignment = Alignment(vertical="center")
    label_cell.border = BORDER

    val_cell = ws3.cell(row=i, column=2, value=value)
    val_cell.font = Font(name="Calibri", size=10)
    val_cell.fill = WHITE_FILL
    val_cell.border = BORDER
    val_cell.alignment = Alignment(vertical="center")
    ws3.row_dimensions[i].height = 22

ws3.cell(row=5, column=2).number_format = "DD.MM.YYYY"
ws3.cell(row=6, column=2).number_format = "DD.MM.YYYY"
ws3.cell(row=9, column=2).number_format = '#,##0 "Kč"'
ws3.cell(row=10, column=2).number_format = '0"%"'

# Uložit
output = "/home/user/Rapty89/sprava_projektu.xlsx"
wb.save(output)
print(f"✓ Excel uložen: {output}")
