"""Regenerates rules.xlsx pre-filled for the Spectre project (Spec section 4).

Normal users edit rules.xlsx directly; this script only exists to rebuild the starter file.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

OW_ACTIVE_TP = "Active - POI active as per recent Third party update or Review"
OW_ACTIVE_CY = "Active - POI active as per recent update or copyright year available."
OW_CLOSE = "Extra - POI closed as per official website or third party  reviews"  # two spaces
OW_UNSURE = "Unsure - No recent updates available."
DNF = "Does not found - Could not find any resources related to POI, POI not found."
G_ACTIVE_SV = "Active - POI active as per latest Streetview."
G_ACTIVE_REV = "Active - POI active as per latest google/Third party review."
G_ACTIVE_CL = "Active - Closed as per Google but open as per OW/TP/Google."
G_UNSURE_MAP = "Unsure - Google coded POI on map without any updates."
G_EXTRA_TAG = "Extra - Permanently Closed or Temporarily closed tag."
G_EXTRA_SV = "Extra - Closed based on Streetview."
G_DNE_250 = "Does not exist - Poi found above 250m"

STATUS = ["Active", "Close", "Unsure", "Does Not Exist"]
OWTP, GOOGLE, VERIFY = "Existence - OW/TP Status", "Existence - Google status", "Verify by Which name ?"
SC, SC3 = "Standard Comment", "Standard Comment3"
SRC, LINK, SRC2, GLINK = "Sources", "Official/Third party - Link", "Sources2", "Google - Link"

COLUMNS = [
    (OWTP, "List", "Yes", STATUS),
    (SRC, "List", "No", ["Official website", "Third party website"]),
    (LINK, "URL", "No", []),
    (SC, "List", "Yes", [OW_ACTIVE_TP, OW_ACTIVE_CY, OW_CLOSE, OW_UNSURE, DNF]),
    (GOOGLE, "List", "Yes", STATUS),
    (SRC2, "List", "No", ["Google", "Imagery"]),
    (GLINK, "URL", "No", []),
    (SC3, "List", "Yes", [DNF, G_ACTIVE_SV, G_ACTIVE_REV, G_ACTIVE_CL, G_UNSURE_MAP, G_EXTRA_TAG, G_EXTRA_SV,
                          OW_UNSURE, G_DNE_250]),
    ("Annotator", "Text", "Yes", []),
    ("Date", "Date", "No", []),
]

J = " | ".join
CONDITIONS = [
    ("C01", OWTP, "Active", SC, "one of", J([OW_ACTIVE_TP, OW_ACTIVE_CY]), "Error"),
    ("C02", OWTP, "Close", SC, "one of", OW_CLOSE, "Error"),
    ("C03", OWTP, "Unsure", SC, "one of", OW_UNSURE, "Error"),
    ("C04", OWTP, "Does Not Exist", SC, "one of", DNF, "Error"),
    ("C05", GOOGLE, "Active", SC3, "one of", J([G_ACTIVE_SV, G_ACTIVE_REV, G_ACTIVE_CL]), "Error"),
    ("C06", GOOGLE, "Close", SC3, "one of", J([G_EXTRA_TAG, G_EXTRA_SV]), "Error"),
    ("C07", GOOGLE, "Unsure", SC3, "one of", J([G_UNSURE_MAP, OW_UNSURE]), "Error"),
    ("C08", GOOGLE, "Does Not Exist", SC3, "one of", J([DNF, G_DNE_250]), "Error"),
    ("C11", OWTP, "Active | Close | Unsure", SRC, "filled", "", "Warning"),
    ("C12", OWTP, "Active | Close | Unsure", LINK, "filled", "", "Warning"),
    ("C13", SC, OW_ACTIVE_CY, SRC, "one of", "Official website", "Warning"),
    ("C14", SC, OW_ACTIVE_TP, SRC, "one of", "Third party website", "Warning"),
    ("C15", OWTP, "Does Not Exist", SRC, "blank", "", "Warning"),
    ("C16", OWTP, "Does Not Exist", LINK, "blank", "", "Warning"),
    ("C17", GOOGLE, "Active | Close | Unsure", SRC2, "filled", "", "Warning"),
    ("C18", GOOGLE, "Active | Close | Unsure", GLINK, "filled", "", "Warning"),
    ("C19", GOOGLE, "Does Not Exist", SRC2, "blank", "", "Warning"),
    ("C21", GOOGLE, "Does Not Exist", GLINK, "blank", "", "Warning"),
]

HEADER = PatternFill("solid", start_color="FFD9E1F2", end_color="FFD9E1F2")


def sheet(wb, title, header, widths):
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), HEADER
    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w
    ws.freeze_panes = "A2"
    return ws


def dropdown(ws, col, values, last_row):
    dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"', allow_blank=True)
    dv.add(f"{col}2:{col}{last_row}")
    ws.add_data_validation(dv)


def build(path):
    wb = Workbook()
    wb.remove(wb.active)
    st = sheet(wb, "Settings", ["Key", "Value"], {"A": 22, "B": 28})
    for row in (("Data sheet", "Annotation"), ("Header row", 1), ("ID column", "place_id | id"),
                ("Annotator column", "Annotator"), ("URL severity", "Warning")):
        st.append(row)

    cols = sheet(wb, "Columns", ["Column", "Type", "Required"] + [f"Allowed value {i}" for i in range(1, 10)],
                 {"A": 30, "B": 8, "C": 10})
    for name, typ, req, allowed in COLUMNS:
        cols.append([name, typ, req] + allowed)
    dropdown(cols, "B", ["List", "URL", "Date", "Text"], 200)
    dropdown(cols, "C", ["Yes", "No"], 200)

    cond = sheet(wb, "Conditions",
                 ["ID", "If column", "Has value", "Then column", "Must be", "Values", "Severity", "Message"],
                 {"A": 6, "B": 28, "C": 28, "D": 28, "E": 11, "F": 60, "G": 10, "H": 40})
    for row in CONDITIONS:
        cond.append(list(row) + [""])
    dropdown(cond, "E", ["one of", "not one of", "filled", "blank"], 300)
    dropdown(cond, "G", ["Error", "Warning"], 300)
    wb.save(path)


if __name__ == "__main__":
    out = Path(__file__).with_name("rules.xlsx")
    build(out)
    print("Wrote", out)
