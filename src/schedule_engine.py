from __future__ import annotations

from io import BytesIO
from typing import Dict, List

import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


IGNE_DARK_GREEN = "003F23"
IGNE_GREEN = "006B3F"
IGNE_SECONDARY_GREEN = "0A5A37"
IGNE_PALE_GREEN = "EAF2E9"
IGNE_SOFT_GREEN = "F3F7F1"
IGNE_GOLD = "FBB800"
IGNE_DARK_GOLD = "D99A00"
IGNE_CREAM = "F8F5EA"
WHITE = "FFFFFF"
BORDER_GREY_GREEN = "DCE4D8"
TEXT = "13261B"


TABLE_HEADER_ROW = 7
DATA_START_ROW = 8


MASTER_COLUMNS = [
    "Location ID",
    "Location Type",
    "Top Depth m",
    "Base Depth m",
    "Sample Type",
    "Sample Reference",
    "Sample ID",
    "Material Description",
]


ADMIN_COLUMNS = [
    "Lab",
    "Turnaround",
    "Priority",
    "Comments",
    "Status",
]


GEOTECH_TESTS = [
    "MC",
    "Atterberg",
    "PSD",
    "Hydrometer",
    "pH",
    "Sulfate",
    "Organic Matter",
    "Particle Density",
    "Bulk Density",
    "Dry Density",
    "Compaction",
    "CBR",
    "Shear Box",
    "Triaxial UU",
    "Triaxial CU",
    "Oedometer",
    "Permeability",
    "BRE SD1",
    "Other",
]


ENVIRONMENTAL_VALUE_COLUMNS = [
    "Matrix",
    "Container",
]


ENVIRONMENTAL_TESTS = [
    "Metals",
    "PAH",
    "TPH",
    "BTEX",
    "VOC",
    "SVOC",
    "Phenols",
    "Cyanide",
    "Asbestos",
    "pH",
    "Sulfate",
    "TOC",
    "WAC",
    "Leachate",
    "Waste Classification",
    "Pesticides",
    "PCBs",
    "Other",
]


WATER_MASTER_COLUMNS = [
    "Location ID",
    "Sample Point ID",
    "Sample Depth m",
    "Sample Type",
    "Sample Reference",
    "Sample ID",
    "Water Type",
    "Date Taken",
    "Time Taken",
]


WATER_VALUE_COLUMNS = [
    "Standing Water Level m",
    "Field pH",
    "Field EC",
    "Temperature C",
    "Dissolved Oxygen",
    "Redox",
    "Turbidity",
]


WATER_TESTS = [
    "Metals",
    "PAH",
    "TPH",
    "BTEX",
    "VOC",
    "SVOC",
    "pH Lab",
    "Sulfate",
    "Chloride",
    "Nitrate",
    "Ammoniacal Nitrogen",
    "COD",
    "BOD",
    "Suspended Solids",
    "Microbiology",
    "Other",
]


ROCK_VALUE_COLUMNS = [
    "Rock Type",
    "Weathering Grade",
    "Strength Grade",
    "TCR %",
    "SCR %",
    "RQD %",
    "FI",
]


ROCK_TESTS = [
    "UCS",
    "Point Load",
    "Brazilian Tensile",
    "Slake Durability",
    "Cerchar Abrasivity",
    "Density",
    "Porosity",
    "Water Absorption",
    "Petrography",
    "Chemical Testing",
    "Other",
]


COMMON_COLUMN_MAP = {
    "LOCA_ID": "Location ID",
    "Location": "Location ID",
    "Location ID": "Location ID",
    "Hole ID": "Location ID",
    "LOCA_TYPE": "Location Type",
    "Location Type": "Location Type",
    "SAMP_TOP": "Top Depth m",
    "Depth": "Top Depth m",
    "Depth m": "Top Depth m",
    "Top Depth": "Top Depth m",
    "Top Depth m": "Top Depth m",
    "SAMP_BASE": "Base Depth m",
    "Base Depth": "Base Depth m",
    "Base Depth m": "Base Depth m",
    "SAMP_TYPE": "Sample Type",
    "Sample Type": "Sample Type",
    "Type": "Sample Type",
    "SAMP_REF": "Sample Reference",
    "Sample Ref": "Sample Reference",
    "Sample Reference": "Sample Reference",
    "SAMP_ID": "Sample ID",
    "Sample ID": "Sample ID",
    "SAMP_DESC": "Material Description",
    "Description": "Material Description",
    "Material Description": "Material Description",
    "SAMP_REM": "Comments",
    "Remarks": "Comments",
    "Comments": "Comments",
}


GEOTECH_TYPES = {"B", "D", "U100", "UT", "CBR", "TUBE", "BULK"}
ENVIRONMENTAL_TYPES = {"ES", "ENV", "WAC", "ASB", "A", "JAR", "VOC"}
WATER_TYPES = {"W", "GW", "SW", "LW", "WATER"}
ROCK_TYPES = {"RC", "CORE", "PL", "UCS", "ROCK"}


def normalise_source(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    rename = {}

    for col in df.columns:
        clean = str(col).strip()
        rename[col] = COMMON_COLUMN_MAP.get(clean, clean)

    df = df.rename(columns=rename)

    required = set(MASTER_COLUMNS + ["Comments", "Date Taken", "Time Taken"])
    for col in required:
        if col not in df.columns:
            df[col] = ""

    return df


def classify_sample(sample_type: object) -> str:
    value = str(sample_type).strip().upper()

    if value in GEOTECH_TYPES:
        return "Geotechnical"

    if value in ENVIRONMENTAL_TYPES:
        return "Environmental"

    if value in WATER_TYPES:
        return "Water"

    if value in ROCK_TYPES:
        return "Rock"

    return "Unclassified"


def add_empty_columns(df: pd.DataFrame, columns: List[str]) -> pd.DataFrame:
    df = df.copy()

    for col in columns:
        if col not in df.columns:
            df[col] = ""

    return df


def build_geotech_grid(samples: pd.DataFrame) -> pd.DataFrame:
    df = samples[MASTER_COLUMNS].copy()
    df = add_empty_columns(df, GEOTECH_TESTS + ADMIN_COLUMNS)
    df["Status"] = "Draft"
    return df


def build_environmental_grid(samples: pd.DataFrame) -> pd.DataFrame:
    df = samples[MASTER_COLUMNS].copy()
    df = add_empty_columns(df, ENVIRONMENTAL_VALUE_COLUMNS)

    ordered = MASTER_COLUMNS[:7] + ENVIRONMENTAL_VALUE_COLUMNS + MASTER_COLUMNS[7:]
    df = df[ordered]

    df = add_empty_columns(df, ENVIRONMENTAL_TESTS + ADMIN_COLUMNS + ["Chain of Custody", "Preservative", "Storage"])
    df["Status"] = "Draft"
    return df


def build_water_grid(samples: pd.DataFrame) -> pd.DataFrame:
    df = pd.DataFrame()
    df["Location ID"] = samples["Location ID"]
    df["Sample Point ID"] = samples["Location ID"]
    df["Sample Depth m"] = samples["Top Depth m"]
    df["Sample Type"] = samples["Sample Type"]
    df["Sample Reference"] = samples["Sample Reference"]
    df["Sample ID"] = samples["Sample ID"]
    df["Water Type"] = ""
    df["Date Taken"] = samples.get("Date Taken", "")
    df["Time Taken"] = samples.get("Time Taken", "")

    df = add_empty_columns(df, WATER_VALUE_COLUMNS + WATER_TESTS + ADMIN_COLUMNS + ["Chain of Custody", "Preservative"])
    df["Status"] = "Draft"
    return df


def build_rock_grid(samples: pd.DataFrame) -> pd.DataFrame:
    df = samples[MASTER_COLUMNS].copy()
    df = add_empty_columns(df, ROCK_VALUE_COLUMNS)

    ordered = MASTER_COLUMNS[:7] + ROCK_VALUE_COLUMNS + MASTER_COLUMNS[7:]
    df = df[ordered]

    df = add_empty_columns(df, ROCK_TESTS + ADMIN_COLUMNS)
    df["Status"] = "Draft"
    return df


def build_all_grids(source_df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    samples = normalise_source(source_df)
    samples["Schedule Type"] = samples["Sample Type"].apply(classify_sample)

    geotech = samples[samples["Schedule Type"] == "Geotechnical"].copy()
    environmental = samples[samples["Schedule Type"] == "Environmental"].copy()
    water = samples[samples["Schedule Type"] == "Water"].copy()
    rock = samples[samples["Schedule Type"] == "Rock"].copy()
    unclassified = samples[samples["Schedule Type"] == "Unclassified"].copy()

    all_samples = samples[
        MASTER_COLUMNS + ["Schedule Type", "Comments"]
    ].copy()

    return {
        "01 GTS Geotechnical": build_geotech_grid(geotech),
        "02 ETS Environmental": build_environmental_grid(environmental),
        "03 WTS Water": build_water_grid(water),
        "04 RTS Rock": build_rock_grid(rock),
        "05 Unclassified": unclassified[MASTER_COLUMNS + ["Schedule Type", "Comments"]],
        "06 All Samples": all_samples,
    }


def make_blank_template() -> Dict[str, pd.DataFrame]:
    empty = pd.DataFrame(columns=MASTER_COLUMNS)
    for col in ["Comments", "Date Taken", "Time Taken"]:
        empty[col] = []

    return {
        "01 GTS Geotechnical": build_geotech_grid(empty),
        "02 ETS Environmental": build_environmental_grid(empty),
        "03 WTS Water": build_water_grid(empty),
        "04 RTS Rock": build_rock_grid(empty),
        "05 Source SAMP Register": empty[MASTER_COLUMNS + ["Comments"]],
    }


def make_example_source() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "LOCA_ID": "BH01",
                "LOCA_TYPE": "BH",
                "SAMP_TOP": 1.00,
                "SAMP_BASE": 1.45,
                "SAMP_TYPE": "U100",
                "SAMP_REF": "U001",
                "SAMP_ID": "S001",
                "SAMP_DESC": "Firm brown slightly sandy CLAY",
                "SAMP_REM": "",
            },
            {
                "LOCA_ID": "BH01",
                "LOCA_TYPE": "BH",
                "SAMP_TOP": 2.00,
                "SAMP_BASE": 2.30,
                "SAMP_TYPE": "D",
                "SAMP_REF": "D001",
                "SAMP_ID": "S002",
                "SAMP_DESC": "Dense brown SAND",
                "SAMP_REM": "",
            },
            {
                "LOCA_ID": "TP01",
                "LOCA_TYPE": "TP",
                "SAMP_TOP": 0.50,
                "SAMP_BASE": 0.70,
                "SAMP_TYPE": "ES",
                "SAMP_REF": "ENV001",
                "SAMP_ID": "S003",
                "SAMP_DESC": "Made Ground",
                "SAMP_REM": "Environmental jar",
            },
            {
                "LOCA_ID": "BH02",
                "LOCA_TYPE": "BH",
                "SAMP_TOP": 3.20,
                "SAMP_BASE": "",
                "SAMP_TYPE": "GW",
                "SAMP_REF": "W001",
                "SAMP_ID": "S004",
                "SAMP_DESC": "Groundwater sample",
                "SAMP_REM": "",
            },
            {
                "LOCA_ID": "BH03",
                "LOCA_TYPE": "BH",
                "SAMP_TOP": 6.00,
                "SAMP_BASE": 6.45,
                "SAMP_TYPE": "RC",
                "SAMP_REF": "R001",
                "SAMP_ID": "S005",
                "SAMP_DESC": "Sandstone core",
                "SAMP_REM": "",
            },
        ]
    )


def write_metadata_block(ws, title: str) -> None:
    ws.merge_cells("A1:C1")
    ws["A1"] = "IGNE"
    ws["A1"].font = Font(color=WHITE, bold=True, size=20)
    ws["A1"].fill = PatternFill("solid", fgColor=IGNE_DARK_GREEN)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("D1:J1")
    ws["D1"] = title
    ws["D1"].font = Font(color=WHITE, bold=True, size=16)
    ws["D1"].fill = PatternFill("solid", fgColor=IGNE_GREEN)
    ws["D1"].alignment = Alignment(horizontal="center", vertical="center")

    metadata = [
        ("A2", "Project Name", "B2", ""),
        ("D2", "Project Number", "E2", ""),
        ("G2", "Schedule Number", "H2", ""),
        ("A3", "Client", "B3", ""),
        ("D3", "Site", "E3", ""),
        ("G3", "Revision", "H3", "Rev 00"),
        ("A4", "Prepared By", "B4", ""),
        ("D4", "Checked By", "E4", ""),
        ("G4", "Date", "H4", ""),
        ("A5", "Status", "B5", "Draft"),
        ("D5", "Source", "E5", ""),
        ("G5", "Notes", "H5", ""),
    ]

    for label_cell, label, value_cell, value in metadata:
        ws[label_cell] = label
        ws[label_cell].font = Font(color=WHITE, bold=True)
        ws[label_cell].fill = PatternFill("solid", fgColor=IGNE_SECONDARY_GREEN)
        ws[label_cell].alignment = Alignment(horizontal="right", vertical="center")

        ws[value_cell] = value
        ws[value_cell].font = Font(color=TEXT)
        ws[value_cell].fill = PatternFill("solid", fgColor=IGNE_CREAM)
        ws[value_cell].alignment = Alignment(horizontal="left", vertical="center")

    for cell in ws[6]:
        cell.fill = PatternFill("solid", fgColor=IGNE_GOLD)


def style_schedule_sheet(ws, df: pd.DataFrame) -> None:
    thin_border = Border(
        left=Side(style="thin", color=BORDER_GREY_GREEN),
        right=Side(style="thin", color=BORDER_GREY_GREEN),
        top=Side(style="thin", color=BORDER_GREY_GREEN),
        bottom=Side(style="thin", color=BORDER_GREY_GREEN),
    )

    ws.freeze_panes = "A8"
    ws.auto_filter.ref = f"A{TABLE_HEADER_ROW}:{ws.cell(row=ws.max_row, column=ws.max_column).coordinate}"
    ws.sheet_view.showGridLines = False

    for row in ws.iter_rows():
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    for cell in ws[TABLE_HEADER_ROW]:
        header = str(cell.value)
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        if header in MASTER_COLUMNS or header in WATER_MASTER_COLUMNS:
            cell.fill = PatternFill("solid", fgColor=IGNE_GREEN)
        elif header in ADMIN_COLUMNS or header in ["Chain of Custody", "Preservative", "Storage"]:
            cell.fill = PatternFill("solid", fgColor=IGNE_SECONDARY_GREEN)
        elif header in ENVIRONMENTAL_VALUE_COLUMNS or header in WATER_VALUE_COLUMNS or header in ROCK_VALUE_COLUMNS:
            cell.fill = PatternFill("solid", fgColor=IGNE_DARK_GREEN)
        else:
            cell.fill = PatternFill("solid", fgColor=IGNE_GOLD)
            cell.font = Font(color=TEXT, bold=True)

    for col_idx in range(1, ws.max_column + 1):
        column_letter = get_column_letter(col_idx)
        header = ws.cell(row=TABLE_HEADER_ROW, column=col_idx).value
        header = "" if header is None else str(header)

        if header in ["Material Description", "Comments"]:
            width = 34
        elif header in MASTER_COLUMNS or header in WATER_MASTER_COLUMNS:
            width = 18
        else:
            width = 16

        ws.column_dimensions[column_letter].width = width

    test_columns = set(GEOTECH_TESTS + ENVIRONMENTAL_TESTS + WATER_TESTS + ROCK_TESTS)

    tick_validation = DataValidation(
        type="list",
        formula1='"x,"',
        allow_blank=True,
    )
    ws.add_data_validation(tick_validation)

    for col_idx in range(1, ws.max_column + 1):
        header = ws.cell(row=TABLE_HEADER_ROW, column=col_idx).value
        if header in test_columns:
            col_letter = ws.cell(row=TABLE_HEADER_ROW, column=col_idx).column_letter
            tick_validation.add(f"{col_letter}{DATA_START_ROW}:{col_letter}500")


def add_cover_sheet(writer, grids: Dict[str, pd.DataFrame]) -> None:
    wb = writer.book
    ws = wb.create_sheet("00 Cover", 0)

    ws.merge_cells("A1:H1")
    ws["A1"] = "IGNE GI Export Studio"
    ws["A1"].font = Font(color=WHITE, bold=True, size=22)
    ws["A1"].fill = PatternFill("solid", fgColor=IGNE_DARK_GREEN)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    cover_rows = [
        ("Project Name", ""),
        ("Project Number", ""),
        ("Client", ""),
        ("Site", ""),
        ("Prepared By", ""),
        ("Checked By", ""),
        ("Export Date", ""),
        ("Source", ""),
        ("Notes", ""),
    ]

    row = 3
    for label, value in cover_rows:
        ws[f"A{row}"] = label
        ws[f"A{row}"].font = Font(color=WHITE, bold=True)
        ws[f"A{row}"].fill = PatternFill("solid", fgColor=IGNE_SECONDARY_GREEN)

        ws[f"B{row}"] = value
        ws[f"B{row}"].fill = PatternFill("solid", fgColor=IGNE_CREAM)
        row += 1

    row += 1
    ws[f"A{row}"] = "Included Sheets"
    ws[f"A{row}"].font = Font(color=WHITE, bold=True)
    ws[f"A{row}"].fill = PatternFill("solid", fgColor=IGNE_GREEN)

    row += 1
    for name, df in grids.items():
        ws[f"A{row}"] = name
        ws[f"B{row}"] = f"{len(df)} rows"
        row += 1

    for col in ["A", "B", "C", "D", "E", "F", "G", "H"]:
        ws.column_dimensions[col].width = 24

    ws.sheet_view.showGridLines = False


def grids_to_excel_bytes(grids: Dict[str, pd.DataFrame]) -> bytes:
    output = BytesIO()

    titles = {
        "01 GTS Geotechnical": "Geotechnical Testing Schedule",
        "02 ETS Environmental": "Environmental Testing Schedule",
        "03 WTS Water": "Water Testing Schedule",
        "04 RTS Rock": "Rock Testing Schedule",
        "05 Unclassified": "Unclassified Samples",
        "06 All Samples": "All Samples Register",
        "05 Source SAMP Register": "Source SAMP Register",
    }

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in grids.items():
            safe_name = sheet_name[:31]
            df.to_excel(
                writer,
                sheet_name=safe_name,
                index=False,
                startrow=TABLE_HEADER_ROW - 1,
            )

        add_cover_sheet(writer, grids)

        for sheet_name, df in grids.items():
            safe_name = sheet_name[:31]
            ws = writer.book[safe_name]
            write_metadata_block(ws, titles.get(sheet_name, sheet_name))
            style_schedule_sheet(ws, df)

    return output.getvalue()


def populated_excel_bytes(source_df: pd.DataFrame) -> bytes:
    return grids_to_excel_bytes(build_all_grids(source_df))


def blank_template_excel_bytes() -> bytes:
    return grids_to_excel_bytes(make_blank_template())
