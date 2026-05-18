import math
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK_PATH = ROOT / "output" / "BMW sales data (2010-2024).xlsx"


PALETTE = {
    "navy": "111827",
    "blue": "1F4E79",
    "blue_2": "2F75B5",
    "pale_blue": "DDEBF7",
    "card": "EAF2F8",
    "canvas": "F6F8FB",
    "white": "FFFFFF",
    "text": "0F172A",
    "muted": "64748B",
    "border": "B7C7D6",
    "table_border": "D9E2EC",
    "stripe": "F8FBFE",
}


THIN_BORDER = Border(
    left=Side(style="thin", color=PALETTE["table_border"]),
    right=Side(style="thin", color=PALETTE["table_border"]),
    top=Side(style="thin", color=PALETTE["table_border"]),
    bottom=Side(style="thin", color=PALETTE["table_border"]),
)


def unique_sorted(series):
    return sorted(series.dropna().unique().tolist())


def set_range_style(ws, cell_range, fill=None, font=None, border=None, alignment=None):
    for row in ws[cell_range]:
        for cell in row:
            if fill is not None:
                cell.fill = fill
            if font is not None:
                cell.font = font
            if border is not None:
                cell.border = border
            if alignment is not None:
                cell.alignment = alignment


def build_condition(last_row):
    raw = "'Raw_data'"
    ranges = {
        "model": f"{raw}!$A$2:$A${last_row}",
        "year": f"{raw}!$B$2:$B${last_row}",
        "region": f"{raw}!$C$2:$C${last_row}",
        "color": f"{raw}!$D$2:$D${last_row}",
        "fuel": f"{raw}!$E$2:$E${last_row}",
        "engine": f"{raw}!$G$2:$G${last_row}",
        "price": f"{raw}!$I$2:$I${last_row}",
        "sales": f"{raw}!$J$2:$J${last_row}",
    }
    condition = (
        f"--((($B$5=\"All\") + ({ranges['model']}=$B$5))>0)*"
        f"--((($D$5=\"All\") + ({ranges['fuel']}=$D$5))>0)*"
        f"--((($F$5=\"All\") + ({ranges['region']}=$F$5))>0)*"
        f"--((($H$5=\"All\") + ({ranges['year']}=$H$5))>0)*"
        f"--((($J$5=\"All\") + ({ranges['engine']}=$J$5))>0)*"
        f"--((($L$5=\"All\") + ({ranges['color']}=$L$5))>0)"
    )
    return ranges, condition


def add_dropdown(ws, label, value_cell, list_col, values):
    label_cell = ws.cell(row=4, column=ws[value_cell].column - 1)
    label_cell.value = label
    label_cell.fill = PatternFill("solid", fgColor="163B5C")
    label_cell.font = Font(name="Aptos", bold=True, color=PALETTE["white"], size=9)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")
    label_cell.border = THIN_BORDER

    value = ws[value_cell]
    value.value = "All"
    value.fill = PatternFill("solid", fgColor=PALETTE["white"])
    value.font = Font(name="Aptos", bold=True, color=PALETTE["text"], size=10)
    value.alignment = Alignment(horizontal="center", vertical="center")
    value.border = Border(
        left=Side(style="thin", color="9FB6CC"),
        right=Side(style="thin", color="9FB6CC"),
        top=Side(style="thin", color="9FB6CC"),
        bottom=Side(style="thin", color="9FB6CC"),
    )

    start_row = 2
    col_letter = get_column_letter(list_col)
    ws.cell(1, list_col).value = label
    for offset, item in enumerate(["All"] + values):
        ws.cell(start_row + offset, list_col).value = item

    dv = DataValidation(
        type="list",
        formula1=f"=Dashboard!${col_letter}${start_row}:${col_letter}${start_row + len(values)}",
        allow_blank=False,
    )
    ws.add_data_validation(dv)
    dv.add(value)


def merged_card(ws, cell_range, title, formula, number_format=None):
    start_cell = cell_range.split(":")[0]
    card = ws[start_cell]
    ws.merge_cells(cell_range)

    title_cell = ws.cell(card.row - 1, card.column)
    title_cell.value = title.upper()
    title_cell.fill = PatternFill("solid", fgColor=PALETTE["blue"])
    title_cell.font = Font(name="Aptos", bold=True, size=9, color=PALETTE["white"])
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    title_cell.border = THIN_BORDER

    card.value = formula
    card.fill = PatternFill("solid", fgColor=PALETTE["card"])
    card.font = Font(name="Aptos Display", bold=True, size=16, color=PALETTE["text"])
    card.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    card.border = Border(
        left=Side(style="thin", color=PALETTE["border"]),
        right=Side(style="thin", color=PALETTE["border"]),
        top=Side(style="thin", color=PALETTE["border"]),
        bottom=Side(style="thin", color=PALETTE["border"]),
    )
    if number_format:
        card.number_format = number_format


def section_title(ws, cell_range, title):
    start_cell = cell_range.split(":")[0]
    ws.merge_cells(cell_range)
    cell = ws[start_cell]
    cell.value = title
    cell.fill = PatternFill("solid", fgColor=PALETTE["navy"])
    cell.font = Font(name="Aptos Display", bold=True, size=13, color=PALETTE["white"])
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = THIN_BORDER


def write_summary_table(ws, top_row, left_col, title, labels, label_header, ranges, condition):
    section_title(ws, f"{get_column_letter(left_col)}{top_row}:{get_column_letter(left_col + 4)}{top_row}", title)

    header_row = top_row + 1
    headers = ["Rank", label_header, "Sales Volume", "Share", "Avg Price"]
    for offset, header in enumerate(headers):
        cell = ws.cell(header_row, left_col + offset)
        cell.value = header
        cell.fill = PatternFill("solid", fgColor=PALETTE["blue"])
        cell.font = Font(name="Aptos", bold=True, size=9, color=PALETTE["white"])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    field_map = {
        "Year": ranges["year"],
        "Model": ranges["model"],
        "Region": ranges["region"],
        "Fuel Type": ranges["fuel"],
        "Color": ranges["color"],
    }
    field_rng = field_map[label_header]
    sales_rng = ranges["sales"]
    price_rng = ranges["price"]
    total_sales_formula = f"SUMPRODUCT({sales_rng},{condition})"

    first_data_row = top_row + 2
    for idx, label in enumerate(labels, first_data_row):
        rank_cell = ws.cell(idx, left_col)
        label_cell = ws.cell(idx, left_col + 1)
        sales_cell = ws.cell(idx, left_col + 2)
        share_cell = ws.cell(idx, left_col + 3)
        avg_cell = ws.cell(idx, left_col + 4)

        rank_cell.value = idx - first_data_row + 1
        label_cell.value = label
        label_ref = label_cell.coordinate
        row_condition = f"{condition}*--({field_rng}={label_ref})"
        sales_cell.value = f"=SUMPRODUCT({sales_rng},{row_condition})"
        share_cell.value = f"=IFERROR({sales_cell.coordinate}/{total_sales_formula},0)"
        avg_cell.value = f"=IFERROR(SUMPRODUCT({price_rng},{row_condition})/SUMPRODUCT({row_condition}),0)"

        for cell in [rank_cell, label_cell, sales_cell, share_cell, avg_cell]:
            cell.border = THIN_BORDER
            cell.fill = PatternFill("solid", fgColor=PALETTE["white"] if (idx - first_data_row) % 2 == 0 else PALETTE["stripe"])
            cell.font = Font(name="Aptos", size=9, color=PALETTE["text"])
            cell.alignment = Alignment(vertical="center")

        rank_cell.alignment = Alignment(horizontal="center", vertical="center")
        sales_cell.number_format = "#,##0"
        share_cell.number_format = "0.0%"
        avg_cell.number_format = "$#,##0"

    last_data_row = first_data_row + len(labels) - 1
    sales_col = get_column_letter(left_col + 2)
    if labels:
        ws.conditional_formatting.add(
            f"{sales_col}{first_data_row}:{sales_col}{last_data_row}",
            DataBarRule(
                start_type="num",
                start_value=0,
                end_type="max",
                color=PALETTE["blue_2"],
                showValue=True,
            ),
        )

    return first_data_row, last_data_row, left_col, left_col + 4


def write_best_model_helper(ws, models, ranges, condition):
    ws["AW2"] = "Model"
    ws["AX2"] = "Sales Volume"
    for idx, model in enumerate(models, 3):
        ws.cell(idx, 49).value = model
        ws.cell(idx, 50).value = (
            f"=SUMPRODUCT({ranges['sales']},{condition}*--({ranges['model']}=AW{idx}))"
        )
        ws.cell(idx, 50).number_format = "#,##0"


def main():
    if not WORKBOOK_PATH.exists():
        raise FileNotFoundError(WORKBOOK_PATH)

    df = pd.read_excel(WORKBOOK_PATH, sheet_name="Raw_data")
    wb = openpyxl.load_workbook(WORKBOOK_PATH)

    if "Dashboard" in wb.sheetnames:
        del wb["Dashboard"]
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    for col in range(1, 15):
        ws.column_dimensions[get_column_letter(col)].width = 13.5
    for col in ["B", "D", "F", "H", "J", "L"]:
        ws.column_dimensions[col].width = 15
    for row in range(1, 62):
        ws.row_dimensions[row].height = 20
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 30

    set_range_style(
        ws,
        "A1:N61",
        fill=PatternFill("solid", fgColor=PALETTE["canvas"]),
        alignment=Alignment(vertical="center"),
    )

    ws.merge_cells("A1:N2")
    ws["A1"] = "BMW Sales Dashboard (2010-2024)"
    ws["A1"].fill = PatternFill("solid", fgColor=PALETTE["navy"])
    ws["A1"].font = Font(name="Aptos Display", bold=True, size=22, color=PALETTE["white"])
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    set_range_style(
        ws,
        "A4:L5",
        fill=PatternFill("solid", fgColor=PALETTE["pale_blue"]),
        border=THIN_BORDER,
    )

    filter_specs = [
        ("Model", "B5", 27, unique_sorted(df["Model"])),
        ("Fuel Type", "D5", 28, unique_sorted(df["Fuel_Type"])),
        ("Region", "F5", 29, unique_sorted(df["Region"])),
        ("Year", "H5", 30, unique_sorted(df["Year"])),
        ("Engine Size", "J5", 31, unique_sorted(df["Engine_Size_L"])),
        ("Color", "L5", 32, unique_sorted(df["Color"])),
    ]
    for label, cell, list_col, values in filter_specs:
        add_dropdown(ws, label, cell, list_col, values)

    last_row = len(df) + 1
    ranges, condition = build_condition(last_row)
    model_helper_labels = "$AW$3:$AW$13"
    model_helper_values = "$AX$3:$AX$13"
    total_sales_formula = f"=SUMPRODUCT({ranges['sales']},{condition})"
    filtered_count_formula = f"SUMPRODUCT({condition})"

    models = unique_sorted(df["Model"])
    regions = unique_sorted(df["Region"])
    years = unique_sorted(df["Year"])
    fuels = unique_sorted(df["Fuel_Type"])
    colors = unique_sorted(df["Color"])
    write_best_model_helper(ws, models, ranges, condition)

    merged_card(ws, "A8:B11", "Total Sales Volume", total_sales_formula, "#,##0")
    merged_card(ws, "C8:D11", "Total Models", f'=COUNTIF({model_helper_values},">0")', "0")
    merged_card(ws, "E8:F11", "Selected Model", "=$B$5")
    merged_card(ws, "G8:H11", "Selected Fuel Type", "=$D$5")
    merged_card(ws, "I8:J11", "Selected Region", "=$F$5")
    merged_card(
        ws,
        "K8:L11",
        "Average Price",
        f"=IFERROR(SUMPRODUCT({ranges['price']},{condition})/{filtered_count_formula},0)",
        "$#,##0",
    )
    merged_card(
        ws,
        "M8:N11",
        "Best-Selling Model",
        (
            f'=IF($B$5<>"All",$B$5,'
            f'IF(MAX({model_helper_values})=0,"No Data",'
            f'INDEX({model_helper_labels},MATCH(MAX({model_helper_values}),{model_helper_values},0))))'
        ),
    )

    write_summary_table(ws, 14, 1, "Sales by Model", models, "Model", ranges, condition)
    write_summary_table(ws, 14, 8, "Sales by Year", years, "Year", ranges, condition)
    write_summary_table(ws, 31, 1, "Sales by Region", regions, "Region", ranges, condition)
    write_summary_table(ws, 31, 8, "Sales by Fuel Type", fuels, "Fuel Type", ranges, condition)
    write_summary_table(ws, 45, 1, "Sales by Color", colors, "Color", ranges, condition)

    ws["H45"].fill = PatternFill("solid", fgColor=PALETTE["card"])
    ws["H45"].font = Font(name="Aptos", italic=True, color=PALETTE["muted"])
    ws["H45"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["H45"].border = THIN_BORDER

    # Hide dropdown/helper columns.
    for col in range(27, 51):
        ws.column_dimensions[get_column_letter(col)].hidden = True

    ws.freeze_panes = "A13"
    wb.active = 0
    wb.save(WORKBOOK_PATH)
    wb.close()


if __name__ == "__main__":
    main()
