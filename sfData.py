from pathlib import Path
from warnings import catch_warnings
import pandas as pd
from openpyxl import load_workbook,Workbook
from datetime import datetime
import os
import re

from copy import copy
from openpyxl.cell.cell import MergedCell


def eval_formula_check(wb, ws, formula):
    # ='sap_7_may_2026'!C2=H5 
    try:
        left, right = formula[1:].split("=")

        sheet_name, sap_cell = left.split("!")
        sheet_name = sheet_name.replace("'", "")

        sap_value = wb[sheet_name][sap_cell].value
        satu_value = ws[right].value

        return sap_value == satu_value    
    except Exception as e:
        return False

def txt(logs=[]):
    os.makedirs("./result/logs", exist_ok=True)
    output_file = (
        f"./result/logs/"
        f"error-reconcile-{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
    )
    with open(output_file, "w", encoding="utf-8") as f:
        f.write("\n".join(logs))

    
    for err in logs:
        print(err)

    print(f"\nLog tersimpan: {output_file}")

    return output_file

def reorder_sheets(file_path, sheet_order):
    wb = load_workbook(file_path)

    missing = set(sheet_order) - set(wb.sheetnames)
    if missing:
        raise ValueError(f"Sheet tidak ditemukan: {', '.join(missing)}")

    remaining = [ws for ws in wb.worksheets if ws.title not in sheet_order]
    wb._sheets = [wb[name] for name in sheet_order] + remaining

    wb.save(file_path)


def sortNamaFile(dsap):
    valid_files = []

    for k, v in dsap.items():
        try:
            datetime.strptime(
                k.replace("SAP_", "").replace(".XLSX", ""),
                "%d_%B_%Y"
            )
            valid_files.append((k, v))

        except Exception:
            print(f"SKIPPED, Invalid file name format: {k}")
            continue

    return sorted(
        valid_files,
        key=lambda x: datetime.strptime(
            x[0].replace("SAP_", "").replace(".XLSX", ""),
            "%d_%B_%Y"
        )
    )


def loadAndDeleteSheet(file,nmSheets):
    wb = load_workbook(file)
    for i, v in enumerate(nmSheets):
        sheet = wb[v]
    wb.save(file)


def getTotalPerRewData(row_excel, end_col_idx, start_col="B", formula="SUM",sumberSheet="'ATGM DAILY SALE PRICE'!"):
    if formula.upper() == "AVERAGE":
        return (
            f'=IFERROR(AVERAGEIF({sumberSheet}{start_col}{row_excel}:'
            f'{end_col_idx}{row_excel},"<>0"),0)'
        )

    return (
        f'=IFERROR(SUMIF({sumberSheet}{start_col}{row_excel}:'
        f'{end_col_idx}{row_excel},"<>0"),0)'
    )
 

def add_sheet_reference(formula, sheet_name):
    pattern = r'(?<![A-Za-z0-9_])([A-Z]{1,3}\$?\d+)'

    return re.sub(
        pattern,
        lambda m: f"'{sheet_name}'!{m.group(1)}",
        formula
    )



def copy_range_with_style(
    ws_src,
    ws_dst,
    start_row,
    end_row,
    target_row=None,
    target_col=None,
):
    target_row = start_row if target_row is None else target_row
    target_col = 1 if target_col is None else target_col

    row_offset = target_row - start_row
    col_offset = target_col - 1

    # Copy value + style
    for row in range(start_row, end_row + 1):
        for col in range(1, ws_src.max_column + 1):

            src = ws_src.cell(row=row, column=col)

            if isinstance(src, MergedCell):
                continue

            dst = ws_dst.cell(
                row=row + row_offset,
                column=col + col_offset
            )

            if isinstance(src.value, str) and src.value.startswith("="):
                dst.value = add_sheet_reference(
                    src.value,
                    ws_src.title
                )
            else:
                dst.value = src.value

            if src.has_style:
                dst.font = copy(src.font)
                dst.fill = copy(src.fill)
                dst.border = copy(src.border)
                dst.alignment = copy(src.alignment)
                dst.number_format = src.number_format
                dst.protection = copy(src.protection)

    # Row height
    for row in range(start_row, end_row + 1):
        ws_dst.row_dimensions[row + row_offset].height = (
            ws_src.row_dimensions[row].height
        )

    # Merge
    for merged in ws_src.merged_cells.ranges:
        if merged.min_row >= start_row and merged.max_row <= end_row:
            ws_dst.merge_cells(
                start_row=merged.min_row + row_offset,
                start_column=merged.min_col + col_offset,
                end_row=merged.max_row + row_offset,
                end_column=merged.max_col + col_offset,
            )


def loadFileValues(file):
    wb = load_workbook(file, data_only=False)

    sheets_satu = sorted(
        [ws for ws in wb.worksheets if ws.title.startswith("satu_")],
        key=lambda ws: datetime.strptime(
            ws.title.replace("satu_", "").title(),
            "%d_%B_%Y"
        )
    )

    return wb, sheets_satu

def readFile2data(folder_path):
    
    result = {}

    for file in Path(folder_path).glob("*.xlsx"): 
        if file.name.startswith("~$"):
            continue
        wb = load_workbook(file)

        sheets = {}

        for ws in wb.worksheets:

            data = ws.values

            try:
                columns = next(data)
                df = pd.DataFrame(data, columns=columns)
            except StopIteration:
                df = pd.DataFrame()

            sheets[ws.title.upper()] = df
             
        result[file.name.upper()] = {
            "workbook": wb,
            "data": sheets
        }
    # print(result)
    # print(getByFilterName(result, "SAP"))
    return (
        getByFilterName(result, "ATGM"),
        getByFilterName(result, "INBOUND"),
        getByFilterName(result, "SAP"),
        getByFilterName(result, "SATU"),
        getByFilterName(result, "FORMAT"),
        getByFilterName(result, "APPROVED_PRICE")
    )

def getByFilterName(all_data, qname): 
    # print(all_data)
    return {
        fname: data
        for fname, data in all_data.items()
        if qname in fname.upper()
    }
def getSheetByName(sheets, qname):

    # format dict
    if isinstance(sheets, dict):

        for sheet_name, df in sheets.items():

            if qname.lower() in sheet_name.lower():
                return sheet_name, df

    # format list
    elif isinstance(sheets, list):

        for item in sheets:

            if qname.lower() in item["sheet_name"].lower():

                return (
                    item["sheet_name"],
                    item["data"]
                )

    return None, None
def setHeaderByKeyword(
        df,
        keyword,
        data_start_offset=1,
        max_col=None
    ):

    header_idx = findHeaderRow(df, keyword)

    if header_idx is None:
        raise Exception(
            f"Header '{keyword}' tidak ditemukan"
        )

    # batasi kolom
    if max_col is not None:
        df = df.iloc[:, :max_col]

    df.columns = (
        df.iloc[header_idx]
        .astype(str)
        .str.strip()
        .str.upper()
    )

    df = df.iloc[
        header_idx + data_start_offset:
    ].reset_index(drop=True)

    return df
def findHeaderRow(df, keyword):
    
    print(type(df))

    keyword = keyword.lower()

    for idx, row in df.iterrows():

        row_text = " ".join(
            str(v)
            for v in row.values
            if pd.notna(v)
        ).lower()

        if keyword in row_text:
            return idx

    return None

def save_sheet_as_workbook(sheet, filename):
    """
    Simpan 1 worksheet menjadi file workbook baru.
    """

    wb = Workbook()
    ws = wb.active
    ws.title = sheet.title

    for row in sheet.iter_rows():
        for cell in row:
            target = ws[cell.coordinate]

            target.value = cell.value

            if cell.has_style:
                target.font = copy(cell.font)
                target.fill = copy(cell.fill)
                target.border = copy(cell.border)
                target.alignment = copy(cell.alignment)
                target.protection = copy(cell.protection)
                target.number_format = cell.number_format

    # copy ukuran kolom
    for col, dim in sheet.column_dimensions.items():
        ws.column_dimensions[col].width = dim.width

    # copy tinggi baris
    for row_idx, dim in sheet.row_dimensions.items():
        ws.row_dimensions[row_idx].height = dim.height

    wb.save(filename)


def splitRespData(data):
    # print(data.items()) 
    file_name, obj = next(iter(data.items()))

    wb = obj["workbook"]

    sheet_names = list(obj["data"].keys())
    # sheet_names = [k.upper() for k in obj["data"].keys()]

    if len(sheet_names) == 1:

        sheet_name = sheet_names[0]
        df = obj["data"][sheet_name]

        return file_name, wb, sheet_name, df

    else:

        sheets = [
            {
                "sheet_name": sheet_name,
                "data": df
            }
            for sheet_name, df in obj["data"].items()
        ]

        return file_name, wb, sheets,False