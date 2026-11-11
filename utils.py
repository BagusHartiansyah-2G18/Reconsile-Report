import pandas as pd
import re
from pathlib import Path
from copy import copy
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font
import os
from datetime import datetime

from copy import copy
 
import shutil
 



def copy_excel_with_datetime(source_file, destination_folder):

    os.makedirs(destination_folder, exist_ok=True)

    filename = os.path.basename(source_file)
    name, ext = os.path.splitext(filename)

    datetime_str = datetime.now().strftime("%Y%m%d_%H%M%S")

    new_name = f"{name}_{datetime_str}{ext}"

    destination_file = os.path.join(
        destination_folder,
        new_name
    )

    shutil.copy2(source_file, destination_file)

    # print(f"Copied: {destination_file}")

    return destination_file

def split_and_rename_excel(
    input_file,
    output_folder,
    bulan="june",
    tahun="2026"
):

    os.makedirs(output_folder, exist_ok=True)

    wb = load_workbook(input_file)

    for ws in wb.worksheets:

        sheet_name = ws.title.strip()

        # Skip sheet non SAP/SATU
        match = re.match(
            r"^(SAP|SATU)\s*-\s*(\d+)\s*-\s*JKT$",
            sheet_name,
            re.IGNORECASE
        )

        if not match:
            print(f"Skip : {sheet_name}")
            continue

        prefix = match.group(1).upper()
        tanggal = match.group(2)

        new_name = f"{prefix}_{tanggal}_{bulan}_{tahun}"

        new_wb = Workbook()
        new_ws = new_wb.active
        new_ws.title = new_name

        for row in ws.iter_rows(values_only=True):
            new_ws.append(row)

        output_file = os.path.join(
            output_folder,
            f"{new_name}.xlsx"
        )

        new_wb.save(output_file)

        print(f"Created: {output_file}")


def create_excel_from_dict(sheet_name, data, filename):

    os.makedirs(os.path.dirname(filename), exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    if data:

        headers = list(data[0].keys())

        # Header
        for col_idx, header in enumerate(headers, start=1):
            ws.cell(row=1, column=col_idx, value=header)

        # Data
        for row_idx, row_data in enumerate(data, start=2):
            for col_idx, header in enumerate(headers, start=1):
                ws.cell(
                    row=row_idx,
                    column=col_idx,
                    value=row_data.get(header)
                )

    wb.save(filename)

    # print(f"File tersimpan: {filename}")

    return filename
def log(data):

    old_max_cols = pd.get_option("display.max_columns")
    old_width = pd.get_option("display.width")

    try:
        pd.set_option("display.max_columns", None)
        pd.set_option("display.width", None)

        if isinstance(data, pd.DataFrame):
            print(data.to_string(index=False))

        elif isinstance(data, list):
            if not data:
                print("⚠️ List kosong []")
            else:
                print("📦 List Data:")
                for i, item in enumerate(data):
                    print(f"[{i}] → {item}")

        elif isinstance(data, dict):
            print("📁 Dictionary:")
            for k, v in data.items():
                print(f"{k}: {v}")

        else:
            print(data)

    finally:
        pd.set_option("display.max_columns", old_max_cols)
        pd.set_option("display.width", old_width)

bulan_map = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr",
    5: "Mei", 6: "Jun", 7: "Jul", 8: "Agu",
    9: "Sep", 10: "Okt", 11: "Nov", 12: "Des"
}
def loadAndDeleteSheet(file,nmSheets):
    wb = load_workbook(file)
    for i, v in enumerate(nmSheets):
        sheet = wb[v]
        wb.remove(sheet)
    wb.save(file)
def loadAndRenameSheet(file,nmSheets):
    wb = load_workbook(file)
    for i, v in enumerate(nmSheets):
        sheet = wb[v[0]]
        sheet.title = v[1]
    wb.save(file)
def extract_number(x):
    if isinstance(x, str):
        x = sub(r"[^\d.]", "", x)
        return float(x) if x else 0
    return float(x)

def getColIndexByName(df, keyword):

    for idx, col in enumerate(df.columns):

        if keyword.upper() in str(col).upper():
            return idx

    return -1

def copy_cell_full(ws, source_cell, target_cell, value=None):
    """
    Copy semua atribut dari source_cell ke target_cell.

    Parameters
    ----------
    ws : openpyxl worksheet
    source_cell : str
        Contoh: "A1"
    target_cell : str
        Contoh: "D10"
    value : any, optional
        Jika diisi maka value target menggunakan value ini.
        Jika None maka value source ikut dicopy.
    """

    src = ws[source_cell]
    dst = ws[target_cell]

    # value
    dst.value = "" if value is None else value

    # style lengkap
    dst._style = copy(src._style)

    # atribut tambahan
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    # dst.number_format = copy(src.number_format) 
    dst.protection = copy(src.protection)

    # comment
    if src.comment:
        dst.comment = copy(src.comment)

    # hyperlink
    if src.hyperlink:
        dst._hyperlink = copy(src.hyperlink)

    # column width
    ws.column_dimensions[dst.column_letter].width = \
        ws.column_dimensions[src.column_letter].width

    # row height
    ws.row_dimensions[dst.row].height = \
        ws.row_dimensions[src.row].height

def col_to_excel(n):
    result = ""
    while n >= 0:
        result = chr(n % 26 + 65) + result
        n = n // 26 - 1
    return result
def fix_formula_length(price_formula, all_dates, fill=0):
    data = list(price_formula)

    target_len = len(all_dates)

    if len(data) < target_len:
        data += [fill] * (target_len - len(data))
    elif len(data) > target_len:
        data = data[:target_len]
    return data


import os
import re



def copy_sheet_to_workbook(src_ws, dst_wb, new_sheet_name=None):

    dst_ws = dst_wb.create_sheet(
        title=new_sheet_name or src_ws.title
    )

    # Copy cell + style
    for row in src_ws.iter_rows():

        for cell in row:

            new_cell = dst_ws.cell(
                row=cell.row,
                column=cell.column,
                value=cell.value
            )

            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.fill = copy(cell.fill)
                new_cell.border = copy(cell.border)
                new_cell.alignment = copy(cell.alignment)
                new_cell.number_format = copy(cell.number_format)
                new_cell.protection = copy(cell.protection)

    # Copy merged cells
    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))

    # Copy column width
    for col_letter, col_dim in src_ws.column_dimensions.items():

        dst_ws.column_dimensions[col_letter].width = (
            col_dim.width
        )

        dst_ws.column_dimensions[col_letter].hidden = (
            col_dim.hidden
        )

    # Copy row height
    for row_idx, row_dim in src_ws.row_dimensions.items():

        dst_ws.row_dimensions[row_idx].height = (
            row_dim.height
        )

        dst_ws.row_dimensions[row_idx].hidden = (
            row_dim.hidden
        )

    # Freeze pane
    dst_ws.freeze_panes = src_ws.freeze_panes

    return dst_ws
def addSaveExcell(
        results_dict,
        workbook,
        sheet_name,
        title,
        df,
        header=True,
        layout="vertical"
    ):

    if df is None or df.empty:
        return results_dict

    sheet_name = str(sheet_name)[:31]

    if sheet_name not in results_dict:

        results_dict[sheet_name] = {
            "workbook": workbook,
            "tables": []
        }

    results_dict[sheet_name]["tables"].append({
        "title": title,
        "data": df,
        "header": header,
        "layout": layout
    })

    return results_dict



# all_results = addSaveExcell(
#     all_results,
#     wbAtgm,
#     "ATGM DAILY SALE PRICE",
#     "",
#     dAtgm,
#     header=True
# )

# all_results = addSaveExcell(
#     all_results,
#     wbInbound,
#     "INBOUND",
#     "",
#     dInbound,
#     header=True
# )

# results = {}

# addSaveExcell(
#     results,
#     "INBOUND",
#     "Inbound Reconciliation",
#     df_final,
#     header=True
# )

# addSaveExcell(
#     results,
#     "INBOUND",
#     "Inbound Reconciliation",
#     df_final,
#     header=True,
#     layout="horizontal"
# )

# addSaveExcell(
#     results,
#     "INBOUND",
#     "Shipment (ASA-AMNT)",
#     ship,
#     header=True,
#     layout="horizontal"
# )


def write_cell(ws, row, col, value):

    if value is None:
        return

    ws.cell(
        row=row,
        column=col,
        value=value
    )
def createExcell(all_results, filename):

    output_dir = Path("./hasil")
    output_dir.mkdir(parents=True, exist_ok=True)

    output_file = output_dir / f"{filename}-EXP.xlsx"

    wb_target = None

    for sheet_name, obj in all_results.items():

        wb_target = obj["workbook"]
        tables = obj["tables"]

        if sheet_name in wb_target.sheetnames:
            ws = wb_target[sheet_name]
        else:
            ws = wb_target.create_sheet(sheet_name)

        start_row = 1
        start_col = 1
        max_bottom_row = 1

        for item in tables:

            df = item["data"]

            if df is None or df.empty:
                continue

            title = item["title"]
            header = item["header"]
            layout = item.get("layout", "vertical")

            current_row = start_row
            current_col = start_col

            if title:
                ws.cell(
                    row=current_row,
                    column=current_col,
                    value=title
                ).font = Font(bold=True)

                current_row += 1

            if header:

                for c, col_name in enumerate(df.columns):

                    cell = ws.cell(
                        row=current_row,
                        column=current_col + c,
                        value=str(col_name)
                    )

                    cell.font = Font(bold=True)

                current_row += 1

            for r in range(df.shape[0]):

                for c in range(df.shape[1]):

                    ws.cell(
                        row=current_row + r,
                        column=current_col + c,
                        value=df.iat[r, c]
                    )

            table_height = (
                (1 if title else 0)
                + (1 if header else 0)
                + df.shape[0]
            )

            table_width = df.shape[1]

            max_bottom_row = max(
                max_bottom_row,
                start_row + table_height
            )

            if layout.lower() == "horizontal":

                start_col += table_width + 4

            else:

                start_row = max_bottom_row + 3
                start_col = 1

    if wb_target:
        wb_target.save(output_file)

    return str(output_file)
# from re import S,sub

# import xlsxwriter
# import pandas as pd 
# import os
# from openpyxl import Workbook
# from openpyxl.styles import Font 

# from copy import copy

# from openpyxl import load_workbook


# def usd(x): return f"USD {x:,.2f}"
# def idr(x): return f"IDR {x:,.0f}"








# def setHeader(df: pd.DataFrame, keep_colnames=False):
#     temp_df = df.copy()

#     # ambil header jadi row
#     header_row = pd.DataFrame(
#         [temp_df.columns.tolist()],
#         columns=temp_df.columns  # ✅ jaga struktur kolom tetap sama
#     )

#     # gabungkan
#     result = pd.concat([header_row, temp_df], ignore_index=True)

#     # opsi: kalau mau hilangkan nama kolom (biar diexport header=False)
#     if not keep_colnames:
#         result.columns = range(len(result.columns))

#     return result




# def clean_idr(x):
#         return float(sub(r"[^\d.]", "", str(x))) if x else 0

# def fmt_idr(x):
#     return f"IDR ({abs(x):,.0f})" if x < 0 else f"IDR {x:,.0f}"

# def fmt_pct(x):
#     return f"{int(x)}%"

# def readExcel(namaFile):

#     wb = load_workbook(namaFile)

#     all_sheets = pd.read_excel(
#         namaFile,
#         sheet_name=None,
#         engine="openpyxl"
#     )

#     cleaned_sheets = {}

#     for sheet_name, df in all_sheets.items():

#         clean_name = sheet_name.strip()
#         clean_name = " ".join(clean_name.split())

#         df = df.copy()

#         first_col = df.iloc[:, 0].astype(str)

#         header = first_col.str.contains(
#             "Transaction",
#             case=False,
#             na=False
#         )

#         if header.any():
#             idx = df[header].index[0]

#             df.columns = df.iloc[idx]
#             df = df.iloc[idx + 1:].reset_index(drop=True)

#         df.columns = (
#             df.columns
#             .astype(str)
#             .str.strip()
#             .str.upper()
#         )

#         df = df.loc[:, ~df.columns.duplicated()]

#         cleaned_sheets[clean_name] = df

#     return {
#         "data": cleaned_sheets,
#         "workbook": wb
#     }


# def setResultExcell(
#     results_dict,
#     sheet_name,
#     df,
#     header=False,
#     layout="horizontal",
#     worksheet=None
# ):

#     sheet_name = str(sheet_name)[:31]

#     # =========================
#     # CASE 1: LIST (MULTI TABLE)
#     # =========================
#     if isinstance(df, list):

#         tables = [
#             (title, d) for title, d in df
#             if d is not None and not d.empty
#         ]

#         if not tables:
#             print(f"⚠️ Skip: {sheet_name} (all tables empty)")
#             return results_dict

#         results_dict[sheet_name] = {
#             "type": "multi",
#             "tables": tables,
#             "header": header,
#             "layout": layout,
#             "worksheet": worksheet
#         }

#     # =========================
#     # CASE 2: SINGLE DF
#     # =========================
#     elif isinstance(df, pd.DataFrame):

#         if df.empty:
#             print(f"⚠️ Skip: {sheet_name} (empty)")
#             return results_dict

#         results_dict[sheet_name] = {
#             "type": "single",
#             "data": df,
#             "header": header,
#             "layout": layout,
#             "worksheet": worksheet
#         }

#     else:
#         print(f"❌ Invalid data type for {sheet_name}")

#     return results_dict

# def write_cell(ws, row, col, value):

#     cell = ws.cell(row=row, column=col)

#     if pd.isna(value):
#         cell.value = None

#     elif isinstance(value, str) and value.startswith("="):
#         cell.value = value

#     else:
#         cell.value = value


# def createExcell(all_results, filename):

#     output_file = f"{filename}-EXP.xlsx"

#     wb = Workbook()

#     # hapus sheet default
#     wb.remove(wb.active)

#     for sheet, obj in all_results.items():

#         ws = wb.create_sheet(sheet[:31])

#         start_row = 1
#         start_col = 1

#         layout = obj.get("layout", "horizontal")

#         # ===================
#         # MULTI
#         # ===================
#         if obj["type"] == "multi":

#             for title, df in obj["tables"]:

#                 ws.cell(
#                     row=start_row,
#                     column=start_col,
#                     value=title
#                 )

#                 if obj["header"]:

#                     for c, col_name in enumerate(df.columns, start=0):

#                         cell = ws.cell(
#                             row=start_row + 1,
#                             column=start_col + c,
#                             value=col_name
#                         )

#                         cell.font = Font(bold=True)

#                 for r in range(df.shape[0]):

#                     for c in range(df.shape[1]):

#                         row = start_row + 1 + r

#                         if obj["header"]:
#                             row += 1

#                         write_cell(
#                             ws,
#                             row,
#                             start_col + c,
#                             df.iat[r, c]
#                         )

#                 if layout == "horizontal":
#                     start_col += df.shape[1] + 3
#                 else:
#                     start_row += df.shape[0] + 5

#         # ===================
#         # SINGLE
#         # ===================
#         else:

#             df = obj["data"]

#             if obj["header"]:

#                 for c, col_name in enumerate(df.columns):

#                     cell = ws.cell(
#                         row=start_row,
#                         column=start_col + c,
#                         value=col_name
#                     )

#                     cell.font = Font(bold=True)

#             for r in range(df.shape[0]):

#                 for c in range(df.shape[1]):

#                     row = start_row + r

#                     if obj["header"]:
#                         row += 1

#                     write_cell(
#                         ws,
#                         row,
#                         start_col + c,
#                         df.iat[r, c]
#                     )

#     wb.save(output_file)

#     return output_file

# def createExcellFormat(all_results, filename="./hasil/RECONCILIATION"):

#     import pandas as pd

#     output_file = f"{filename}-EXP.xlsx"

#     with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:

#         workbook = writer.book

#         for sheet, obj in all_results.items():

#             worksheet = workbook.add_worksheet(sheet)
#             writer.sheets[sheet] = worksheet

#             start_col = 0
#             start_row = 0

#             layout = obj.get("layout", "horizontal")

#             # ======================
#             # MULTI TABLE
#             # ======================
#             if obj["type"] == "multi":

#                 for title, df in obj["tables"]:

#                     # Title
#                     worksheet.write(start_row, start_col, title)

#                     # Data
#                     for r in range(df.shape[0]):
#                         for c in range(df.shape[1]):

#                             val = df.iat[r, c]
#                             row = start_row + 1 + r
#                             col = start_col + c

#                             # ✅ FORMULA
#                             if isinstance(val, str) and val.startswith("="):
#                                 worksheet.write_formula(row, col, val)

#                             # ✅ NaN / None
#                             elif pd.isna(val):
#                                 worksheet.write_blank(row, col, None)

#                             # ✅ NUMBER
#                             elif isinstance(val, (int, float)):
#                                 if val == float("inf") or val == float("-inf"):
#                                     worksheet.write_blank(row, col, None)
#                                 else:
#                                     worksheet.write_number(row, col, float(val))

#                             # ✅ STRING / TEXT
#                             else:
#                                 worksheet.write(row, col, val)

#                     # Layout
#                     if layout == "horizontal":
#                         start_col += df.shape[1] + 3
#                     else:
#                         start_row += df.shape[0] + 4

#             # ======================
#             # SINGLE TABLE
#             # ======================
#             elif obj["type"] == "single":

#                 df = obj["data"]

#                 for r in range(df.shape[0]):
#                     for c in range(df.shape[1]):

#                         val = df.iat[r, c]
#                         row = start_row + r
#                         col = start_col + c

#                         # ✅ FORMULA
#                         if isinstance(val, str) and val.startswith("="):
#                             worksheet.write_formula(row, col, val)

#                         # ✅ NaN / None
#                         elif pd.isna(val):
#                             worksheet.write_blank(row, col, None)

#                         # ✅ NUMBER
#                         elif isinstance(val, (int, float)):
#                             if val == float("inf") or val == float("-inf"):
#                                 worksheet.write_blank(row, col, None)
#                             else:
#                                 worksheet.write_number(row, col, float(val))

#                         # ✅ STRING
#                         else:
#                             worksheet.write(row, col, val)

#         return output_file



       

#     finally:
#         # kembalikan ke setting awal
#         pd.set_option('display.max_columns', old_max_cols)
#         pd.set_option('display.width', old_width) 


# def clean_nan(df):
#     return df.replace([float("inf"), float("-inf")], 0).fillna("")