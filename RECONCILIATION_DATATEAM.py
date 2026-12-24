
import pandas as pd
import re
from copy import copy
from openpyxl.formula.translate import Translator

from sf import readFile2data,log, addSaveExcell,splitRespData,createExcell,Catgm_daily,col_to_excel,copy_sheet_to_workbook,inbound,getSheetByName,sortNamaFile,loadAndDeleteSheet,loadAndRenameSheet,reValueInbound,copy_cell_full,getTotalPerRewData,copy_range_with_style,reorder_sheets,save_sheet_as_workbook,loadFileValues,txt,eval_formula_check,create_excel_from_dict,split_and_rename_excel,copy_excel_with_datetime
from datetime import datetime
import sys
from openpyxl.utils.dataframe import dataframe_to_rows 
# split_and_rename_excel(
#     input_file="./dataold/04. reconcile - jkt - june 2026 - rand - it.xlsx",
#     output_folder="./dataold/04.reconcile-jkt",
#     bulan="june",
#     tahun="2026"
# )


def createATGM(df_final):
    # set data AGTM ke Format  
    src_ws = wbAtgm[nmsAtgm]
    copy_sheet_to_workbook(
        src_ws,
        wbFormat,
        "DATA-ATGM"
    )
    wsFAtgm = wbFormat["ATGM DAILY SALE PRICE"]
    nmToz = wsFAtgm["D1"].value
    valToz = wsFAtgm["E1"].value 

    
    df_final = df_final[
        df_final.apply(lambda row: sum(v is None for v in row) <= min(len(row) - 2, 5), axis=1)
    ]
    rows_per_section = 7
    if len(df_final) % rows_per_section != 0:
        raise ValueError(
            f"ATGM rows do not form complete {rows_per_section}-row gram sections."
        )

    section_count = len(df_final) // rows_per_section
    gram_values = []
    for section_idx in range(section_count):
        gram_row = df_final.iloc[section_idx * rows_per_section + 1, 1:]
        section_grams = pd.to_numeric(gram_row, errors="coerce").dropna().unique()
        if len(section_grams) != 1:
            raise ValueError(
                f"ATGM section {section_idx + 1} must contain exactly one gram value."
            )
        gram_values.append(float(section_grams[0]))

    template_title_rows = sorted(
        merged_range.min_row
        for merged_range in wsFAtgm.merged_cells.ranges
        if merged_range.min_col == 1 and merged_range.max_col == 2
    )
    if not template_title_rows:
        raise ValueError("ATGM template has no merged gram section headers.")

    template_section_count = len(template_title_rows)
    tampInd=0
    for idx, row in enumerate(df_final.itertuples(index=False)):
        for col_idx, value in enumerate(row):
            if col_idx<1:
                continue
            if idx % rows_per_section == 0 and col_idx == 1:
                section_idx = idx // rows_per_section
                title_row = 1 + 9 * section_idx
                nrow = 2 + 2 * section_idx
                gram = gram_values[section_idx]
                title = f"{gram:g} Grams (Transactions)"

                if section_idx < template_section_count:
                    wsFAtgm[f"A{title_row}"] = title
                else:
                    source_title_row = template_title_rows[-1]
                    copy_cell_full(
                        wsFAtgm,
                        f"A{source_title_row}",
                        f"A{title_row}",
                        title
                    )
                    wsFAtgm.merge_cells(
                        start_row=title_row,
                        start_column=1,
                        end_row=title_row,
                        end_column=2
                    )
                    wsFAtgm.row_dimensions[title_row].height = (
                        wsFAtgm.row_dimensions[source_title_row].height
                    )
                    for row_offset in range(1, rows_per_section + 1):
                        wsFAtgm.row_dimensions[title_row + row_offset].height = (
                            wsFAtgm.row_dimensions[source_title_row + row_offset].height
                        )
                        source_label = f"A{source_title_row + row_offset}"
                        target_label = f"A{title_row + row_offset}"
                        copy_cell_full(
                            wsFAtgm,
                            source_label,
                            target_label,
                            wsFAtgm[source_label].value
                        )
            # log([f"{col_to_excel(col_idx)}{idx+nrow}",value])
            
            barisTarget = idx+nrow
            colomTarget = col_to_excel(col_idx)
            colomTotal = col_to_excel(col_idx+1)
            colomAverage = col_to_excel(col_idx+2)
            target = f"{colomTarget}{barisTarget}"
            section_idx = idx // rows_per_section
            source_row = barisTarget
            if section_idx >= template_section_count:
                source_row = template_title_rows[-1] + 1 + (idx % rows_per_section)
            source = f"{col_to_excel(col_idx-1)}{source_row}"

            copy_cell_full(
                wsFAtgm,
                source,
                target,
                value
            )

            if(col_idx == (len(row)-1)): 
                if idx % rows_per_section == 0:
                    copy_cell_full(
                        wsFAtgm,
                        source,
                        f"{colomTotal}{barisTarget}",
                        "Total"
                    )
                    copy_cell_full(
                        wsFAtgm,
                        source,
                        f"{colomAverage}{barisTarget}",
                        "Average"
                    )
                    tampInd = 2
                else: 
                    copy_cell_full(
                        wsFAtgm,
                        source,
                        f"{colomTotal}{barisTarget}",
                        getTotalPerRewData(barisTarget, colomTarget, "B", ("AVERAGE" if tampInd > 0 and tampInd < 2 else "SUM"))
                    )
                    tampInd-=1
                    colomSummary = col_to_excel(col_idx + 2)
                    copy_cell_full(
                        wsFAtgm,
                        source,
                        f"{colomSummary}{barisTarget}",
                        getTotalPerRewData(
                            barisTarget,
                            colomTarget,
                            "B",
                            "AVERAGE"
                        )
                    )
             # wsFAtgm[f"{col_to_excel(col_idx)}{idx+nrow}"]=value
        # break

    for section_idx in range(section_count, template_section_count):
        title_row = template_title_rows[section_idx]
        wsFAtgm[f"A{title_row}"] = None
        for row_num in range(title_row + 1, title_row + 8):
            for col_num in range(1, wsFAtgm.max_column + 1):
                wsFAtgm.cell(row=row_num, column=col_num).value = None
 
def align_inbound_grams(ws, grams, sync_detail_table):
    gram_header_rows = [
        row_num
        for row_num in range(1, ws.max_row + 1)
        if str(ws.cell(row_num, 2).value or "").strip().lower() == "gold weight (gram)"
    ]
    if len(gram_header_rows) < 2:
        raise ValueError(f"{ws.title} is missing one of its gram table headers.")

    main_header_row, detail_header_row = gram_header_rows[:2]
    main_total_row = next(
        (
            row_num
            for row_num in range(main_header_row + 1, detail_header_row)
            if str(ws.cell(row_num, 2).value or "").strip().upper() == "TOTAL"
        ),
        None
    )
    if main_total_row is None:
        raise ValueError(f"{ws.title} is missing the main gram total row.")

    main_start_row = main_header_row + 2
    main_gram_rows = {
        float(ws.cell(row_num, 2).value): row_num
        for row_num in range(main_start_row, main_total_row)
        if isinstance(ws.cell(row_num, 2).value, (int, float))
    }
    if not main_gram_rows:
        raise ValueError(f"{ws.title} has no numeric grams in its main table.")

    missing_inbound_grams = sorted(set(grams) - set(main_gram_rows))
    if missing_inbound_grams:
        print(
            "INFO: Gram berikut tidak ditemukan pada input INBOUND dan ditambahkan "
            f"dengan nilai awal 0: {missing_inbound_grams}"
        )

    def snapshot_row(row_num):
        return [
            {
                "value": ws.cell(row_num, col_num).value,
                "style": copy(ws.cell(row_num, col_num)._style),
            }
            for col_num in range(2, ws.max_column + 1)
        ]

    main_snapshots = {
        gram: snapshot_row(row_num)
        for gram, row_num in main_gram_rows.items()
    }
    main_style = main_snapshots[next(iter(main_snapshots))]
    main_total_snapshot = snapshot_row(main_total_row)

    normalized_grams = sorted({float(gram) for gram in grams})
    new_main_total_row = main_start_row + len(normalized_grams)
    if new_main_total_row >= detail_header_row:
        rows_to_insert = new_main_total_row - detail_header_row + 1
        ws.insert_rows(detail_header_row, rows_to_insert)
        detail_header_row += rows_to_insert

    main_row_by_gram = {}
    for idx, gram in enumerate(normalized_grams):
        target_row = main_start_row + idx
        source_row = main_gram_rows.get(gram)
        source_snapshot = main_snapshots.get(gram, main_style)
        main_row_by_gram[gram] = target_row
        ws.row_dimensions[target_row].height = (
            ws.row_dimensions[source_row].height if source_row else ws.row_dimensions[main_start_row].height
        )
        ws.cell(target_row, 2)._style = copy(source_snapshot[0]["style"])
        ws.cell(target_row, 2).value = gram

        for col_num, snapshot in enumerate(source_snapshot, start=2):
            if col_num == 2:
                continue
            cell = ws.cell(target_row, col_num)
            cell._style = copy(snapshot["style"])
            value = snapshot["value"]
            if isinstance(value, str) and value.startswith("="):
                value = normalize_inbound_self_sheet_references(value)
                origin_row = source_row if source_row else next(iter(main_gram_rows.values()))
                origin = ws.cell(origin_row, col_num).coordinate
                value = Translator(value, origin=origin).translate_formula(cell.coordinate)
            elif source_row is None and isinstance(value, (int, float)):
                value = 0
            cell.value = value

    new_main_total_row = main_start_row + len(normalized_grams)
    for col_num, snapshot in enumerate(main_total_snapshot, start=2):
        cell = ws.cell(new_main_total_row, col_num)
        cell._style = copy(snapshot["style"])
        value = snapshot["value"]
        if col_num == 2:
            cell.value = value or "TOTAL"
        elif isinstance(value, str) and value.startswith("="):
            letter = col_to_excel(col_num - 1)
            cell.value = f"=SUM({letter}{main_start_row}:{letter}{new_main_total_row - 1})"
        else:
            cell.value = value

    for row_num in range(new_main_total_row + 1, max(main_total_row, new_main_total_row) + 1):
        if row_num == detail_header_row:
            continue
        for col_num in range(2, ws.max_column + 1):
            ws.cell(row_num, col_num).value = None

    if not sync_detail_table:
        return main_row_by_gram

    detail_header_row = next(
        (
            row_num
            for row_num in range(main_header_row + 1, ws.max_row + 1)
            if str(ws.cell(row_num, 2).value or "").strip().lower() == "gold weight (gram)"
            and row_num != main_header_row
        ),
        None
    )
    if detail_header_row is None:
        raise ValueError(f"{ws.title} is missing its second gram table header.")
    detail_total_row = next(
        (
            row_num
            for row_num in range(detail_header_row + 1, ws.max_row + 1)
            if str(ws.cell(row_num, 2).value or "").strip().upper() == "TOTAL (GRAM)"
        ),
        None
    )
    detail_kg_row = next(
        (
            row_num
            for row_num in range(detail_header_row + 1, ws.max_row + 1)
            if str(ws.cell(row_num, 2).value or "").strip().upper() == "TOTAL (KG)"
        ),
        None
    )
    if detail_total_row is None or detail_kg_row is None:
        raise ValueError(f"{ws.title} is missing its detail gram or kilogram total rows.")

    detail_start_row = detail_header_row + 1
    detail_gram_rows = {
        float(ws.cell(row_num, 2).value): row_num
        for row_num in range(detail_start_row, detail_total_row)
        if isinstance(ws.cell(row_num, 2).value, (int, float))
    }
    detail_snapshots = {
        gram: snapshot_row(row_num)
        for gram, row_num in detail_gram_rows.items()
    }
    detail_style = detail_snapshots[next(iter(detail_snapshots))]
    total_snapshot = snapshot_row(detail_total_row)
    kg_snapshot = snapshot_row(detail_kg_row)
    new_detail_total_row = detail_start_row + len(normalized_grams)
    new_detail_kg_row = new_detail_total_row + 1

    rows_below_kg = [
        row_num
        for row_num in range(detail_kg_row + 1, ws.max_row + 1)
        if any(ws.cell(row_num, col_num).value is not None for col_num in range(2, ws.max_column + 1))
    ]
    if new_detail_kg_row > detail_kg_row and rows_below_kg:
        ws.insert_rows(detail_kg_row + 1, new_detail_kg_row - detail_kg_row)
        new_detail_total_row += new_detail_kg_row - detail_kg_row
        new_detail_kg_row += new_detail_kg_row - detail_kg_row

    detail_value_cols = []
    for col_num in range(3, ws.max_column + 1):
        if ws.cell(detail_header_row, col_num).value is None:
            break
        detail_value_cols.append(col_num)

    for idx, gram in enumerate(normalized_grams):
        target_row = detail_start_row + idx
        source_row = detail_gram_rows.get(gram)
        source_snapshot = detail_snapshots.get(gram, detail_style)
        ws.cell(target_row, 2)._style = copy(source_snapshot[0]["style"])
        ws.cell(target_row, 2).value = gram
        for col_num in range(3, ws.max_column + 1):
            snapshot = source_snapshot[col_num - 2]
            cell = ws.cell(target_row, col_num)
            cell._style = copy(snapshot["style"])
            if col_num in detail_value_cols:
                main_row = main_row_by_gram[gram]
                letter = col_to_excel(col_num - 1)
                cell.value = f"={letter}{main_row}*B{target_row}"
            else:
                cell.value = None

    last_detail_row = detail_start_row + len(normalized_grams) - 1
    for col_num in range(2, ws.max_column + 1):
        cell = ws.cell(last_detail_row, col_num)
        if col_num == 2:
            continue
        if col_num not in detail_value_cols:
            cell.value = "TOTAL" if col_num == len(detail_value_cols) + 3 else None

    for col_num, snapshot in enumerate(total_snapshot, start=2):
        cell = ws.cell(new_detail_total_row, col_num)
        cell._style = copy(snapshot["style"])
        if col_num == 2:
            cell.value = "TOTAL (gram)"
        elif col_num in detail_value_cols:
            letter = col_to_excel(col_num - 1)
            cell.value = f"=SUM({letter}{detail_start_row}:{letter}{last_detail_row})"
        elif col_num == len(detail_value_cols) + 3:
            first_col = col_to_excel(2)
            last_col = col_to_excel(len(detail_value_cols) + 1)
            cell.value = f"=SUM({first_col}{new_detail_total_row}:{last_col}{new_detail_total_row})"
        else:
            cell.value = None

    for col_num, snapshot in enumerate(kg_snapshot, start=2):
        cell = ws.cell(new_detail_kg_row, col_num)
        cell._style = copy(snapshot["style"])
        if col_num == 2:
            cell.value = "TOTAL (kg)"
        elif col_num in detail_value_cols:
            letter = col_to_excel(col_num - 1)
            cell.value = f"={letter}{new_detail_total_row}/1000"
        elif col_num == len(detail_value_cols) + 3:
            first_col = col_to_excel(2)
            last_col = col_to_excel(len(detail_value_cols) + 1)
            cell.value = f"=SUM({first_col}{new_detail_kg_row}:{last_col}{new_detail_kg_row})"
        else:
            cell.value = None
    for row_num in range(new_detail_kg_row + 1, max(detail_kg_row, new_detail_kg_row) + 1):
        for col_num in range(2, ws.max_column + 1):
            ws.cell(row_num, col_num).value = None
    return main_row_by_gram


def inboundShipmen(wsInboundP):
    cols = 2
    main_total_row = next(
        (
            row_num
            for row_num in range(1, wsInboundP.max_row + 1)
            if str(wsInboundP.cell(row_num, 2).value or "").strip().upper() == "TOTAL"
        ),
        None
    )
    if main_total_row is None:
        raise ValueError("INBOUNDSHIP worksheet is missing its main gram total row.")
    main_header_row = next(
        (
            row_num
            for row_num in range(main_total_row + 1, wsInboundP.max_row + 1)
            if str(wsInboundP.cell(row_num, 2).value or "").strip().lower()
            == "gold weight (gram)"
        ),
        None
    )
    if main_header_row is None:
        raise ValueError("INBOUNDSHIP worksheet is missing its shipment gram header.")
    row = main_header_row
    rowASA = row + 15
    quantity_row = rowASA + 2
    template_ship_col = cols + 1
    shipment_date = wsInboundP.cell(rowASA + 1, template_ship_col).value
    toz_per_kg = wsInboundP.cell(rowASA + 3, template_ship_col).value
    price_per_toz = wsInboundP.cell(rowASA + 5, template_ship_col).value
    usd_idr = wsInboundP.cell(rowASA + 7, template_ship_col).value
    if any(value is None for value in (toz_per_kg, price_per_toz, usd_idr)):
        raise ValueError("INBOUNDSHIP template is missing conversion, price, or exchange-rate values.")
    start = 0
    startRowDt = 6
    gram_rows = []
    for row_num in range(7, wsInboundP.max_row + 1):
        value = wsInboundP.cell(row_num, 2).value
        if isinstance(value, str) and value.strip().upper().startswith("TOTAL"):
            break
        if isinstance(value, (int, float)):
            gram_rows.append(row_num)
    gram_count = len(gram_rows)
    if not gram_count:
        raise ValueError("INBOUND worksheet has no numeric gram rows.")

    total_row = row + gram_count + 1
    kg_row = total_row + 1
    max_data_row = row + 8
    template_total_row = row + 9
    template_kg_row = row + 10
    total_label = wsInboundP.cell(template_total_row, cols).value
    kg_label = wsInboundP.cell(template_kg_row, cols).value
    if not total_label or not kg_label:
        raise ValueError("INBOUNDSHIP template is missing its gram or kilogram total labels.")
    if kg_row != template_kg_row:
        for col_num in range(2, wsInboundP.max_column + 1):
            copy_cell_full(
                wsInboundP,
                f"{col_to_excel(col_num - 1)}{template_kg_row}",
                f"{col_to_excel(col_num - 1)}{kg_row}",
                ""
            )
    if total_row != template_total_row:
        for col_num in range(2, wsInboundP.max_column + 1):
            copy_cell_full(
                wsInboundP,
                f"{col_to_excel(col_num - 1)}{template_total_row}",
                f"{col_to_excel(col_num - 1)}{total_row}",
                ""
            )
    if gram_count > 8:
        for idx in range(gram_count - 1, 7, -1):
            target_row = row + 1 + idx
            for col_num in range(2, wsInboundP.max_column + 1):
                copy_cell_full(
                    wsInboundP,
                    f"{col_to_excel(col_num - 1)}{max_data_row}",
                    f"{col_to_excel(col_num - 1)}{target_row}",
                    ""
                )
    wsInboundP.cell(total_row, cols, total_label)
    wsInboundP.cell(kg_row, cols, kg_label)

    for idx, ship_name in ships.items(): 
        source = f"{col_to_excel(cols)}{row}"
        target = f"{col_to_excel(cols+start)}{row}" 
        copy_cell_full(
            wsInboundP,
            source,
            target,
            ship_name
        )

        source = f"{col_to_excel(cols)}{rowASA}"
        target = f"{col_to_excel(cols+start)}{rowASA}" 
        copy_cell_full(
            wsInboundP,
            source,
            target,
            ship_name
        )
        ship_col = cols + start
        ship_letter = col_to_excel(ship_col)
        shipment_values = {
            rowASA + 1: shipment_date if start == 0 else None,
            quantity_row: f"={ship_letter}{kg_row}",
            rowASA + 3: toz_per_kg,
            rowASA + 4: f"=ROUND({ship_letter}{quantity_row}*{ship_letter}{rowASA + 3},3)",
            rowASA + 5: price_per_toz,
            rowASA + 6: f"=ROUND({ship_letter}{rowASA + 4}*{ship_letter}{rowASA + 5},2)",
            rowASA + 7: usd_idr,
            rowASA + 8: f"={ship_letter}{rowASA + 6}*{ship_letter}{rowASA + 7}",
        }
        for detail_row, value in shipment_values.items():
            copy_cell_full(
                wsInboundP,
                f"{col_to_excel(template_ship_col)}{detail_row}",
                f"{ship_letter}{detail_row}",
                value
            )
        for gram_idx, source_row in enumerate(gram_rows):
            detail_row = row + 1 + gram_idx
            wsInboundP.cell(detail_row, 2).value = wsInboundP.cell(source_row, 2).value
            source = f"{col_to_excel(cols)}{detail_row}"
            target = f"{col_to_excel(cols+start)}{detail_row}"
            copy_cell_full(
                wsInboundP,
                source,
                target,
                f"={col_to_excel(idx)}{source_row}*{col_to_excel(cols-1)}{detail_row}"
            )

        source = f"{col_to_excel(cols)}{total_row}"
        target = f"{col_to_excel(cols+start)}{total_row}"
        copy_cell_full(
            wsInboundP,
            source,
            target,
            f"=SUM({col_to_excel(cols+start)}{row+1}:{col_to_excel(cols+start)}{total_row-1})"
        )

        target = f"{col_to_excel(cols+start)}{kg_row}"
        copy_cell_full(
            wsInboundP,
            f"{col_to_excel(cols)}{kg_row}",
            target,
            f"={col_to_excel(cols+start)}{total_row}/1000"
        )

        for row_num in range(kg_row + 1, template_kg_row + 1):
            for col_num in range(cols, wsInboundP.max_column + 1):
                wsInboundP.cell(row=row_num, column=col_num).value = None

        start+=1

        if(start == len(ships)):
            source = f"{col_to_excel(cols)}{row}"
            target = f"{col_to_excel(cols+start)}{row}" 
            copy_cell_full(
                wsInboundP,
                source,
                target,
                "Total"
            )
        
            #Shipment (ASA-AMNT)
            source = f"{col_to_excel(cols)}{rowASA}"
            target = f"{col_to_excel(cols+start)}{rowASA}" 
            copy_cell_full(
                wsInboundP,
                source,
                target,
                "Total"
            )
            #end
            rows = total_row
            source = f"{col_to_excel(cols)}{rows}"
            target = f"{col_to_excel(cols+start)}{rows}" 
            copy_cell_full(
                wsInboundP,
                source,
                target,
                f"=sum({col_to_excel(cols)}{rows} : {col_to_excel(cols+start-1)}{rows})"
            )
            target = f"{col_to_excel(cols+start)}{kg_row}"
            copy_cell_full(
                wsInboundP,
                f"{col_to_excel(cols)}{kg_row}",
                target,
                f"=SUM({col_to_excel(cols)}{kg_row}:{col_to_excel(cols+start-1)}{kg_row})"
            )
            copy_cell_full(
                wsInboundP,
                f"{col_to_excel(cols)}{quantity_row}",
                f"{col_to_excel(cols+start)}{quantity_row}",
                f"=SUM({col_to_excel(cols)}{quantity_row}:{col_to_excel(cols+start-1)}{quantity_row})"
            )
        
            rows =rowASA+8
            source = f"{col_to_excel(cols)}{rows}"
            target = f"{col_to_excel(cols+start)}{rows}" 
            copy_cell_full(
                wsInboundP,
                source,
                target,
                f"=sum({col_to_excel(cols)}{rows} : {col_to_excel(cols+start-1)}{rows})"
            )


def clean_buyer_name(val):
    """Strip surrounding whitespace and double quotes from buyer names."""
    if pd.isna(val) or val is None:
        return val
    return str(val).strip().strip('"').strip()


def sort_sap_dataframe(df):
    if df is None or df.empty:
        return df
    # Kolom C (index 2): Customer Reference / Order Num
    order_series = df.iloc[:, 2]
    mask = order_series.notna() & (order_series.astype(str).str.strip() != "")
    valid_df = df[mask].copy()
    if valid_df.empty:
        return valid_df

    # Kolom K (index 10): Sold to Party Name
    if valid_df.shape[1] > 10:
        valid_df.iloc[:, 10] = valid_df.iloc[:, 10].apply(clean_buyer_name)

    sort_cols = ["_sort_order"]
    valid_df["_sort_order"] = valid_df.iloc[:, 2].astype(str)

    if valid_df.shape[1] > 37:
        valid_df["_sort_qty"] = pd.to_numeric(
            valid_df.iloc[:, 37].astype(str).str.replace(",", "."), 
            errors="coerce"
        ).fillna(0)
        sort_cols.append("_sort_qty")
    if valid_df.shape[1] > 35:
        valid_df["_sort_price"] = pd.to_numeric(
            valid_df.iloc[:, 35].astype(str).str.replace(",", "."), 
            errors="coerce"
        ).fillna(0)
        sort_cols.append("_sort_price")
        
    valid_df = valid_df.sort_values(by=sort_cols).reset_index(drop=True)
    drop_cols = [c for c in ["_sort_order", "_sort_qty", "_sort_price"] if c in valid_df.columns]
    return valid_df.drop(columns=drop_cols)


def sort_satu_dataframe(df):
    if df is None or len(df) <= 3:
        return df
    meta = df.iloc[:3].copy()
    data_rows = df.iloc[3:].copy()
    
    # Kolom H (index 7): Order Num
    order_series = data_rows.iloc[:, 7]
    mask = order_series.notna() & (order_series.astype(str).str.strip() != "")
    data_rows = data_rows[mask].copy()
    if data_rows.empty:
        return pd.concat([meta, data_rows], ignore_index=True)

    # Kolom C (index 2): Buyer Name
    if data_rows.shape[1] > 2:
        data_rows.iloc[:, 2] = data_rows.iloc[:, 2].apply(clean_buyer_name)

    sort_cols = ["_sort_order"]
    data_rows["_sort_order"] = data_rows.iloc[:, 7].astype(str)

    # Kolom K (index 10): Gramation
    if data_rows.shape[1] > 10:
        data_rows["_sort_gram"] = pd.to_numeric(
            data_rows.iloc[:, 10].astype(str).str.replace(",", "."), 
            errors="coerce"
        ).fillna(0)
        sort_cols.append("_sort_gram")

    # Kolom N (index 13): Price
    if data_rows.shape[1] > 13:
        data_rows["_sort_price"] = pd.to_numeric(
            data_rows.iloc[:, 13].astype(str).str.replace(",", "."), 
            errors="coerce"
        ).fillna(0)
        sort_cols.append("_sort_price")
        
    data_rows = data_rows.sort_values(by=sort_cols).reset_index(drop=True)
    drop_cols = [c for c in ["_sort_order", "_sort_gram", "_sort_price"] if c in data_rows.columns]
    data_rows = data_rows.drop(columns=drop_cols)
    
    return pd.concat([meta, data_rows], ignore_index=True)


def generateSapSatu(sheetFormat, data, attr,pusat):

    nmSatuFile = attr[0]
    indS = attr[1]  # contoh [1,2]
    indE = attr[2]
    atgmd =attr[3]
    indTglFile =attr[4]

    newNmSheets = sheetFormat
    dkolom = [3, 4, 5, 6]
    if(sheetFormat=="SATU"):
        newNmSheets = f"{sheetFormat}SIT"
        if(pusat):
            dkolom = [1, 2, 3, 4]
            newNmSheets = f"{sheetFormat}SAT"
    
    source_ws = wbFormat[newNmSheets]
    new_ws = wbFormat.copy_worksheet(source_ws)
    new_ws.title = nmSatuFile

    
    
    nmFileSAP = f"='{nmSatuFile.replace('SATU', 'SAP')}'!"
    # log(nmFileSAP)
    dvalue = [
        ["C", "K"],
        ["K", "E"],
        ["AL", "N"],
        ["AJ", "Q"]
    ]
    dvaluePusat = [
        ["C", "H"],
        ["K", "C"],
        ["AL", "K"],
        ["AJ", "N"]
    ]

    dvalueChecked = [
        ["N", "Q"],
        ["K", "N"]
    ]

    dins = [2, 5]


    dt = data.values
    if(sheetFormat == "SATU"):
        dt=data.values[3:] 
    # isi data dataframe 
    for row_idx, row in enumerate(dt): 
        excel_row = row_idx + indS[1] 
        for col_idx, value in enumerate(row):

            excel_col = col_idx + indS[0] 
            if(sheetFormat == "SATU" and col_idx<16):
                # new_ws[
                #     f"{col_to_excel(excel_col)}{excel_row}"
                # ] = value
                copy_cell_full(
                    ws=new_ws,
                    source_cell=f"{col_to_excel(excel_col)}5",
                    target_cell=f"{col_to_excel(excel_col)}{excel_row}",
                    value=value
                )
            elif sheetFormat != "SATU" :
                # new_ws[
                #     f"{col_to_excel(excel_col)}{excel_row}"
                # ] = value
                copy_cell_full(
                    ws=new_ws,
                    source_cell=f"{col_to_excel(excel_col)}2",
                    target_cell=f"{col_to_excel(excel_col)}{excel_row}",
                    value=value
                )

        # tambahan formula SATU checked
        if sheetFormat == "SATU": 
            if len(atgmd)==0: # =0 karena untuk check 4 point SAP DAN SATU
                dvalueReal = dvalue
                if pusat :
                    dvalueReal = dvaluePusat

                for ik, vk in enumerate(dkolom): 
                    # target_col = len(data.columns) + vk 
                    target_col = 17 + vk 

                    # log([f"{col_to_excel(target_col)}{excel_row}", f"{nmFileSAP}{dvalueReal[ik][0]}{dins[0]+row_idx}"
                    #     f"={dvalueReal[ik][1]}{dins[1]+row_idx}"])
                    
                    new_ws[
                        f"{col_to_excel(target_col)}{excel_row}"
                    ] = (
                        f"{nmFileSAP}{dvalueReal[ik][0]}{dins[0]+row_idx}"
                        f"={dvalueReal[ik][1]}{dins[1]+row_idx}"
                    )
        
            # GET Harga ATGM Sesuai Tanggal
            if row_idx==0 and len(atgmd)>0: # harus >0 karena untuk pencocokan harganya dari DATA ATGM
                target_col = len(data.columns) + dkolom[len(dkolom)-1] + 2
                dsiteColCheck = dvalueChecked[0]
                if pusat :
                    dsiteColCheck = dvalueChecked[1]
                
                try:
                    atgm_values = atgmd[indTglFile+1]
                except (IndexError, KeyError, TypeError) as e:
                    log([
                        "Err",
                        "data atgm tidak sesuai dengan tgl SAP SATU",
                        str(e),
                        f"indTglFile+1={indTglFile+1}"
                    ])
                    atgm_values = []

                for ilop, atgm_row in enumerate(range(3, len(atgm_values), 8)):
                    log(["Bagus H",atgmd,indTglFile,ilop])
                    
                    try:
                        new_ws[ #Price
                            f"{col_to_excel(target_col)}{excel_row+ilop}"
                        ] = atgm_values[atgm_row]
                    
                    except Exception as e:
                        log([
                            "Err",
                            "data atgm tidak sesuai dengan tgl SAP SATU",
                            str(e),
                            f"indTglFile+1={indTglFile+1}",
                            f"atgmBaris={atgm_row}"
                        ]) 
        # break
    # save_sheet_as_workbook(sheet=new_ws,filename=f"./data/ok-{nmSatuFile}.xlsx") 
    return []

def configure_satu_gram_summary(ws, grams):
    gram_col = next(
        (cell.column for cell in ws[4] if str(cell.value).strip().lower() == "gram"),
        None
    )
    type_col = next(
        (cell.column for cell in ws[4] if str(cell.value).strip().lower() == "type"),
        None
    )
    data_price_col = next(
        (
            cell.column
            for cell in ws[4][:type_col - 1] if str(cell.value).strip().lower() == "price"
        ),
        None
    )
    if None in (gram_col, type_col, data_price_col) or data_price_col < gram_col:
        raise ValueError(f"{ws.title} is missing the Gram, Type, or Price column.")

    count_col = type_col + 1
    sale_col = type_col + 2
    lookup_col = type_col - 1
    old_total_row = next(
        (
            row_num
            for row_num in range(5, ws.max_row + 1)
            if str(ws.cell(row_num, type_col).value).strip().upper() == "TOTAL"
        ),
        None
    )
    old_check_row = next(
        (
            row_num
            for row_num in range(5, ws.max_row + 1)
            if str(ws.cell(row_num, type_col).value).strip().lower() == "check price"
        ),
        None
    )
    if old_total_row is None or old_check_row is None:
        raise ValueError(f"{ws.title} is missing its gram total or price check section.")

    first_gram_row = 5
    total_row = first_gram_row + len(grams)
    check_header_row = max(old_check_row, total_row + 2)
    old_gram_count = old_total_row - first_gram_row

    if check_header_row != old_check_row:
        for row_offset in range(1, old_gram_count + 1):
            source_row = old_check_row + row_offset
            target_row = check_header_row + row_offset
            for col_num in (lookup_col, type_col):
                copy_cell_full(
                    ws,
                    f"{col_to_excel(col_num - 1)}{source_row}",
                    f"{col_to_excel(col_num - 1)}{target_row}",
                    ""
                )
        for col_num in (lookup_col, type_col):
            copy_cell_full(
                ws,
                f"{col_to_excel(col_num - 1)}{old_check_row}",
                f"{col_to_excel(col_num - 1)}{check_header_row}",
                ""
            )
            ws.cell(old_check_row, col_num).value = None

    style_row = old_total_row - 1
    if total_row != old_total_row:
        for col_num in range(type_col, sale_col + 1):
            copy_cell_full(
            ws,
            f"{col_to_excel(col_num - 1)}{old_total_row}",
            f"{col_to_excel(col_num - 1)}{total_row}",
            ""
            )

    for idx, gram in enumerate(grams):
        row_num = first_gram_row + idx
        if idx >= old_gram_count:
            for col_num in range(type_col, sale_col + 1):
                copy_cell_full(
                    ws,
                    f"{col_to_excel(col_num - 1)}{style_row}",
                    f"{col_to_excel(col_num - 1)}{row_num}",
                    ""
                )
        ws.cell(row_num, type_col, gram)
        ws.cell(row_num, count_col, f"=COUNTIF(${col_to_excel(gram_col - 1)}:${col_to_excel(gram_col - 1)},{gram:g})")
        ws.cell(row_num, sale_col, f"={col_to_excel(count_col - 1)}{row_num}*{col_to_excel(lookup_col - 1)}{row_num}")

    ws.cell(total_row, type_col, "TOTAL")
    first_letter = col_to_excel(count_col - 1)
    last_letter = col_to_excel(count_col - 1)
    sale_letter = col_to_excel(sale_col - 1)
    ws.cell(total_row, count_col, f"=SUM({first_letter}{first_gram_row}:{last_letter}{total_row - 1})")
    ws.cell(total_row, sale_col, f"=SUM({sale_letter}{first_gram_row}:{sale_letter}{total_row - 1})")

    for row_num in range(total_row + 1, old_total_row + 1):
        for col_num in range(type_col, sale_col + 1):
            ws.cell(row_num, col_num).value = None

    ws.cell(check_header_row, lookup_col, "Vlook")
    ws.cell(check_header_row, type_col, "Check Price")
    lookup_range = (
        f"${col_to_excel(gram_col - 1)}:${col_to_excel(data_price_col - 1)}"
    )
    lookup_index = data_price_col - gram_col + 1
    for idx, gram in enumerate(grams):
        source_row = first_gram_row + idx
        check_row = check_header_row + idx + 1
        if idx >= old_gram_count:
            style_check_row = old_check_row + old_gram_count
            for col_num in (lookup_col, type_col):
                copy_cell_full(
                    ws,
                    f"{col_to_excel(col_num - 1)}{style_check_row}",
                    f"{col_to_excel(col_num - 1)}{check_row}",
                    ""
                )
        ws.cell(
            check_row,
            lookup_col,
            f"=VLOOKUP({col_to_excel(type_col - 1)}{source_row},{lookup_range},{lookup_index},FALSE)"
        )
        ws.cell(
            check_row,
            type_col,
            f"={col_to_excel(lookup_col - 1)}{check_row}={col_to_excel(lookup_col - 1)}{source_row}"
        )

    for row_num in range(check_header_row + len(grams) + 1, ws.max_row + 1):
        if row_num <= total_row:
            continue
        for col_num in (lookup_col, type_col):
            ws.cell(row_num, col_num).value = None


def normalize_inbound_self_sheet_references(formula):
    return re.sub(
        r"(?:'(?:[^']*\])?INBOUND'|(?:\[[^\]]+\])?INBOUND)!",
        "",
        formula,
        flags=re.IGNORECASE
    )


def remove_inbound_self_sheet_references(ws):
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = normalize_inbound_self_sheet_references(cell.value)


def generateSummary(datgm, grams, report_period):
    summary_name = "SUMMARYSHIP" if shipmen else "SUMMARYNOTSHIP"
    ws_template = wbFormat[summary_name]
    summary = wbFormat.copy_worksheet(ws_template)
    summary.title = "SUMMARY"
    for cell in summary[2]:
        title = str(cell.value or "")
        if title.upper().startswith("RECONCILIATION -"):
            cell.value = f"{title.rsplit(' - ', 1)[0]} - {report_period}"
    grams = sorted({float(gram) for gram in grams})

    source_inbound_ws = wbFormat["INBOUND"]
    gram_col = None
    expected_sales_col = None
    for row in source_inbound_ws.iter_rows():
        for cell in row:
            label = str(cell.value or "").strip().lower()
            if label.startswith("gold weight"):
                gram_col = cell.column
            elif "expected sales" in label:
                expected_sales_col = cell.column
    if gram_col is None or expected_sales_col is None:
        raise ValueError("INBOUND is missing Gold Weight or Expected Sales columns.")

    inbound_header_row = next(
        (
            row_num
            for row_num in range(1, source_inbound_ws.max_row + 1)
            if str(source_inbound_ws.cell(row_num, gram_col).value or "").strip().lower()
            == "gold weight (gram)"
        ),
        None
    )
    if inbound_header_row is None:
        raise ValueError("INBOUND is missing its main gram table header.")
    inbound_total_row = next(
        (
            row_num
            for row_num in range(inbound_header_row + 1, source_inbound_ws.max_row + 1)
            if str(source_inbound_ws.cell(row_num, gram_col).value or "").strip().upper()
            == "TOTAL"
        ),
        None
    )
    if inbound_total_row is None:
        raise ValueError("INBOUND is missing its main gram total row.")

    inbound_rows = {}
    for row_num in range(inbound_header_row + 2, inbound_total_row):
        value = source_inbound_ws.cell(row_num, gram_col).value
        if isinstance(value, (int, float)):
            inbound_rows[float(value)] = row_num
    missing_grams = [gram for gram in grams if gram not in inbound_rows]
    if missing_grams:
        raise ValueError(f"INBOUND is missing gram rows: {missing_grams}")
    copy_end_row = max(17, max(inbound_rows.values()) + 1)

    copy_range_with_style(
        ws_src=source_inbound_ws,
        ws_dst=summary,
        start_row=5,
        end_row=copy_end_row,
        target_row=30,
        target_col=2
    )

    if shipmen:
        inbound_output_ws = wbFormat["INBOUND"]
        shipment_header_row = next(
            (
                row_num
                for row_num in range(1, inbound_output_ws.max_row + 1)
                if str(inbound_output_ws.cell(row_num, 2).value or "").strip().lower()
                == "gold weight (gram)"
                and any(
                    str(cell.value or "").strip().lower() == "total"
                    for cell in inbound_output_ws[row_num]
                )
            ),
            None
        )
        if shipment_header_row is None:
            raise ValueError("INBOUND is missing the shipment gram header.")
        shipment_total_col = next(
            (
                cell.column
                for cell in inbound_output_ws[shipment_header_row]
                if str(cell.value or "").strip().lower() == "total"
            ),
            None
        )
        total_gram_row = next(
            (
                row_num
                for row_num in range(1, inbound_output_ws.max_row + 1)
                if str(inbound_output_ws.cell(row_num, 2).value or "").strip().lower()
                == "total (gram)"
            ),
            None
        )
        total_value_row = next(
            (
                row_num
                for row_num in range(1, inbound_output_ws.max_row + 1)
                if str(inbound_output_ws.cell(row_num, 2).value or "").strip().lower()
                == "total value in idr"
            ),
            None
        )
        if shipment_total_col is None or total_gram_row is None or total_value_row is None:
            raise ValueError("INBOUND is missing the shipment total column or total rows.")
        shipment_total_letter = col_to_excel(shipment_total_col - 1)
        summary["D6"] = f"='INBOUND'!{shipment_total_letter}{total_gram_row}"
        summary["D5"] = f"='INBOUND'!{shipment_total_letter}{total_value_row}"
    else:
        inbound_output_ws = wbFormat["INBOUND"]
        total_gram_row = next(
            (
                row_num
                for row_num in range(1, inbound_output_ws.max_row + 1)
                if str(inbound_output_ws.cell(row_num, 2).value or "").strip().lower()
                == "total (gram)"
            ),
            None
        )
        if total_gram_row is None:
            raise ValueError("INBOUND is missing the total gram row.")
        total_gram_cell = max(
            (
                cell
                for cell in inbound_output_ws[total_gram_row][2:]
                if cell.value is not None
            ),
            key=lambda cell: cell.column,
            default=None
        )
        if total_gram_cell is None:
            raise ValueError("INBOUND total gram row has no total value.")
        summary["D6"] = (
            f"='INBOUND'!{col_to_excel(total_gram_cell.column - 1)}{total_gram_row}"
        )
        summary["D5"] = "=0"
        summary["D5"].number_format = summary["D5"].number_format.replace('"-"', "0")

    def find_header_column(row_num, label):
        return next(
            (
                cell.column
                for cell in summary[row_num]
                if str(cell.value).strip().lower() == label.lower()
            ),
            None
        )

    def write_gram_table(header_row, row_values, value_formulas):
        label_col = find_header_column(header_row, "Grammation")
        total_col_template = next(
            (
                cell.column
                for cell in summary[header_row]
                if str(cell.value).strip().upper() == "TOTAL"
            ),
            None
        )
        if label_col is None or total_col_template is None:
            raise ValueError(f"SUMMARY row {header_row} is missing Grammation or TOTAL.")

        first_col = label_col + 1
        total_col = first_col + len(grams)
        last_template_gram_col = total_col_template - 1
        style_gram_col = min(last_template_gram_col, max(first_col, total_col_template - 1))
        style_total_col = total_col_template
        if total_col != style_total_col:
            for row_num in row_values:
                copy_cell_full(
                    summary,
                    f"{col_to_excel(style_total_col - 1)}{row_num}",
                    f"{col_to_excel(total_col - 1)}{row_num}",
                    ""
                )
        for idx, gram in enumerate(grams):
            col_num = first_col + idx
            if col_num > last_template_gram_col:
                for row_num in row_values:
                    copy_cell_full(
                        summary,
                        f"{col_to_excel(style_gram_col - 1)}{row_num}",
                        f"{col_to_excel(col_num - 1)}{row_num}",
                        ""
                    )
            col_letter = col_to_excel(col_num - 1)
            summary.cell(header_row, col_num, gram)
            for row_num, formula in value_formulas(idx, gram, col_letter).items():
                summary.cell(row_num, col_num, formula)

        total_letter = col_to_excel(total_col - 1)
        summary.cell(header_row, total_col, "TOTAL")
        first_letter = col_to_excel(first_col - 1)
        last_letter = col_to_excel(first_col + len(grams) - 2)
        for row_num in row_values:
            if row_num == header_row:
                continue
            if header_row == 4:
                formula = f"=SUM({first_letter}{row_num}:{last_letter}{row_num})"
            else:
                formula = f"=IFERROR({total_letter}8/{total_letter}5,0)"
            summary.cell(row_num, total_col, formula)
        for col_num in range(total_col + 1, total_col_template + 1):
            for row_num in row_values:
                summary.cell(row_num, col_num).value = None
        return first_col, total_col

    source_atgm_col = col_to_excel(datgm.columns.stop)
    first_sales_col, _ = write_gram_table(
        4,
        range(4, 9),
        lambda idx, gram, letter: {
            5: f"='ATGM DAILY SALE PRICE'!{source_atgm_col}{5 + 9 * idx}",
            6: f"={letter}4*{letter}5",
            7: f"={letter}6/'ATGM DAILY SALE PRICE'!$E$1",
            8: f"='ATGM DAILY SALE PRICE'!{source_atgm_col}{8 + 9 * idx}"
        }
    )
    first_avg_col, _ = write_gram_table(
        10,
        (10, 11),
        lambda idx, gram, letter: {
            11: f"=IFERROR({letter}8/{letter}5,0)"
        }
    )

    purchase_label_col = find_header_column(10, "Gold Weight (Gram)")
    if purchase_label_col is None:
        raise ValueError("SUMMARY row 10 is missing the purchase gram label.")
    purchase_first_col = purchase_label_col + 1
    pnl_start_col = 4
    if purchase_first_col + len(grams) >= first_sales_col:
        raise ValueError("Purchase gram columns overlap the ATGM sales summary.")

    source_purchase_count = 0
    while isinstance(summary.cell(10, purchase_first_col + source_purchase_count).value, (int, float)):
        source_purchase_count += 1
    purchase_style_col = purchase_first_col + max(0, source_purchase_count - 1)
    pnl_source_count = 0
    while isinstance(summary.cell(18, pnl_start_col + pnl_source_count).value, (int, float)):
        pnl_source_count += 1
    pnl_style_col = pnl_start_col + max(0, pnl_source_count - 1)
    expected_sales_by_gram = {
        gram: f"{col_to_excel(expected_sales_col)}{inbound_rows[gram] + 25}"
        for gram in grams
    }

    for idx, gram in enumerate(grams):
        purchase_col = purchase_first_col + idx
        purchase_letter = col_to_excel(purchase_col - 1)
        if idx >= source_purchase_count:
            for row_num in (10, 11):
                copy_cell_full(
                    summary,
                    f"{col_to_excel(purchase_style_col - 1)}{row_num}",
                    f"{purchase_letter}{row_num}",
                    ""
                )
        summary.cell(10, purchase_col, gram)
        summary.cell(11, purchase_col, f"=$D$7*{purchase_letter}10")

        pnl_col = pnl_start_col + idx
        pnl_letter = col_to_excel(pnl_col - 1)
        if idx >= pnl_source_count:
            for row_num in range(18, 24):
                copy_cell_full(
                    summary,
                    f"{col_to_excel(pnl_style_col - 1)}{row_num}",
                    f"{pnl_letter}{row_num}",
                    ""
                )
        sales_letter = col_to_excel(first_avg_col + idx - 1)
        summary.cell(18, pnl_col, gram)
        summary.cell(19, pnl_col, f"={purchase_letter}11")
        summary.cell(20, pnl_col, f"={sales_letter}11")
        summary.cell(21, pnl_col, f"={pnl_letter}20-{pnl_letter}19")
        summary.cell(22, pnl_col, f"={pnl_letter}21*{expected_sales_by_gram[gram]}")
        summary.cell(23, pnl_col, f"=IFERROR({pnl_letter}21/{pnl_letter}19,0)")

    for col_num in range(purchase_first_col + len(grams), purchase_first_col + source_purchase_count):
        for row_num in (10, 11):
            summary.cell(row_num, col_num).value = None
    for col_num in range(pnl_start_col + len(grams), pnl_start_col + pnl_source_count):
        for row_num in range(18, 24):
            summary.cell(row_num, col_num).value = None

def verifikasiPriceApprove(dataAtgm):

    nmApprove, wbApprove, sheetApprove, dApprove = splitRespData(dapprove)

    lokasi = "Jakarta" 


    if "JAKARTA" in nmApprove.upper():
        lokasi = "Townsite Sumbawa" 

    bulan_atgm = {
        pd.to_datetime(item["DATE"], format="%d %B %Y").strftime("%Y-%m")
        for item in dataAtgm
    }

    dApprove["Approved At"] = pd.to_datetime(dApprove["Approved At"])

    dfileLokasi = dApprove[
        (dApprove["Location"] != lokasi)
        &
        (
            dApprove["Approved At"].dt.strftime("%Y-%m").isin(bulan_atgm)
        )
    ].reset_index(drop=True)
    
    dfileLokasi["DATE"] = dfileLokasi["Approved At"].dt.strftime("%d %B %Y").str.upper()

    dfileLokasi["GRAMATION"] = pd.to_numeric(
        dfileLokasi["Weight Code"]
            .fillna("")
            .astype(str)
            .str.upper()
            .str.replace("G", "", regex=False)
            .str.replace(",", ".", regex=False)
            .str.strip(),
        errors="coerce"
    )

    dfileLokasi["PRICE"] = dfileLokasi["Price"].astype(float)

    gram_unik = sorted(dfileLokasi["GRAMATION"].dropna().unique().tolist())
    log(f"Count distinct GRAMATION kolom O: {len(gram_unik)} {gram_unik}")

    for item in dataAtgm:

        # item["STATUS"] = "NO_CHANGE"

        item["DATE"] = str(
            item.get("DATE", "")
        ).strip().upper()

        item["GRAMATION"] = float(
            str(item.get("GRAMATION", 0))
            .replace(",", ".")
        )

        item["PRICE"] = float(
            item.get("PRICE", 0)
        )

    atgm_lookup = {
        (
            item["DATE"],
            item["GRAMATION"]
        ): idx
        for idx, item in enumerate(dataAtgm)
    }

    for _, row in dfileLokasi.iterrows():

        gram = pd.to_numeric(row["GRAMATION"], errors="coerce")

        if pd.isna(gram):
            continue

        key = (
            str(row["DATE"]).strip().upper(),
            float(gram)
        )

        # Data sudah ada
        if key in atgm_lookup:

            idx = atgm_lookup[key]

            if float(dataAtgm[idx]["PRICE"]) != float(row["PRICE"]):

                dataAtgm[idx]["PRICE"] = float(row["PRICE"])
                # dataAtgm[idx]["STATUS"] = "PRICE_UPDATED"

        # Data belum ada
        else:

            new_data = {
                "DATE": str(row["DATE"]).strip().upper(),
                "GRAMATION": float(row["GRAMATION"]),
                "PRICE": float(row["PRICE"]),
                "QUANTITY": 0,
                # "STATUS": "NEW_DATA"
            }

            dataAtgm.append(new_data)

            # update lookup supaya tidak duplicate
            atgm_lookup[key] = len(dataAtgm) - 1

    gram_price = {}
    for _, row in dfileLokasi.iterrows():
        gram = row["GRAMATION"]
        if pd.isna(gram):
            continue
        gram_price.setdefault(float(gram), []).append(
            (row["Approved At"].normalize(), float(row["PRICE"]))
        )
    for gram in gram_price:
        gram_price[gram].sort(key=lambda x: x[0])

    target_dates = {}
    for item in dataAtgm:
        try:
            target_dates[item["DATE"]] = pd.to_datetime(
                str(item["DATE"]).strip().upper(), format="%d %B %Y"
            )
        except Exception:
            continue
    for _, row in dfileLokasi.iterrows():
        date_str = str(row["DATE"]).strip().upper()
        target_dates.setdefault(date_str, row["Approved At"].normalize())

    def cari_harga(target_dt, gram):
        daftar = gram_price.get(float(gram))
        if not daftar:
            return None
        prior = [harga for dt, harga in daftar if dt <= target_dt]
        if prior:
            return prior[-1]
        return daftar[0][1]

    ditambah = 0
    for date_str, target_dt in target_dates.items():
        for gram in gram_unik:
            key = (date_str, gram)
            if key in atgm_lookup:
                continue
            harga = cari_harga(target_dt, gram)
            if harga is None:
                log(f"WARN: harga tidak ada untuk gram {gram} di tanggal {date_str}")
                continue
            dataAtgm.append({
                "DATE": date_str,
                "GRAMATION": gram,
                "PRICE": harga,
                "QUANTITY": 0,
            })
            atgm_lookup[key] = len(dataAtgm) - 1
            ditambah += 1
    log(f"DataAtgm ditambahkan {ditambah} baris (tanggal x gram yang belum lengkap)")

    def tgl_key(s):
        try:
            return pd.to_datetime(str(s).strip().upper(), format="%d %B %Y")
        except Exception:
            return pd.Timestamp.max
    dataAtgm.sort(key=lambda item: (tgl_key(item["DATE"]), float(item["GRAMATION"])))

    per_date = {}
    for item in dataAtgm:
        per_date.setdefault(item["DATE"], set()).add(float(item["GRAMATION"]))
    belum = {
        date_str: [g for g in gram_unik if g not in per_date.get(date_str, set())]
        for date_str in target_dates
    }
    belum = {k: v for k, v in belum.items() if v}
    if belum:
        log(f"WARN: gram belum lengkap per tanggal {belum}")

    source_ws = wbApprove[wbApprove.sheetnames[0]]

    filtered_ws = wbApprove.copy_worksheet(source_ws)
    # filtered_ws.title = "Filtered"

    filtered_ws.delete_rows(
        2,
        filtered_ws.max_row
    )

    for row in dataframe_to_rows(
        dfileLokasi,
        index=False,
        header=False
    ):
        filtered_ws.append(row)

    return filtered_ws, dataAtgm, gram_unik
    # return wbApprove[wbApprove.sheetnames[0]],dataAtgm

def cek_false(wb):
    hasil = []
    datgm =[] 
    
    sheets = []
    for ws in wb.worksheets:
        
        if not ws.title.startswith("SATU_"):
            if ws.title.startswith("SAP_"):
                sheets.append(ws)
            continue  
        for row_num in range(5, ws.max_row + 1):  # row 1 = header

            s_formula = ws[f"S{row_num}"].value
            t_formula = ws[f"T{row_num}"].value
            u_formula = ws[f"U{row_num}"].value
            v_formula = ws[f"V{row_num}"].value

            if all(x is None for x in [s_formula, t_formula, u_formula, v_formula]):
                break

            s = eval_formula_check(wb, ws, s_formula)
            t = eval_formula_check(wb, ws, t_formula)
            u = eval_formula_check(wb, ws, u_formula)
            v = eval_formula_check(wb, ws, v_formula)

            checks = {
                "Order Num": s,
                "Check Name": t,
                "Check Quantity": u,
                "Check Price": v
            }

            gagal = [
                col_name
                for col_name, value in checks.items()
                if value is False
            ]



            if gagal:
                msg = (
                    f"[FAILED] "
                    f"Sheet={ws.title} "
                    f"Baris={row_num} "
                    f"Kolom={', '.join(gagal)}"
                )
                hasil.append(msg)

            
            value = ws[f"K{row_num}"].value
            if value is not None and str(value).strip() != "":

                datgm.append({
                    "DATE":ws.title.replace('SATU_', '').replace("_", " "),
                    "GRAMATION":ws[f"K{row_num}"].value,
                    "PRICE":ws[f"N{row_num}"].value,
                    "QUANTITY":ws[f"O{row_num}"].value,
                })
 
        sheets.append(ws)
     
    if datgm:

        df_atgm = pd.DataFrame(datgm)

        df_atgm = (
            df_atgm
            .groupby(
                ["DATE", "GRAMATION"],
                as_index=False
            )
            .agg({
                "PRICE": "first",
                "QUANTITY": "sum"
            })
        )

        datgm = df_atgm.to_dict("records")
    # log([sheets,datgm])
    return hasil,sheets,datgm
dlogTahapan = []
def logTahapan(data):
    dlogTahapan.append(data)
    nomor = len(dlogTahapan)
    print(f"{nomor}. {dlogTahapan[nomor-1]}")

logTahapan(f"Load SAP and SATU source files")
namaFile = r"./DATA/"
namaFileProgres = r"./PROGRESS/"
namaFileResult = r"./RESULT/"
fileSapSatu = "RECONCILIATION-SAP-SATU" 
outputFile = "SUMMARY-RECONCILIATION-ATGM-SATU" 


datgm,dinbound,dsap,dsatu,dformat,dapprove = readFile2data(namaFile)

nmFormat,wbFormat,nmFormat,dformat = splitRespData(dformat) 


# 1. reconsile SAP SATU
logTahapan(f"Execute the SAP-SATU reconciliation process")
startIndexFile = 0  
report_period = None
for nmSap, dSap in sortNamaFile(dsap):

    nmSap, wbSap, nmsSap, sapData = splitRespData({
        nmSap: dSap
    })

    nmSatuFile = nmSap.replace("SAP", "SATU").replace("-","_")

    if nmSatuFile not in dsatu:
        print(f"File tidak ditemukan: {nmSatuFile}")
        continue

    if report_period is None:
        first_satu_date = nmSatuFile.upper().replace("SATU_", "", 1).replace(".XLSX", "")
        report_period = datetime.strptime(
            first_satu_date,
            "%d_%B_%Y"
        ).strftime("%B %Y").upper()

    nmSatu, wbSatu, nmsSatu, dSatu = splitRespData({
        nmSatuFile: dsatu[nmSatuFile]
    })

    indS = [0,2] # A1
    indE = [44] # AR kolomnya 
    sapData = sort_sap_dataframe(sapData)
    generateSapSatu("SAP",sapData,[nmSap.replace(".XLSX",""),indS,indE,[],startIndexFile],True)
    indS = [0,5] # A5
    indE = [44] # AR kolomnya
    dSatu = sort_satu_dataframe(dSatu)
    generateSapSatu("SATU",dSatu,[nmSatuFile.replace(".XLSX",""),indS,indE,[],startIndexFile],True)
    startIndexFile+=1

    # break
logTahapan(f"Store the reconciliation output in the PROGRESS folder")
wbFormat.save(f"./PROGRESS/{fileSapSatu}.xlsx")

#next proses ATGM SATU
wbreconcilaation,dreconcilaation = loadFileValues(file="./PROGRESS/RECONCILIATION-SAP-SATU.xlsx")
logTahapan(f"Verify all four reconciliation criteria.")
dataFalse,dsheetSatu,datgm = cek_false(wbreconcilaation)

gram_satu = set()
for item in datgm:
    gram = pd.to_numeric(
        str(item.get("GRAMATION", "")).replace(",", "."),
        errors="coerce"
    )
    if pd.notna(gram):
        gram_satu.add(float(gram))

logTahapan(f"Verify Price, from file APPROVED_PRICE_SITE.")
dsheet, datgm, gram_approved = verifikasiPriceApprove(datgm)
master_grams = sorted(gram_satu.union(float(gram) for gram in gram_approved))

if(len(dataFalse)>0):
    txt(dataFalse)
    logTahapan((
        "Validation failed. One or more FALSE values were found.\n"
        "Please review: PROGRESS/RECONCILIATION-SAP-SATU.xlsx"
        "\n"
        "Process stopped."
     )
    ) 
    # logTahapan(f"Produce the final report (SUMMARY-RECONCILIATION-ATGM-SATU) and save it in the RESULT folder") 
elif(len(datgm)>0):
    create_excel_from_dict("DATA-ATGM",datgm,"./PROGRESS/DATA-ATGM.xlsx")
    logTahapan(f"Generate ATGM data from successfully reconciled records.")
    try:
        datgm,dinbound,dsap,dsatu,dformat,_ = readFile2data(namaFileProgres)
        nmFormat,wbFormat,nmFormat,dformat = splitRespData(dformat)
    except Exception as e:
        logTahapan(f"File Format or Inbound in PROGRESS Not Found.")
        # raise
        sys.exit(1)

    copy_sheet_to_workbook(
        dsheet,
        wbFormat,
        new_sheet_name= "APPROVED_PRICE"
    )


    nmAtgm,wbAtgm,nmsAtgm,dAtgm = splitRespData(datgm)
    nmInbound,wbInbound,nmsInbound,dInbound = splitRespData(dinbound) 

    logTahapan(f"Create the ATGM Daily Sale Price worksheet")
    df_final_atgm, df_clean,forSatu,summary =Catgm_daily(dAtgm) 
    atgm_grams = set(pd.to_numeric(df_clean["GRAM"], errors="coerce").dropna().astype(float))
    missing_atgm_grams = sorted(set(master_grams) - atgm_grams)
    if missing_atgm_grams:
        raise ValueError(
            f"ATGM daily data is missing grams from SATU and APPROVED_PRICE: {missing_atgm_grams}"
        )
    createATGM(df_final_atgm)




    # # # 2. generate INBOUND
    # # 2.1 check Shipmen
    logTahapan(f"Perform inbound shipment validation")
    inboundSheet,dInbound = getSheetByName(nmsInbound,"INBOUND")
    headerInbound = dInbound.iloc[4]

    ships = {
        i: v
        for i, v in enumerate(headerInbound)
        if "ship" in str(v).lower()
    }

    # # 2.2 generate Inbound
    logTahapan(f"Generate the Inbound worksheet")
    shipmen = False 
    wbFormat.remove(wbFormat["INBOUND"])

    if(len(ships)>0):
        shipmen = True

        ws_template = wbFormat["INBOUNDSHIP"]
        ws_new = wbFormat.copy_worksheet(ws_template)
        ws_new.title = "INBOUND"

        copy_range_with_style( 
            ws_src=wbInbound[nmsInbound[0]["sheet_name"]],
            ws_dst=ws_new,
            start_row=5,
            end_row=17
        )
        align_inbound_grams(ws_new, master_grams, sync_detail_table=False)
        inboundShipmen(ws_new)
    else: 
        copy_sheet_to_workbook(
            wbInbound[nmsInbound[0]["sheet_name"]],
            wbFormat,
            "INBOUND"
        )
        align_inbound_grams(
            wbFormat["INBOUND"],
            master_grams,
            sync_detail_table=True
        )
        # ws_template = wbFormat["INBOUNDNOTSHIP"]
        # ws_new = wbFormat.copy_worksheet(ws_template)
        # ws_new.title = "INBOUND"
        # reValueInbound(dInbound,ws_new)

    remove_inbound_self_sheet_references(wbFormat["INBOUND"])

    # # # 3. generate SPA - SATU
    logTahapan(f"Apply ATGM pricing data to SATU files and perform additional validation checks")
    atgmBaris = [3 + 9 * idx for idx in range(len(master_grams))]
    excel_row = 5
    colTotalAtgm = len(df_final_atgm.columns)
    iws = 0
    for ws in dsheetSatu: 
        if "SATU" in ws.title:

            for ilop in range(0,len(atgmBaris)):   
                ws[ #Price
                    f"X{excel_row+ilop}"
                ] =f"='ATGM DAILY SALE PRICE'!{col_to_excel(1+iws)}{atgmBaris[ilop]+1}"
                # ] =f"='ATGM DAILY SALE PRICE'!{col_to_excel(colTotalAtgm)}{atgmBaris[ilop]+1}"
            iws+=1
            configure_satu_gram_summary(ws, master_grams)
        copy_sheet_to_workbook(
            ws,
            wbFormat,
            ws.title
        )

    # # 4. summary 
    logTahapan(f"Generate the Summary worksheet")
    if report_period is None:
        raise ValueError("No matching SATU source file was found to determine the report period.")
    generateSummary(df_final_atgm, master_grams, report_period)

    wbFormat.save(f"./RESULT/{outputFile}.xlsx")
    ddelete = ["SATUSIT","SATUSAT","SAP","INBOUNDNOTSHIP","INBOUNDSHIP","SUMMARYNOTSHIP","SUMMARYSHIP"]
    # # drename = [["SUMMARYSITE","SUMMARY"],["INBOUND SITE","INBOUND"],["DATA-ATGM","ATGM"]]
    # # if pusat:
    # #     ddelete = ["SATUSIT","SATUSAT","SAP","INBOUND SITE","SUMMARYSITE"]
    # #     drename = [["SUMMARYPUSAT","SUMMARY"],["INBOUND PUSAT","INBOUND"],["DATA-ATGM","ATGM"]]
    loadAndDeleteSheet(f"./RESULT/{outputFile}.xlsx",ddelete) 

    reorder_sheets(
        f"./RESULT/{outputFile}.xlsx",
        ["SUMMARY", "INBOUND", "ATGM DAILY SALE PRICE"]
    )

    logTahapan(f"Produce the final report (SUMMARY-RECONCILIATION-ATGM-SATU) and save it in the RESULT folder")
    copy_excel_with_datetime(source_file=f"./RESULT/{outputFile}.xlsx",destination_folder="./result/backup")
else:
    logTahapan(f"ATGM DATA Not Found, please check SAP - SATU data")