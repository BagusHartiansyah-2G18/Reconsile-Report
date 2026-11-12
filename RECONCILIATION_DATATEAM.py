
import pandas as pd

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

    
    kondisi = 7
    nexts = False
    nrow =1 
    
    df_final = df_final[
        df_final.apply(lambda row: sum(v is None for v in row) <= min(len(row) - 2, 5), axis=1)
    ]
    nrow =0 
    tampInd=0
    for idx, row in enumerate(df_final.itertuples(index=False)):
        # if idx <1:
        #         continue   
        indList = [0,7,14,21,28,35,42,49]
        indlistp = [2,4,6,8,10,12,14,16]
        for col_idx, value in enumerate(row):
            if col_idx<1:
                continue
            if(idx in indList and col_idx==1): 
                nrow=indlistp[indList.index(idx)]
            # log([f"{col_to_excel(col_idx)}{idx+nrow}",value])
            
            barisTarget = idx+nrow
            colomTarget = col_to_excel(col_idx)
            colomTotal = col_to_excel(col_idx+1)
            colomAverage = col_to_excel(col_idx+2)
            target = f"{colomTarget}{barisTarget}"
            source = f"{col_to_excel(col_idx-1)}{barisTarget}"

            copy_cell_full(
                wsFAtgm,
                source,
                target,
                value
            )

            if(col_idx == (len(row)-1)): 
                if(idx in indList):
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
                        getTotalPerRewData(barisTarget,"B",colomTarget,("AVERAGE" if tampInd > 0 and tampInd < 2 else "SUM"))
                    )
                    tampInd-=1
                    colomSummary = col_to_excel(col_idx + 2)
                    copy_cell_full(
                        wsFAtgm,
                        source,
                        f"{colomSummary}{barisTarget}",
                        getTotalPerRewData(
                            barisTarget,
                            "B",
                            colomTarget,
                            "AVERAGE"
                        )
                    )
             # wsFAtgm[f"{col_to_excel(col_idx)}{idx+nrow}"]=value
        # break
 
def inboundShipmen(wsInboundP):
    cols =2 #C
    row  =18
    rowASA  =33  
    start = 0
    startRowDt = 6
    for idx, ship_name in ships.items(): 
        source = f"{col_to_excel(cols)}{row}"
        target = f"{col_to_excel(cols+start)}{row}" 
        copy_cell_full(
            wsInboundP,
            source,
            target,
            ship_name
        )
        
        #Shipment (ASA-AMNT)
        source = f"{col_to_excel(cols)}{rowASA}"
        target = f"{col_to_excel(cols+start)}{rowASA}" 
        copy_cell_full(
            wsInboundP,
            source,
            target,
            ship_name
        )
        #end

        
        for ilop in range(1,11): 
            if(ilop<10):
                source = f"{col_to_excel(cols)}{row+ilop}"
                target = f"{col_to_excel(cols+start)}{row+ilop}"
                copy_cell_full(
                    wsInboundP,
                    source,
                    target,
                    f"={col_to_excel(idx)}{startRowDt+ilop} *{col_to_excel(cols-1)}{row+ilop}"
                )

            if ilop <9:
                #Shipment (ASA-AMNT) 
                min1 = rowASA+ilop -1
                min2 = rowASA+ilop -2
                dvalues = [
                    "",f"={col_to_excel(cols+start)}{row+10}","32.148",
                    f"=ROUND({col_to_excel(cols+start)}{min2}*{col_to_excel(cols+start)}{min1},3)","4496.95",f"=ROUND({col_to_excel(cols+start)}{min1}*{col_to_excel(cols+start)}{min2},2)",
                    "17931",f"={col_to_excel(cols+start)}{min1}*{col_to_excel(cols+start)}{min2}"
                ]
                # values =  
                source = f"{col_to_excel(cols)}{rowASA+ilop}"
                target = f"{col_to_excel(cols+start)}{rowASA+ilop}" 
                copy_cell_full(
                    wsInboundP,
                    source,
                    target,
                    dvalues[ilop-1]
                )
                #end
            


        source = f"{col_to_excel(cols)}{row+9}"
        target = f"{col_to_excel(cols+start)}{row+9}" 
        
        copy_cell_full(
            wsInboundP,
            source,
            target,
            f"=SUM({col_to_excel(cols+start)}{row+1}:{col_to_excel(cols+start)}{row+8})"
        )
        target = f"{col_to_excel(cols+start)}{row+10}" 
        copy_cell_full(
            wsInboundP,
            source,
            target,
            f"={col_to_excel(cols+start)}{row+9}/1000"
        )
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
            rows =row+9
            source = f"{col_to_excel(cols)}{rows}"
            target = f"{col_to_excel(cols+start)}{rows}" 
            copy_cell_full(
                wsInboundP,
                source,
                target,
                f"=sum({col_to_excel(cols)}{rows} : {col_to_excel(cols+start-1)}{rows})"
            )
        
            #Shipment (ASA-AMNT)
            rows =rowASA+8
            source = f"{col_to_excel(cols)}{rows}"
            target = f"{col_to_excel(cols+start)}{rows}" 
            copy_cell_full(
                wsInboundP,
                source,
                target,
                f"=sum({col_to_excel(cols)}{rows} : {col_to_excel(cols+start-1)}{rows})"
            )
            #end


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
    atgmBaris = [3,11,19,27,35,43,51,59]
    atgmStart = 1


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
                
                for ilop in range(0,len(atgmBaris)):  
                    log(["Bagus H",atgmd,indTglFile,ilop])
                    
                    try:
                        new_ws[ #Price
                            f"{col_to_excel(target_col)}{excel_row+ilop}"
                        ] = atgmd[indTglFile+1][atgmBaris[ilop]]
                    
                    except Exception as e:
                        log([
                            "Err",
                            "data atgm tidak sesuai dengan tgl SAP SATU",
                            str(e),
                            f"indTglFile+1={indTglFile+1}",
                            f"atgmBaris={atgmBaris[ilop]}"
                        ]) 
        # break
    # save_sheet_as_workbook(sheet=new_ws,filename=f"./data/ok-{nmSatuFile}.xlsx") 
    return []

def generateSummary(datgm): 
    summary = "SUMMARYNOTSHIP"
    dstart = [14,5, 8]  #15 = o, o5 dan o8
    if shipmen:
        summary = "SUMMARYSHIP"
        dstart = [14,5, 8]

    ws_template = wbFormat[summary]
    summary = wbFormat.copy_worksheet(ws_template)
    summary.title = "SUMMARY"

    copy_range_with_style( 
        ws_src=wbInbound[nmsInbound[0]["sheet_name"]],
        ws_dst=summary,
        start_row=5,
        end_row=17,
        target_row=30,
        target_col=2

    )
    
    if(shipmen):
        col = len(ships)+2
        summary[f"D6"]=f"='INBOUND'!{col_to_excel(col)}27"
        summary[f"D5"]=f"='INBOUND'!{col_to_excel(col)}41"

    sumberDt ="'ATGM DAILY SALE PRICE'!"
    dkolom = [5,14,23,32,41,50,59,68] #+1
    for ilop in range(0,len(dkolom)):  
        summary[
                f"{col_to_excel(dstart[0]+ilop)}{+dstart[1]}"
            ] = f"={sumberDt}{col_to_excel(datgm.columns.stop)}{dkolom[ilop]}"
        summary[
                f"{col_to_excel(dstart[0]+ilop)}{+dstart[1]+3}"
            ] = f"={sumberDt}{col_to_excel(datgm.columns.stop)}{dkolom[ilop]+3}"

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

    return filtered_ws, dataAtgm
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
for nmSap, dSap in sortNamaFile(dsap):

    nmSap, wbSap, nmsSap, sapData = splitRespData({
        nmSap: dSap
    })

    nmSatuFile = nmSap.replace("SAP", "SATU").replace("-","_")

    if nmSatuFile not in dsatu:
        print(f"File tidak ditemukan: {nmSatuFile}")
        continue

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

logTahapan(f"Verify Price, from file APPROVED_PRICE_SITE.")
dsheet, datgm = verifikasiPriceApprove(datgm)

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
   
        inboundShipmen(ws_new)
    else: 
        copy_sheet_to_workbook(
            wbInbound[nmsInbound[0]["sheet_name"]],
            wbFormat,
            "INBOUND"
        )
        # ws_template = wbFormat["INBOUNDNOTSHIP"]
        # ws_new = wbFormat.copy_worksheet(ws_template)
        # ws_new.title = "INBOUND"
        # reValueInbound(dInbound,ws_new)

    # # # 3. generate SPA - SATU
    logTahapan(f"Apply ATGM pricing data to SATU files and perform additional validation checks")
    atgmBaris = [3,12,21,30,39,48,57, 66]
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
        copy_sheet_to_workbook(
            ws,
            wbFormat,
            ws.title
        )

    # # 4. summary 
    logTahapan(f"Generate the Summary worksheet")
    generateSummary(df_final_atgm)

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