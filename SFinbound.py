import pandas as pd
from sf import log, extract_number,col_to_excel,setHeaderByKeyword,getColIndexByName
from numbers import Number

 

def reValueInbound(df,format):
    df = setHeaderByKeyword(
        df,
        "gold weight",
        data_start_offset=2
    )
    

    df_5row = df.iloc[:8]
    nrow =1
    startValueDiFormat = [2,7] #kolom ke 2 = C, 7 adalah barisnya 
    for idx, row in enumerate(df_5row.itertuples(index=False)):
        # if idx<1: 
        #     continue  
        for col_idx, value in enumerate(row[2:]):    
            try:
                if value is not None and isinstance(value, Number): 
                    format[f"{col_to_excel(startValueDiFormat[0] + col_idx)}{startValueDiFormat[1] + idx}"] = value             
            except (ValueError, TypeError):
                pass 
    return []





def inbound(df):
    tables = []
    nmSheet = "'INBOUND'!"
    # CLEAN DATA
    
    df = setHeaderByKeyword(
        df,
        "gold weight",
        data_start_offset=2
    ) 
    # print(df[["GOLD WEIGHT (GRAM)"]].head(10))
    df = df[df["GOLD WEIGHT (GRAM)"] != "TOTAL"].copy()
    # df["GOLD WEIGHT (GRAM)"] = df["GOLD WEIGHT (GRAM)"].astype(float)

    # DETECT SHIPMENT
    shipment_cols = [col for col in df.columns if "ship#" in col.lower()]

    # SPLIT DATA
    indUnsold = getColIndexByName(df,"UNSOLD")
    dataA = df.iloc[:, :indUnsold].copy()
    dataB = df.iloc[:, indUnsold:].copy()  # (opsional, belum dipakai)
    

    # ✅ SHIPMENT LETTERS (HARUS dari df, bukan dataA)
    ship_letters = [
        col_to_excel(idx)
        for idx, col in enumerate(df.columns)
        if "ship#" in str(col).lower()
    ]


    # ✅ ROW EXCEL (konsisten)
    rows = df.index + 2

    nmTotal ="TOTAL (PCS)"
    dataA[nmTotal] = [
        "=" + "+".join([f"{nmSheet}{letter}{r+1}" for letter in ship_letters])
        for r in rows
    ]

    for col in shipment_cols:
        letter = col_to_excel(df.columns.get_loc(col))

        dataA[f"{col} (gram)"] = [
            f"={nmSheet}{letter}{r+1} *{nmSheet}A{r+1}"
            for r in rows
        ]

    df_final = pd.concat([dataA, dataB], axis=1) #tanpa total

    col1 = dataB.columns[0]
    col2 = dataB.columns[1]


    # # konversi ke huruf Excel
    col1_nmTotal = col_to_excel(df_final.columns.get_loc(nmTotal))
    col1_Physical = col_to_excel(df_final.columns.get_loc(col1))
    col2_Stock = col_to_excel(df_final.columns.get_loc(col2))

    
    rows = df_final.index + 2

    nmUnsold="unsold"
    df_final[nmUnsold] = [
        f"={nmSheet}{col1_Physical}{r+1}+{nmSheet}{col2_Stock}{r+1}"
        for r in rows
    ]
    col_unsold = col_to_excel(df_final.columns.get_loc(nmUnsold))
    df_final["expected"] = [
        f"={nmSheet}{col1_nmTotal}{r+1}-{nmSheet}{col_unsold}{r+1}"
        for r in rows
    ]

    # # generate total horizontal (per kolom → ke bawah)
    new_row = {}
    
    for col_idx, col in enumerate(df_final.columns):

        letter = col_to_excel(col_idx)

        new_row[col] = "=" + "+".join(
            [
                f"{nmSheet}{letter}{r+1}"
                for r in rows
            ]
        )

    # # label TOTAL hanya di baris baru
    new_row["GOLD WEIGHT (GRAM)"] = "TOTAL"

    # # append ke dataframe
    df_final.loc[len(df_final)] = new_row
    
    tables.append(("Inbound Reconciliation",df_final))

    # tables.append(("Inbound Reconciliation", setHeader(df_final)))
    
    startColl = len(df_final.columns)+4
    ship =  shipment(df_final,startColl)
    tables.append(("Shipment (ASA-AMNT)", ship))

    # tables.append(("Shipment (ASA-AMNT)", setHeader(ship)))

    return tables,ship, startColl, df_final

    # return []


def shipment(df,startColl):

    # ambil shipment cols (yang (gram))
    ship_cols = [
        c for c in df.columns
        if "ship#" in c.lower() and "(gram)" in c.lower()
    ]

    # cari row TOTAL
    total_idx = df[df["GOLD WEIGHT (GRAM)"] == "TOTAL"].index[0]
    total_row_excel = total_idx + 2  # convert ke Excel row

    TOZ = 32.148

    # buat report structure
    
    report = pd.DataFrame()

    report["Date"] = [ 
        "Quantity (kg)",
        "Convrt. kg to Toz",
        "Troy/oz",
        "Price",
        "Total Value",
        "USD/IDR",
        "Total Value in IDR"
    ]
    row_base = 2

    for col in ship_cols: 
        letter = col_to_excel(df.columns.get_loc(col)) 
        gram_ref = f"{letter}{total_row_excel+1}"

        letters = col_to_excel(startColl)
        startColl+=1
         
        report[col] = [ 

            # Quantity (kg)
            f"={gram_ref}/1000",

            # Convert tetap
            f"={TOZ}",

            # Troy oz
            f"=ROUND({letters}3*{letters}4,3)",

            # price (ambil dari tempat lain kalau ada)
            f"=2000",

            # Total Value = price × troy
            
            f"=ROUND({letters}6*{letters}5,2)",

            # USD/IDR (manual input nanti)
            f"=16974",

            # Total IDR
            f"={letters}8*{letters}7"
        ]

    
    first_ship = col_to_excel(startColl - len(ship_cols))
    last_ship  = col_to_excel(startColl - 1)

    row = 3

    report["TOTAL"] = [
        f"=SUM({first_ship}{row}:{last_ship}{row})",         # Quantity
        f"=SUM({first_ship}{row+1}:{last_ship}{row+1})",     # Convert
        f"=SUM({first_ship}{row+2}:{last_ship}{row+2})",     # Troy/oz
        f"={first_ship}{row+3}",                             # Price
        f"=SUM({first_ship}{row+4}:{last_ship}{row+4})",     # Total Value
        f"={first_ship}{row+5}",                             # USD/IDR
        f"=SUM({first_ship}{row+6}:{last_ship}{row+6})",     # Total Value in IDR
    ]
    return report