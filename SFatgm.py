import pandas as pd
from utils import bulan_map,col_to_excel,fix_formula_length

def getTotalPerRew(data, dataKolom, formula="SUM"):
    row_idx = len(data)
    start_col = col_to_excel(1)              # B
    end_col = col_to_excel(len(dataKolom))  # dynamic
    nmATGM ="'ATGM DAILY SALE PRICE'!"
    row_excel = row_idx + round(row_idx/7)  # adjust sesuai layout kamu
    if(row_idx == 39):
        row_excel-=1
    if formula == "AVERAGE":
        return f"=AVERAGEIF({nmATGM}{start_col}{row_excel}:{end_col}{row_excel},\"<>0\")"
    return f"=SUMIF({nmATGM}{start_col}{row_excel}:{end_col}{row_excel},\"<>0\")"

def Catgm_daily(sheets): 
    yes = 31.1034768
    sheets.rename(columns={sheets.columns[0]: "DATE"}, inplace=True)
    sheets.rename(columns={sheets.columns[2]: "PRICE"}, inplace=True)
    sheets.rename(columns={sheets.columns[1]: "GRAMATION"}, inplace=True)
    sheets.rename(columns={sheets.columns[3]: "QUANTITY"}, inplace=True)
    sheets["DATE"] = pd.to_datetime(sheets["DATE"],format="%d %B %Y", errors="coerce")
    sheets = sheets.sort_values("DATE")
    sheets["DATE"] = sheets["DATE"].apply(
        lambda x: f"{x.day} {bulan_map[x.month]} {x.year}"
    )
    # print(sheets["DATE_STR"])
    final_rows = []
    clean_data = []

    # all_dates = sorted(sheets["DATE"].dropna().unique().tolist())
    
    all_dates = (
        sheets["DATE"]
        .dropna()
        .drop_duplicates()
        .tolist()
    )

    cols = all_dates 
    # + ["TOTAL"]

        
    forSatu = ["Price", "Type"]
    forSatu = pd.DataFrame(columns=forSatu)

    
    summary = pd.DataFrame()
    
    summary[""] = [
        "Grammation",
        "Actual Quantity Sold (pcs)",
        "Weight (g)",
        "Weight (troy / oz)",
        "Value"
    ]
    nmATGM ="'ATGM DAILY SALE PRICE'!"
    
    MASTER_GRAMS = sorted(sheets["GRAMATION"].dropna().unique())
    # MASTER_GRAMS = ["0.5", "1", "2", "5", "10", "20", "50", "100"]
    MASTER_GRAMS = [0.5, 1, 2, 5, 10, 20, 50, 100]


    for gram in MASTER_GRAMS:
        
        sub = sheets[sheets["GRAMATION"] == gram]
        if sub.empty:
            
            final_rows.append(
                [f"{gram} Grams ({all_dates[0][2:]} Transactions)"]
            )
            final_rows.append(["Date"] + cols)
            final_rows.append(["Grammation"] + [gram] * len(cols))

            # Price
            final_rows.append(["Price"] + ["=0"] * len(cols))

            forSatu.loc[len(forSatu)] = [
                f"={nmATGM}B{len(final_rows)}",
                f"={nmATGM}B{len(final_rows)-1}"
            ]

            # Quantity
            final_rows.append(["Quantity"] + ["=0"] * len(cols))
            tampTQty = getTotalPerRew(final_rows, all_dates)

            # Weight
            final_rows.append(["Weight (g)"] + [f"=0 * {gram}"] * len(cols))
            tampTweight = getTotalPerRew(final_rows, all_dates)

            # Weight Oz
            final_rows.append(["Weight (troy / oz)"] + ["=0/E1"] * len(cols))
            tampTweight_oz = getTotalPerRew(final_rows, all_dates)

            # Value
            final_rows.append(["Value"] + ["=0"] * len(cols))
            tampTValue = getTotalPerRew(final_rows, all_dates)

            summary[gram] = [
                gram,
                tampTQty,
                tampTweight,
                tampTweight_oz,
                tampTValue
            ]

            for col in cols:
                clean_data.append({
                    "DATE": col,
                    "GRAM": gram,
                    "PRICE": 0
                })

            continue

        price_val = sub["PRICE"].iloc[0]

        # HEADER
        final_rows.append([f"{gram} Grams ({all_dates[0][2:]} Transactions)"])
        final_rows.append(["Date"] + cols)
        final_rows.append(["Grammation"] + [gram] * (len(cols)))
         
        rows = [idx + 2 for idx in sub.index]

        price_formula = [f"='DATA-ATGM'!C{r}" for r in rows]  
        price_formula = fix_formula_length(price_formula, all_dates)
        tampTHarga = getTotalPerRew(final_rows,all_dates,"AVERAGE")
        # final_rows.append(["Price"] + price_formula+ [tampTHarga])
        final_rows.append(["Price"] + price_formula)
        
        

        forSatu.loc[len(forSatu)] = [f"={nmATGM}B{len(final_rows)}", f"={nmATGM}B{len(final_rows)-1}"]

        qty_formula = [f"='DATA-ATGM'!D{r}" for r in rows]
        qty_formula = fix_formula_length(qty_formula, all_dates)
        tampTQty = getTotalPerRew(final_rows,all_dates)
        # final_rows.append(["Quantity"] + qty_formula + [tampTQty]) 
        final_rows.append(["Quantity"] + qty_formula)

        weight_formula = [f"='DATA-ATGM'!D{r} * {gram}" for r in rows] 
        weight_formula = fix_formula_length(weight_formula, all_dates) 
        tampTweight = getTotalPerRew(final_rows,all_dates)
        # final_rows.append(["Weight (g)"] + weight_formula + [tampTweight]) 
        final_rows.append(["Weight (g)"] + weight_formula) 


        weight_oz_formula = [f"=('DATA-ATGM'!D{r} * {gram}) /E1" for r in rows] 
        weight_oz_formula = fix_formula_length(weight_oz_formula, all_dates)
        tampTweight_oz = getTotalPerRew(final_rows,all_dates)
        # final_rows.append(["Weight (troy / oz)"] + weight_oz_formula + [tampTweight_oz]) 
        final_rows.append(["Weight (troy / oz)"] + weight_oz_formula) 


        value_formula =  [f"='DATA-ATGM'!C{r} * 'DATA-ATGM'!D{r}" for r in rows] 
        value_formula = fix_formula_length(value_formula, all_dates)
        tampTValue = getTotalPerRew(final_rows,all_dates)
        # final_rows.append(["Value"] + value_formula + [tampTValue])
        final_rows.append(["Value"] + value_formula)

        # final_rows.append([])

        
        summary[gram] = [
            gram,
            tampTQty,
            tampTweight,
            tampTweight_oz,
            tampTValue
        ]


        # CLEAN DATA
        for col in cols:
            clean_data.append({
                "DATE": col,
                "GRAM": gram,
                "PRICE": price_val
            })

    df_final = pd.DataFrame(final_rows)
    df_clean = pd.DataFrame(clean_data)

    return df_final, df_clean,forSatu,summary
