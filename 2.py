import pandas as pd
import xlwings as xw

try:

    master_df = pd.read_excel("Weedout.xlsx")

    output = master_df[
        [
            "region_name",
            "som_name",
            "asm_name",
            "ase_code",
            "ase_name"
        ]
    ]

    output = output.drop_duplicates(
        subset=["ase_code", "ase_name"]
    )

    output.columns = [
        "Region",
        "SOM Name",
        "ASM Name",
        "ASECode",
        "ASE Name"
    ]

    scan_df = pd.read_csv(
        "ASE_PJP_Compliance_Data.csv"
    )

    scan_df["VisittedASECode"] = (
        scan_df["VisittedASECode"]
        .astype(str)
        .str.strip()
    )

    app = xw.App(visible=False)

    wb = app.books.open(
        "ASE_Scan_Summary.xlsx"
    )

    ws = wb.sheets["ASE_Validation"]

    headers = ws.range("1:1").value

    headers = [
        str(h).strip()
        if h is not None else ""
        for h in headers
    ]

    for col in output.columns:

        if col in headers:

            header_col = (
                headers.index(col) + 1
            )

            values = output[col].tolist()

            ws.range(
                (2, header_col)
            ).options(
                transpose=True
            ).value = values

    date_columns = {}

    for col in range(1, ws.used_range.last_cell.column + 1):

        value = ws.range((1, col)).value

        if value is None:
            continue

        try:

            date_value = int(float(value))

            date_columns[date_value] = col

        except:
            continue

    grouped_scan = (
        scan_df.groupby(
            [
                "sdoc_date",
                "VisittedASECode"
            ]
        )["RetailerUID"]
        .count()
    )

    last_row = ws.used_range.last_cell.row

    for row in range(2, last_row + 1):

        ase_code = ws.range(
            (row, 5)
        ).value

        if ase_code is None:
            continue

        try:

            ase_code = str(
                int(float(ase_code))
            ).strip()

        except:
            continue

        scan_days = 0

        for date_value, col_num in date_columns.items():

            count = grouped_scan.get(
                (date_value, ase_code),
                0
            )

            ws.range(
                (row, col_num)
            ).value = count

            if count >= 10:
                scan_days += 1

        ws.range((row, 4)).value = scan_days

    wb.save()

    wb.close()

    app.quit()

    print(
        "Excel Updated Successfully"
    )

except FileNotFoundError as e:

    print(
        "File Not Found:",
        e
    )

except KeyError as e:

    print(
        "Column Missing:",
        e
    )

except Exception as e:

    print(
        "Error:",
        e
    )