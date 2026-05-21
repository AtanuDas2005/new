import pandas as pd
import xlwings as xw

df = pd.read_excel("Weedout.xlsx")

output = df[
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

app = xw.App(visible=False)

wb = xw.Book("ASE_Scan_Summary.xlsx")

ws = wb.sheets["ASE_Validation"]

headers = ws.range("1:1").value

headers = [
    str(h).strip()
    if h is not None else ""
    for h in headers
]

for col in output.columns:

    if col in headers:

        header_cell = headers.index(col) + 1

        values = output[col].tolist()

        ws.range((2, header_cell)).options(
            transpose=True
        ).value = values

wb.save()

wb.close()

app.quit()