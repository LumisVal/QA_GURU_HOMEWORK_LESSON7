import zipfile
import csv
from openpyxl import load_workbook
from io import TextIOWrapper, BytesIO

with zipfile.ZipFile("resources/files.zip") as z:

    # список файлов
    print(z.namelist())

    # --- CSV ---
    with z.open("test.csv") as f:
        reader = csv.reader(TextIOWrapper(f, "utf-8"))
        rows = list(reader)

        print(rows)
        assert rows[1][0] == "Leo"

    # --- XLSX ---
    with z.open("test.xlsx") as f:
        wb = load_workbook(BytesIO(f.read()))
        sheet = wb.active

        print(sheet["A1"].value)
        assert sheet["A1"].value == "Hello"

    # --- PDF ---
    with z.open("test.pdf") as f:
        content = f.read()

        print(content[:10])
        assert b"%PDF" in content