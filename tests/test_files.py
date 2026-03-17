import zipfile
import csv
from openpyxl import load_workbook
from io import TextIOWrapper, BytesIO


def test_csv_file(create_zip):
    with zipfile.ZipFile(create_zip) as archive:
        with archive.open("test.csv") as f:
            reader = csv.reader(TextIOWrapper(f, encoding="utf-8"))
            rows = list(reader)

            assert rows[1][0] == "Leo"


def test_xlsx_file(create_zip):
    with zipfile.ZipFile(create_zip) as archive:
        with archive.open("test.xlsx") as f:
            wb = load_workbook(BytesIO(f.read()))
            sheet = wb.active

            assert sheet["A1"].value == "Hello"


def test_pdf_file(create_zip):
    with zipfile.ZipFile(create_zip) as archive:
        with archive.open("test.pdf") as f:
            content = f.read()

            assert b"%PDF" in content