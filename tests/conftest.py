import pytest
import zipfile
import csv
from openpyxl import Workbook


@pytest.fixture(scope="session")
def create_zip():

    # создаем CSV
    with open("test.csv", "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["name", "age"])
        writer.writerow(["Leo", "21"])

    # создаем XLSX
    wb = Workbook()
    sheet = wb.active
    sheet["A1"] = "Hello"
    wb.save("test.xlsx")

    # создаем PDF
    with open("test.pdf", "wb") as f:
        f.write(b"%PDF-1.4 test pdf")

    # создаем ZIP
    with zipfile.ZipFile("files.zip", "w") as archive:
        archive.write("test.csv")
        archive.write("test.xlsx")
        archive.write("test.pdf")

    return "files.zip"