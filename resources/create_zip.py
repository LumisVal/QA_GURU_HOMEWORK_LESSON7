import csv
import zipfile
from openpyxl import Workbook

# создаем CSV
with open("test.csv", "w", newline="", encoding="utf-8") as f:
    writer = csv.writer(f)
    writer.writerow(["name", "age"])
    writer.writerow(["Leo", 21])

# создаем XLSX
wb = Workbook()
ws = wb.active
ws["A1"] = "Hello"
ws["B1"] = "World"
wb.save("test.xlsx")

# создаем PDF (очень простой)
with open("test.pdf", "wb") as f:
    f.write(b"%PDF-1.4 test pdf file")

# создаем ZIP
with zipfile.ZipFile("files.zip", "w") as zipf:
    zipf.write("test.csv")
    zipf.write("test.xlsx")
    zipf.write("test.pdf")
