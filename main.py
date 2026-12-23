
import math
from openpyxl import load_workbook
from google.colab import files

# Upload Excel
uploaded = files.upload()
filename = next(iter(uploaded))

# Open Excel
wb = load_workbook(filename)
ws = wb.active

# 11th Column (K) -> 14th Column (N)
for row in range(2, ws.max_row + 1):

    value = ws.cell(row=row, column=11).value

    if value is None or value == 0:
        ws.cell(row=row, column=14).value = value
        continue

    try:
        value = float(str(value).replace(',', '').strip())
        increased = round(value * 1.20, 6)

        if value <= 999:
            result = math.ceil(increased / 5) * 5
        else:
            result = math.ceil(increased / 500) * 500

        ws.cell(row=row, column=14).value = result

    except (ValueError, TypeError):
        ws.cell(row=row, column=14).value = value

# Save Excel
output = 'Updated_Excel.xlsx'
wb.save(output)

# Download
files.download(output)

print("Successfully Completed!")