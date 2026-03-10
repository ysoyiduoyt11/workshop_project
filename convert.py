from openpyxl import Workbook

wb = Workbook()
ws = wb.active
ws.append(["時間","內容","講者"])

with open("midterm_agenda.txt", encoding="utf-8") as f:
    for line in f:
        row = [p.strip()[3:] for p in line.split("，")]
        if len(row) >= 3:
            ws.append(row[:3])

wb.save("midterm_agenda.xlsx")

print("OK")
