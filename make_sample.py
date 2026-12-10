"""Build sample_messy.xlsx — a small dirty spreadsheet to demo the cleaner."""
import openpyxl

wb = openpyxl.Workbook()
ws = wb.active
ws.append([" Name ", "Age ", " Join Date", "Salary ", " City "])
ws.append([" Ahmed ", 25, "2024-01-05", "1,200", "  Cairo "])
ws.append(["Mona", 30, "05/02/2024", 1500, "Giza"])
ws.append([" Ahmed ", 25, "2024-01-05", "1,200", "  Cairo "])  # exact duplicate
ws.append([None, None, None, None, None])  # blank row
ws.append(["Omar", 28, "Jan 3, 2024", "900", "Alexandria"])
ws.append([" Sara ", 22, "2024-03-10", 1100, " Cairo"])
wb.save("sample_messy.xlsx")
print("Saved sample_messy.xlsx")
