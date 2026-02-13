import pandas as pd
import re
from docx import Document
from openpyxl import load_workbook
from openpyxl.styles import Alignment

term = "frequency" #Use "shall" to get all requirements
doc_path = "SVHR-VIS-ENG-SPC-0072_D.docx" #Doc spec 

shall_term = "shall"

pattern = re.compile(rf"\b{re.escape(term)}\b", re.IGNORECASE)
shall = re.compile(rf"\b{re.escape(shall_term)}\b", re.IGNORECASE)

doc = Document(doc_path)

req_text = []
req_name = []
req_code = []

for i, p in enumerate(doc.paragraphs):
    if pattern.search(p.text):
        if shall.search(p.text):
            req_code.append(doc.paragraphs[i-2].text)
            req_name.append(doc.paragraphs[i-1].text)  
            req_text.append(p.text)

# print(req_code)
# print(req_name)
# print(req_text)


df = pd.DataFrame({
    "Requirement Code": req_code,
    "Requirement Name": req_name,
    "Requirement Text": req_text
    })
df.to_excel("rastreio.xlsx", index=False, engine="openpyxl", sheet_name="Wrapped")

print(df)

############################## Sheet adjustments ################################
wb = load_workbook("rastreio.xlsx")
ws = wb["Wrapped"]

# Set column widths
ws.column_dimensions['A'].width = 28
ws.column_dimensions['B'].width = 35
ws.column_dimensions['C'].width = 80

# Set wrap text and vertical alignment for data row(s)
wrap = Alignment(wrap_text=True, vertical="top")

# Find last row and last column of the DataFrame region
max_row = ws.max_row
max_col = ws.max_column

# Apply wrap to all data cells (skip header at row 1)
for r in range(2, max_row + 1):
    for c in range(1, max_col + 1):
        ws.cell(row=r, column=c).alignment = wrap

# Optional: Fix row height (comment out to let Excel auto-fit)
ws.row_dimensions[2].height = 60  # points

wb.save("rastreio.xlsx")
