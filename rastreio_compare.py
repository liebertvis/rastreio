import pandas as pd
import re
from docx import Document
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from difflib import SequenceMatcher 

term = "rate" #Try to use only one word so as not to restrict too much.
doc_path_1 = "SVHR-VIS-ENG-SPC-0009_A.docx"
doc_path_2 = "SVHR-VIS-ENG-SPC-0021_C.docx"

shall_term = "shall"

pattern = re.compile(rf"\b{re.escape(term)}\b", re.IGNORECASE)
shall = re.compile(rf"\b{re.escape(shall_term)}\b", re.IGNORECASE)

doc_1 = Document(doc_path_1)
doc_2 = Document(doc_path_2)

req_text_1 = []
req_name_1 = []
req_code_1 = []

req_text_2 = []
req_name_2 = []
req_code_2 = []

for i, p in enumerate(doc_1.paragraphs):
    if pattern.search(p.text):
        if shall.search(p.text):
            req_code_1.append(doc_1.paragraphs[i-2].text)
            req_name_1.append(doc_1.paragraphs[i-1].text)  
            req_text_1.append(p.text)

for i, p in enumerate(doc_2.paragraphs):
    if pattern.search(p.text):
        if shall.search(p.text):
            req_code_2.append(doc_2.paragraphs[i-2].text)
            req_name_2.append(doc_2.paragraphs[i-1].text)  
            req_text_2.append(p.text)

# print(req_code)
# print(req_name)
# print(req_text)

df_1 = pd.DataFrame({
    "Requirement Codes": req_code_1,
    "Requirement Names": req_name_1,
    "Requirement Texts": req_text_1
    })

df_2 = pd.DataFrame({
    "Requirement Codes": req_code_2,
    "Requirement Names": req_name_2,
    "Requirement Texts": req_text_2
    })

print(df_1)
print(df_2)

sons_similarity = []
son_similarity = []

for i in range(0,len(req_text_2)):
    for j in range(0,len(req_text_1)):
        similarity = SequenceMatcher(None, req_text_1[j], req_text_2[i]).ratio()
        son_similarity.append(similarity)
    sons_similarity.extend(son_similarity)
        # print(son_similarity)

# # print(similarity)
# print(req_text_1[25])
# print(req_text_2[0])
# similarity = SequenceMatcher(None, req_text_1[25], req_text_2[0]).ratio()
print(sons_similarity)

# df_3 = pd.DataFrame({
#     "Fathers Requirements": req_text_1,
#     "Son Requirement": req_text_2[0],
#     "Similarity": sons_similarity
#     })

# print(df_3)

# df_3.to_excel("similarity.xlsx", index=False, engine="openpyxl", sheet_name="Wrapped")

# print(df)

# ##############################################################
# wb = load_workbook("rastreio.xlsx")
# ws = wb["Wrapped"]

# # Set column widths
# ws.column_dimensions['A'].width = 28
# ws.column_dimensions['B'].width = 35
# ws.column_dimensions['C'].width = 80

# # Set wrap text and vertical alignment for data row(s)
# wrap = Alignment(wrap_text=True, vertical="top")

# # Find last row and last column of the DataFrame region
# max_row = ws.max_row
# max_col = ws.max_column

# # Apply wrap to all data cells (skip header at row 1)
# for r in range(2, max_row + 1):
#     for c in range(1, max_col + 1):
#         ws.cell(row=r, column=c).alignment = wrap

# # Optional: Fix row height (comment out to let Excel auto-fit)
# ws.row_dimensions[2].height = 60  # points

# wb.save("rastreio.xlsx")
