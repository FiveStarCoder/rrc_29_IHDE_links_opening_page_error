import os
import re
from openpyxl import load_workbook
 


# ======================================================
# USER INPUTS
# ======================================================
excel_file = "V3_Info_WB_Cleaned_and_Confidence_Level.xlsx"
excel_file = 'V1_Info_WB_Copy 1 m - Copy.xlsm'
pdf_folder = "Project_Files"
excel_folder = pdf_folder
output_excel_filename = "V4_Info_WB_Cleaned_and_Confidence_Level_Links.xlsm"
 
target_sheets = [
    "Overall Project Information",
    "Solar Design Parameters",
    "Civil Design Parameters",
    "BESS Design Parameters",
    "Substation Design Parameters",
    "Transmission Design Parameter",
    "Structural Design Parameters",
    "Wind Parameters",
]
 
# ======================================================
# REGEX PATTERNS
# ======================================================
PDF_PATTERN = re.compile(
    r"(.+?\.pdf)\s*-\s*Page\s*(\d+)",
    re.IGNORECASE
)
 
EXCEL_PATTERN = re.compile(
    r"(.+?\.(xlsx|xlsm|xls))(\s*-\s*Sheet:\s*(.+))?",
    re.IGNORECASE
)
 
# ======================================================
# LOAD WORKBOOK
# ======================================================
wb = load_workbook(excel_file,keep_vba=True)

 
# ======================================================
# PROCESS TARGET SHEETS
# ======================================================
for sheet_name in target_sheets:
    if sheet_name not in wb.sheetnames:
        print(f"⚠️ Sheet not found: {sheet_name}")
        continue
 
    ws = wb[sheet_name]
 
    headers = [cell.value for cell in ws[1]]
    if "Source Location" not in headers:
        print(f"⚠️ 'Source Location' missing in {sheet_name}")
        continue
 
    source_col = headers.index("Source Location") + 1
    review_col = source_col + 1
 
    # --------------------------------------------------
    # INSERT COLUMN IF NEEDED
    # --------------------------------------------------
    if ws.cell(row=1, column=review_col).value != "Review Document":
        ws.insert_cols(review_col)
        ws.cell(row=1, column=review_col).value = "Review Document"
 
    # --------------------------------------------------
    # PROCESS ROWS
    # --------------------------------------------------
    for row in range(2, ws.max_row + 1):
        src_cell = ws.cell(row=row, column=source_col)
        rev_cell = ws.cell(row=row, column=review_col)
 
        if not src_cell.value:
            continue
 
        src_text = str(src_cell.value).strip()
 
        # ==================================================
        # PDF HANDLING - Using absolute path with proper format
        # ==================================================
        pdf_match = PDF_PATTERN.search(src_text)
        if pdf_match:
            ############## Point to be noted ##########
            pdf_name = pdf_match.group(1).strip()
            page = pdf_match.group(2).strip()
            ###########################################
 
            pdf_path = os.path.abspath(os.path.join(pdf_folder, pdf_name))
            if not os.path.exists(pdf_path):
                print(f"⚠️ PDF not found: {pdf_path}")
                continue
 
            # Convert path to proper format for hyperlink
            link = pdf_path + f"#page={page}"
            print("PDF Link:\t", link)

            # rev_cell.value = f"{pdf_name} – Page {page}"
            # rev_cell.hyperlink = link
            # rev_cell.value = f'=HYPERLINK("{link}", "{pdf_name} – Page {page}")'

            ############ NEW Code to insert Comment

            rev_cell.value = f"{pdf_name} – Page {page}"
            from openpyxl.comments import Comment
            comment = Comment(link, "Auto-generated link")
            rev_cell.comment = comment


            rev_cell.style = "Hyperlink"
            print(f"✓ Added PDF link: {pdf_name} (Page {page})")
            print('*'*20)
            continue
        
 
        # ==================================================
        # EXCEL HANDLING
        # ==================================================
        excel_match = EXCEL_PATTERN.search(src_text)
        if excel_match:
            excel_name = excel_match.group(1).strip()
            sheet_name_target = excel_match.group(4)
 
            excel_path = os.path.abspath(os.path.join(excel_folder, excel_name))
            if not os.path.exists(excel_path):
                print(f"⚠️ Excel not found: {excel_path}")
                continue
 
            normalized_path = excel_path.replace('\\', '/')
 
            if sheet_name_target:
                # Format for Excel sheet navigation
                link = f"{normalized_path}#'{sheet_name_target}'!A1"
                display_text = f"{excel_name} – Sheet: {sheet_name_target}"
            else:
                link = f"file:///{normalized_path}"
                display_text = excel_name
 
            rev_cell.value = display_text
            rev_cell.hyperlink = link
            rev_cell.style = "Hyperlink"
            print(f"✓ Added Excel link: {excel_name}")
 

wb.save(output_excel_filename)
print(f"\n✅ Excel updated successfully with document navigation")
print(f"📄 Output file: {output_excel_filename}")