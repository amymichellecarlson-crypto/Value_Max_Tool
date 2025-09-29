import os
import pandas as pd
from google.cloud import bigquery 
from tkinter import filedialog
from docx import Document
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from win32com import client
from docx2pdf import convert
from openpyxl import Workbook 
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
import decimal

# Create a file dialog to select a file 
file_path = r"J:\Department\Specialty SBU\Strategy\Specialty Analytics\Ongoing\Value Max Quote Tool\test files\Hickman_Mill\Hickman_Mill_ Pharmacy Claims.xlsx"
file_loc = os.path.dirname(file_path)
# Get Base filename
file_name = os.path.basename(file_path)

def get_beg_file(file_name):
  file_name2 = file_name.split('.')[0]
  words = file_name2.split('_') + file_name2.split(' ')
  concat = ' '.join(words[:2])
  return concat

file_name = get_beg_file(file_name)

# Read excel into a dataframe
xls = pd.ExcelFile(file_path)

for sheet_name in xls.sheet_names: 
  if "Work" in sheet_name:
    df = xls.parse(sheet_name)
    columns = ['Fill_Date','NDC','Day_Supply','Quantity']
    df = df[columns]
    df['NDC'] = df['NDC'].astype(str)
    df['NDC'] = df['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
    # df['NDC'] = df['NDC'].str.zfill(11)
    df['Fill_Date'] = pd.to_datetime(df['Fill_Date']).dt.date
    df['Day_Supply'] = df['Day_Supply'].astype(str).map(decimal.Decimal)
print(df.dtypes)
print(df.head())
# Initialize a BigQuery client and set table_id
client = bigquery.Client("prod-edap-ws-ae")
table_id = "prod-edap-ws-ae.DL_Specialty.Value_Max_temp2"

# Define the schema for your table
schema = [
    bigquery.SchemaField("Fill_Date", "DATE"),
    bigquery.SchemaField("NDC", "STRING"),
    bigquery.SchemaField("Day_Supply", "NUMERIC"),
    bigquery.SchemaField("Quantity", "FLOAT"),
]

# Load query results directly into BigQuery with the specified schema
job_config = bigquery.LoadJobConfig(
    # source_format=bigquery.SourceFormat.CSV,
    write_disposition=bigquery.WriteDisposition.WRITE_TRUNCATE,
    schema=schema,
)

# Load data from the DataFrame into BigQuery
query_job = client.load_table_from_dataframe(df, table_id, job_config=job_config)

# Waits for the job to complete.
query_job.result()  

# Make an API request.
table = client.get_table(table_id) 
print(
    "Loaded {} rows and {} columns to {}".format(
        table.num_rows, len(table.schema), table_id
    )
)

table_ref = client.get_table(table_id)

# Add table description
table_ref.description = "Used to calculate Value Max"
client.update_table(table_ref, ["description"])

# # SQL query
# query = """
#     with value as (select 
#     dl.Brand_Name,
#     dl.Label_Name,
#     dl.NDC,
#     case 
#         when ldd.LDD = 'Yes' then 'Yes'
#         else 'No'
#       end as LDD,
#     case 
#         when ldd.Access = 'Yes' then 'Yes'
#         when (case 
#                 when ldd.LDD = 'Yes' then 'Yes'
#                 else 'No'
#               end) = 'No' then 'Not LDD'
#         else 'No'
#       end as Access,
#     Case 
#         when icp.Averaging_Cost is null then 0
#         else icp.Averaging_Cost
#       end as Averaging_Cost,
#     Case
#         when (case when ldd.LDD = 'Yes' then 'Yes' else 'No' end) = 'No' then 50
#         when (case when ldd.LDD = 'Yes' then 'Yes' else 'No' end) = 'Yes' 
#           and (case when ldd.Access = 'Yes' then 'Yes' when (case when ldd.LDD = 'Yes' then 'Yes' else 'No' end) = 'No' then 'Not LDD' else 'No' end) = 'Yes' then 50
#         else 0
#       end as Fee,
#     t.Claim_Count,
#     dl.Coinsurance
#     from (select NDC, Sum(case when Day_Supply > 0 then 1 else -1 end) as Claim_Count from `prod-edap-ws-ae.DL_Specialty.Value_Max_temp2` 
#       where Fill_Date >= DATE_SUB(DATE_TRUNC(CURRENT_DATE(), MONTH), INTERVAL 1 YEAR) and Quantity > 0
#       group by NDC
#       having Sum(case when Day_Supply > 0 then 1 else -1 end) > 0) t
#     Join `prod-edap-ws-ae.DL_Specialty.Value_Max_Drug_List` dl on t.NDC = dl.NDC
#     Left Join `prod-edap-ws-ae.DL_Specialty.Value_Max_LDD` ldd on t.NDC = ldd.NDC
#     Left Join `prod-edap-ws-ae.DL_Specialty.Value_Max_ICP` icp on t.NDC = icp.NDC)
#     ,claimsavings as (select 
#       Brand_name,
#       Label_Name,
#       NDC,
#       LDD,
#       Access,
#       Averaging_Cost,
#       Fee,
#       (Fee * Claim_Count) as Fee_Total,
#       ((Averaging_Cost * Coinsurance) * Claim_Count) as Savings
#     from value)
#     ,ordering as (select Brand_name as Label_Name,cast(Claim_count as string) as Claims from value
#     union all
#     select 'Fee' as Label_Name,CONCAT('$ ',FORMAT("%'.2f", sum(cast(Fee_Total as FLOAT64)))) as Claims from claimsavings
#     union all
#     select 'Savings' as Label_Name, CONCAT('$ ',FORMAT("%'.2f", (sum(Savings)- sum(Fee_Total)))) AS Claims from claimsavings
#     order by Label_Name)
#     SELECT * FROM ordering 
#     ORDER BY CASE WHEN label_name IN ('Fee', 'Savings') THEN 2 ELSE 1 END, label_name ASC; 
# """

# try:
#     query_job = client.query(query)
#     dfResult = query_job.to_dataframe()
#     dfResult.rename(columns={'Label_Name': 'LABEL NAME (FDB)', 'Claims': 'CLAIMS'}, inplace=True)

# except Exception as e:
#     print(f"Error executing query: {e}")

# # Load existing Word template 
# template_path = r"J:\Department\Specialty SBU\Product\Value Max\Value_Max_Tool\Templates\Savings Analysis Template.docx"

# def word_document(in_file):
#   doc = Document(template_path)
#   num_rows_to_insert = len(dfResult)

#   table = doc.tables[0]

#   for i in range(num_rows_to_insert):
#     new_row = table.add_row()
#     for col_index, col in enumerate(dfResult.columns):
#       new_cell = new_row.cells[col_index]
#       new_cell.text = str(dfResult.iloc[i][col])
#       # Set the font size to match the existing font size (e.g., 11 points)
#       new_cell.paragraphs[0].runs[0].font.size = Pt(11)

#   shading_elm_1 = parse_xml(r'<w:shd {} w:fill="BFD22B"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[0]._tc.get_or_add_tcPr().append(shading_elm_1)

#   shading_elm_2 = parse_xml(r'<w:shd {} w:fill="BFD22B"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[1]._tc.get_or_add_tcPr().append(shading_elm_2)

#   border_1t = parse_xml(r'<w:top {} w:val="single" w:sz=".5" w:color="BFBFBF"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[0]._tc.get_or_add_tcPr().append(border_1t)

#   border_2t = parse_xml(r'<w:top {} w:val="single" w:sz=".5" w:color="BFBFBF"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[1]._tc.get_or_add_tcPr().append(border_2t)

#   border_1l = parse_xml(r'<w:start {} w:val="single" w:sz=".5" w:color="BFBFBF"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[0]._tc.get_or_add_tcPr().append(border_1l)

#   border_2l = parse_xml(r'<w:start {} w:val="single" w:sz=".5" w:color="BFBFBF"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[1]._tc.get_or_add_tcPr().append(border_2l)

#   border_1r = parse_xml(r'<w:end {} w:val="single" w:sz=".5" w:color="BFBFBF"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[0]._tc.get_or_add_tcPr().append(border_1r)

#   border_2r = parse_xml(r'<w:end {} w:val="single" w:sz=".5" w:color="BFBFBF"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[1]._tc.get_or_add_tcPr().append(border_2r)

#   border_1b = parse_xml(r'<w:bottom {} w:val="single" w:sz="1.5" w:color="0077C8"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[0]._tc.get_or_add_tcPr().append(border_1b)

#   border_2b = parse_xml(r'<w:bottom {} w:val="single" w:sz="1.5" w:color="0077C8"/>'.format(nsdecls('w')))
#   table.rows[-1].cells[1]._tc.get_or_add_tcPr().append(border_2b)

#   paragraph_1 = table.rows[-1].cells[0].paragraphs[0]
#   run_1 = paragraph_1.runs[0]
#   run_1.bold = True

#   paragraph_2 = table.rows[-1].cells[1].paragraphs[0]
#   run_2 = paragraph_2.runs[0]
#   run_2.bold = True

#   paragraph_3 = table.rows[-2].cells[0].paragraphs[0]
#   run_3 = paragraph_3.runs[0]
#   run_3.bold = True

#   paragraph4 = table.rows[-1].cells[0].paragraphs[0]
#   run4 = paragraph4.runs[0]
#   run4.font.size = Pt(12)

#   for table in doc.tables:
#     # Exclude the first and last rows
#     for row in table.rows[1:-2]:  
#       cell = row.cells[1]
#       cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
  
#   doc.save(in_file)

# output_path = f"{file_loc}/{file_name} Value Max Savings Analysis"
# in_file = output_path + ".docx"
# out_file = output_path + ".pdf"
# out_xls_file = f"{file_loc}/MFC - {file_name}.xlsx"

# def convert_to_pdf(in_file, out_file):
#   convert(in_file,out_file)
#   print("Word and PDF saved successfully")

# word_document(in_file)
# convert_to_pdf(in_file, out_file)

# # Your BigQuery query 
# query = """ 
#     with value as (select 
#     dl.Brand_Name,
#     dl.Label_Name,
#     dl.NDC,
#     case 
#         when ldd.LDD = 'Yes' then 'Yes'
#         else 'No'
#       end as LDD,
#     case 
#         when ldd.Access = 'Yes' then 'Yes'
#         when (case 
#                 when ldd.LDD = 'Yes' then 'Yes'
#                 else 'No'
#               end) = 'No' then 'Not LDD'
#         else 'No'
#       end as Access,
#     Case 
#         when icp.Averaging_Cost is null then 0
#         else icp.Averaging_Cost
#       end as Averaging_Cost,
#     Case
#         when (case when ldd.LDD = 'Yes' then 'Yes' else 'No' end) = 'No' then 50
#         when (case when ldd.LDD = 'Yes' then 'Yes' else 'No' end) = 'Yes' 
#           and (case when ldd.Access = 'Yes' then 'Yes' when (case when ldd.LDD = 'Yes' then 'Yes' else 'No' end) = 'No' then 'Not LDD' else 'No' end) = 'Yes' then 50
#         else 0
#       end as Fee,
#     t.Claim_Count,
#     dl.Coinsurance
#     from (select NDC, Sum(case when Day_Supply > 0 then 1 else -1 end) as Claim_Count from `prod-edap-ws-ae.DL_Specialty.Value_Max_temp2` 
#       where Fill_Date >= DATE_SUB(DATE_TRUNC(CURRENT_DATE(), MONTH), INTERVAL 1 YEAR) and Quantity > 0
#       group by NDC
#       having Sum(case when Day_Supply > 0 then 1 else -1 end) > 0) t
#     Join `prod-edap-ws-ae.DL_Specialty.Value_Max_Drug_List` dl on t.NDC = dl.NDC
#     Left Join `prod-edap-ws-ae.DL_Specialty.Value_Max_LDD` ldd on t.NDC = ldd.NDC
#     Left Join `prod-edap-ws-ae.DL_Specialty.Value_Max_ICP` icp on t.NDC = icp.NDC)
#     select NDC as NDC11,
#     '' as GPI,
#     '' as Brand_Generic,
#     Brand_Name,
#     '' as Therapy_Class,
#     Claim_Count,
#     '' as Full_AWP,
#     '' as Ingredient_Cost,
#     CAP_Review as Total_Copay_Assistance
#     from value v
#     left join `prod-edap-ws-ae.DL_Specialty.Value_Max_CAP` cap on v.Brand_Name = cap.Medication_Name
#     order by Brand_Name
#  """ 
# # Execute the query and store results in a DataFrame 
# df = client.query(query).to_dataframe() 
# df['NDC11'] = pd.to_numeric(df['NDC11'])
# df.rename(columns={'NDC11': 'NDC11','GPI': 'GPI','Brand_Generic': 'Brand/Generic','Brand_Name': 'Drug Name',
#                    'Therapy_Class': 'Therapy Class','Claim_Count': 'Claim Count','Full_AWP': 'Full AWP',
#                    'Ingredient_Cost': 'Ingredient Cost','Total_Copay_Assistance': 'Total Copay Assistance'}, inplace=True)

# # Create a new Excel workbook 
# workbook = Workbook() 
# worksheet = workbook.active 
# worksheet.title = 'Sheet1' 

# # Write DataFrame to Excel 
# for r in dataframe_to_rows(df, index=False, header=True): 
#   worksheet.append(r) 
# # Define font styles 
# font_12pt_times = Font(name='Times New Roman', size=12, color='FFFFFF') 
# font_11pt_calibri = Font(name='Calibri', size=11, color='000000') 
# # Define fill colors 
# fill_color_305496 = PatternFill(start_color='305496', end_color='305496', fill_type='solid') 
# fill_color_d9e1f2 = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid') 
# # Set font styles and fill colors for the top row and the rest of the cells 
# for row in worksheet.iter_rows(min_row=1, max_row=1, min_col=1, max_col=9): 
#   for cell in row: 
#     cell.font = font_12pt_times 
#     cell.fill = fill_color_305496 
#     cell.alignment = Alignment(horizontal='center', vertical='center')

# for row in worksheet.iter_rows(min_row=2,min_col=9, max_row=150, max_col=9):
#   for cell in row:
#     cell.number_format = '$#,##0'

# for row in worksheet.iter_rows(min_row=2,min_col=1, max_col=1):
#   for cell in row:
#     cell.number_format = '0'

# for row in worksheet.iter_rows(min_row=2, min_col=9, max_col=9):
#   for cell in row:
#     if cell.value is None and worksheet.cell(row=cell.row, column=1).value is not None:
#       cell.value = "Unknown"        

# for row in worksheet.iter_rows(min_row=2, max_row=150, min_col=1, max_col=9): 
#   for cell in row: 
#     cell.font = font_11pt_calibri 
#     cell.fill = fill_color_d9e1f2
#     cell.alignment = Alignment(horizontal='center', vertical='center')

# # Add black gridlines around all cells 
# thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin')) 
# for row in worksheet.iter_rows(min_row=2, max_row=150, min_col=1, max_col=9): 
#   for cell in row: 
#     cell.border = thin_border

# column_widths = {'A': 20.57,	'B': 21.43,	'C': 15,	'D': 21.71,	'E': 14.29,	'F': 16.14,	'G': 21.29,	'H': 15.86,	'I': 23.57}
# for col, width in column_widths.items():
#   worksheet.column_dimensions[col].width = width

# worksheet.row_dimensions[1].height = 45.00
# # Save the Excel file 
# workbook.save(out_xls_file)

# print("Excel saved successfully")

# input("Press enter to close...")