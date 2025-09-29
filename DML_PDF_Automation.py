import pandas as pd
import os
from datetime import datetime
from dateutil.relativedelta import relativedelta
import sys
import re
import shutil
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx2pdf import convert
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from docx.enum.text import WD_ALIGN_PARAGRAPH
from tkinter import Tk, filedialog

if not sys.warnoptions:
    import warnings
    warnings.simplefilter("ignore")

# Check if file paths are provided as command line arguments
if len(sys.argv) > 1:
    # Multiple files were dragged and dropped onto the exe, get the file paths
    file_paths = sys.argv[1:]
else:
    # No files were dragged and dropped, open a file dialog
    root = Tk()
    root.withdraw()  # Hide the main window
    file_paths = filedialog.askopenfilenames(title='Select files...')  
# file_paths = [
#         r'J:\Department\Specialty Fee Schedules\Commercial\BCBS Minnesota\BCBSMN_Accredo_FS_20241204.xlsx',   
# ]
# Path to Drug Name crosswalk file
dn_file_path = r'J:\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\DrugNames.xlsx'

# Date variables
current_date = datetime.now()
next_month_date = current_date + relativedelta(months=1)
year = next_month_date.year
file_date = f"{next_month_date.month}_1_{year % 100}"
month = f"{next_month_date.month}-{next_month_date.strftime('%B')}"
output_loc = f"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\{year}\\{month}"

# Function to save Word doc as PDF
def convert_to_pdf(in_file, out_file):
  convert(in_file,out_file)
  print("Word and PDF saved successfully")

# Function to clean column names (ie: remove #()\/?& and replace spaces with _)
def Clean_columns(df):
    df['NDC'] = df['NDC'].astype(str)
    df['NDC'] = df['NDC'].str.replace('\\.0','', regex=True).str.zfill(11)
    df.columns = df.columns.str.replace(' ', '_').str.replace('#', '').str.replace('(', '').str.replace(')', '').str.replace('\\', '_').str.replace('/', '_').str.replace('-', '_').str.replace('?', '').str.replace('.', '').str.replace('&', 'and')
    return df

# Function to sort dataframe
def custom_sort(col):
    return col.str.replace('◸', '').str.replace('-', '').str.lower()

# Function to replace the date of 7/1/24 with the first of the next month (ie: if run on 8/16/24 with insert date of 09/01/2024)
def replace_footer_date(footer):
    # Define the search terms
    search_terms = ["7/1/24", "07/01/2024", "7/01/2024", "7/1/2024"]
    # Get today's date
    current_date = datetime.now()
    # Calculate the first day of next month
    next_month_date = current_date + relativedelta(months=1, day=1)
    # Format the first of next month as "08/01/2024"
    formatted_date = next_month_date.strftime("%m/%d/%Y")
    for paragraph in footer.paragraphs:
        for term in search_terms:
            if term in paragraph.text:
                # Replace the search term with the formatted date
                paragraph.text = paragraph.text.replace(term, formatted_date)

# Function to insert dataframe into Word doc table for HCSC
def word_documentHCSC(in_file,result_dfm,result_dfp,template):
    doc = Document(template)

    for section in doc.sections:
        replace_footer_date(section.footer)
        if section.first_page_footer:
            replace_footer_date(section.first_page_footer)
        if section.even_page_footer:
            replace_footer_date(section.even_page_footer)
    
    even_row_color = "DBE5F1"

    num_rows_to_insert = len(result_dfp)
    table = doc.tables[0]

    for i in range(num_rows_to_insert):
        new_row = table.add_row()
        new_row.height = Inches(0.16)
        
        for col_index, col in enumerate(result_dfp.columns):
            new_cell = new_row.cells[col_index]
            new_cell.text = str(result_dfp.iloc[i][col])
            new_cell.paragraphs[0].runs[0].font.name = "Arial"
            new_cell.paragraphs[0].runs[0].font.size = Pt(7.5)
            # Set row color
            if i % 2 == 0:
                row_color = even_row_color
                new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), row_color)))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:top {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:bottom {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:start {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:end {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
    
    num_rows_to_insert = len(result_dfm)
    table = doc.tables[1]

    for i in range(num_rows_to_insert):
        new_row = table.add_row()
        new_row.height = Inches(0.16)
        
        for col_index, col in enumerate(result_dfm.columns):
            new_cell = new_row.cells[col_index]
            new_cell.text = str(result_dfm.iloc[i][col])
            new_cell.paragraphs[0].runs[0].font.name = "Arial"
            new_cell.paragraphs[0].runs[0].font.size = Pt(7.5)
            # Set row color
            if i % 2 == 0:
                row_color = even_row_color
                new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), row_color)))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:top {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:bottom {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:start {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))
            new_cell._element.get_or_add_tcPr().append(parse_xml(r'<w:end {} w:val="single" w:sz=".5" w:color="95B3D7"/>'.format(nsdecls('w'))))

    for table in doc.tables:
        for row in table.rows:  
            cell = row.cells[2]
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    
        
    doc.save(in_file) 

# Function to insert list into Word doc for all clients except HCSC
def word_document(in_file,result,result_df,template):
    doc = Document(template)

    for section in doc.sections:
        replace_footer_date(section.footer)
        if section.first_page_footer:
            replace_footer_date(section.first_page_footer)
        if section.even_page_footer:
            replace_footer_date(section.even_page_footer)

    if 'Cambia' in in_file:
        paragraph = doc.add_paragraph()
    else:
        paragraph = doc.paragraphs[0]

    for index, item in enumerate(result):
        if item in result_df['Core_Category'].values:
            if index > 0:
                run.add_break()
            else:
                pass
            run = paragraph.add_run(item)
            run.font.name = 'Arial'
            run.font.size = Pt(9)
            run.bold = True
            if 'COUPE HEALTH' in template:
                pass
            else:
                run.underline = True
            run.font.color.rgb = RGBColor(0, 0, 0)
               
        else:

            item_str = item[0] if isinstance(item, list) and len(item) > 0 else item

            if '</u>' in item_str:
                run = paragraph.add_run(item_str.replace('<u>', '').replace('</u>', ''))
                run.font.underline = True
            else:
                run = paragraph.add_run(item_str)
            
            # Common font settings
            run.font.name = 'Arial'
            run.font.size = Pt(7.5)
            run.font.color.rgb = RGBColor(0, 0, 0)

        run.add_break()
        
    doc.save(in_file)

# Function to create file-related variables for output
def variables(template):
    template_base_name = os.path.basename(template).split('.')[0]
    template_file_name = template_base_name
    output_path = f"{output_loc}\\{template_file_name}_{file_date}"
    in_file = output_path + ".docx"
    out_file = output_path + ".pdf"
    if 'HCSC_Accredo_FS' in file_name:
        word_documentHCSC(in_file,result_dfm,result_dfp,template)
    else:
        if 'COUPE HEALTH' in template:
           word_document(in_file,result_CH,result_df_CH,template) 
        else:
            word_document(in_file,result,result_df,template)
    
    convert_to_pdf(in_file, out_file)
    move_doc_file_path = r'J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\WordDocs'
    shutil.move(in_file, os.path.join(move_doc_file_path, os.path.basename(in_file)))

# Dictionary mapping Brand_Name to PDF Name
dfps = pd.read_excel(dn_file_path, sheet_name="PrimeStandard")
dfks = pd.read_excel(dn_file_path, sheet_name="KS_ND_NE_WY")
dfcm = pd.read_excel(dn_file_path, sheet_name="CM")
dfmn = pd.read_excel(dn_file_path, sheet_name="MN")
dfhc = pd.read_excel(dn_file_path, sheet_name="HCSC")
dfhz = pd.read_excel(dn_file_path, sheet_name="Horizon")
dfal = pd.read_excel(dn_file_path, sheet_name="AL")
dfigrx = pd.read_excel(dn_file_path, sheet_name="IGRx")
dfspu = pd.read_excel(dn_file_path, sheet_name="SpanishCatConv")

# Create Lists from the above mapping
brand_to_pdf = {b: a for b, a in zip(dfps['Brand_Name'], dfps['PDF NAME'])}
brand_to_pdf_KS_ND_NE_WY = {b: a for b, a in zip(dfks['Brand_Name'], dfks['PDF NAME'])}
brand_to_pdf_CM = {b: a for b, a in zip(dfcm['Brand_Name'], dfcm['PDF NAME'])}
brand_to_pdf_MN = {b: a for b, a in zip(dfmn['Brand_Name'], dfmn['PDF NAME'])}
brand_to_pdf_HCSC = {b: a for b, a in zip(dfhc['Brand_Name'], dfhc['PDF NAME'])}
brand_to_pdf_HZ = {b: a for b, a in zip(dfhz['Brand_Name'], dfhz['PDF NAME'])}
brand_to_pdf_AL = {b: a for b, a in zip(dfal['Brand_Name'], dfal['PDF NAME'])}
brand_to_pdf_igrx = {b: a for b, a in zip(dfigrx['Brand_Name'], dfigrx['PDF NAME'])}

# Funtion to clean up drug names (ie: "TALTZ        INJ 80MG/ML" becomes "TALTZ")
def clean_drug_name(drug_name):
    # Define the keywords to remove
    keywords = [' CAP', ' PT   PAK', ' INJ', ' SPRKL', ' TAB', ' PAK', ' KIT', ' SOL', ' GEL', ' SUS', ' LIQ', ' POW', ' NEB', ' CON', ' IMP', ' MIS', ' GRA', 
                ' PKG', ' INT', ' INH', ' IUD', ' OIN', ' CHW', ' WAF', ' SUB', ' 1PN', ' 1PEN', ' 1SYR', ' 2PN', ' 2PEN', ' 2SYR', ' 2-SYR', ' 2-DAY', 
                ' 2-PEN', ' 7DAY', ' 200', ' 300', ' 400', ' 600', ' 250', ' PREFL', ' START', ' PEN', ' UNO', ' PSOR', ' MINI', ' SRCLK', ' PUSH', 
                ' PEDIA', ' SENS', '-CROH', '-PED', '-PLAQ', ' CROHN', ' PLAQU', ' PACK', ' REFIL', ' TITRTN', ' LOZ']

    # Remove the keywords and everything after them
    for keyword in keywords:
        drug_name = re.sub(rf'\s*{keyword}.*', '', drug_name)
    
    return drug_name.strip()
def clean_drug_name_igrx(drug_name):
    # Define the keywords to remove
    keywords = [' CAP', ' PT   PAK', ' INJ', ' SPRKL', ' TAB', ' PAK', ' KIT', ' SOL', ' GEL', ' SUS', ' LIQ', ' POW', ' NEB', ' CON', ' IMP', ' MIS', ' GRA', 
                ' PKG', ' INT', ' INH', ' IUD', ' OIN', ' CHW', ' WAF', ' SUB', ' 1PN', ' 1PEN', ' 1SYR', ' 2PN', ' 2PEN', ' 2SYR', ' 2-SYR', ' 2-DAY', 
                ' 2-PEN', ' 7DAY', ' 200', ' 300', ' 400', ' 600', ' 250', ' PREFL', ' START', ' PEN', ' UNO', ' PSOR', ' MINI', ' SRCLK', ' PUSH', 
                ' PEDIA', ' SENS', '-CROH', '-PED', '-PLAQ', ' CROHN', ' PLAQU', ' PACK', ' REFIL', ' TITRTN', ' LOZ', ' SPR', ' SPRY', ' CHW', ' GEL', ' CRE', ' LIQ',
                ' LOT', ' PAD', ' CR', ' ER', ' XR']

    # Remove the keywords and everything after them
    for keyword in keywords:
        drug_name = re.sub(rf'\s*{keyword}.*', '', drug_name)
    
    return drug_name.strip()

# Funtions to correct drug names that need a different name than would be acheived in the clean_drug_name function (ie: "KISQALI 200  PAK FEMARA" should be "KISQALI FEMARA")
# PrimeStandard naming function
def modified_clean_drug_name(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf:
        return brand_to_pdf[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# KS ND NE and WY naming function
def modified_clean_drug_name_KS_ND_NE_WY(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_KS_ND_NE_WY:
        return brand_to_pdf_KS_ND_NE_WY[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# Cambia naming function
def modified_clean_drug_name_CM(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_CM:
        return brand_to_pdf_CM[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# MN naming function    
def modified_clean_drug_name_MN(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_MN:
        return brand_to_pdf_MN[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# HCSC naming function
def modified_clean_drug_name_HCSC(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_HCSC:
        return brand_to_pdf_HCSC[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# HZ naming function    
def modified_clean_drug_name_HZ(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_HZ:
        return brand_to_pdf_HZ[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# AL naming function
def modified_clean_drug_name_AL(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_AL:
        return brand_to_pdf_AL[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name(drug_name)

# IGRx naming function
def modified_clean_drug_name_IGRx(drug_name):
    # Check if drug_name is in the brand_to_pdf dictionary
    if drug_name in brand_to_pdf_igrx:
        return brand_to_pdf_igrx[drug_name]
    else:
        # Otherwise, apply the original clean_drug_name function
        return clean_drug_name_igrx(drug_name)
    
for file_path in file_paths:
    file_base_name = os.path.basename(file_path).split('.')[0]
    file_name = file_base_name[:-9]
    xls = pd.ExcelFile(file_path)
    filtered_sheet_names_ld = [sheet_name for sheet_name in xls.sheet_names if "accredo" in sheet_name.lower() and "detail" not in sheet_name.lower() and "ld" in sheet_name.lower()]
    filtered_sheet_names = [sheet_name for sheet_name in xls.sheet_names if "accredo" in sheet_name.lower() and "detail" not in sheet_name.lower() and "ld" not in sheet_name.lower() and "medical" not in sheet_name.lower()]
    filtered_sheet_names_med = [sheet_name for sheet_name in xls.sheet_names if "accredo" in sheet_name.lower() and "detail" not in sheet_name.lower() and "ld" not in sheet_name.lower() and "medical" in sheet_name.lower()]
    filtered_sheet_names_fert = [sheet_name for sheet_name in xls.sheet_names if "horizon_fertility" in sheet_name.lower() and "detail" not in sheet_name.lower()]
    filtered_sheet_names_igrx = [sheet_name for sheet_name in xls.sheet_names if "detail" not in sheet_name.lower()]

    # Processing the Prime Standard Accredo file, produces 3 PDFs (AHA, BlueLink, and Prime Therapeutics Specialty)
    if 'Prime Standard Accredo FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            dfld = dfld[columns]
            dfld['LD_Y_N'] = 'Y'
        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df = df[columns]
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name2']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\AHA_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BlueLink_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Prime_Therapeutics_Specialty_DML.docx"
                        variables(template)

    # Processing the Cambia file, produces 6 PDFs (Cambia Asuris, Cambia Bridgespan, Cambia Idaho, Cambia Oregon, Cambia Utah, Cambia Washington)
    if 'CAMBIA_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Category','Drug_Name','Brand_Generic','Force_Fill_DML','ROA','Change_Field_1','Active__Obsolete__Medical']
            dfld = dfld[columns]
            dfld.columns = ['Core_Category', 'Brand_Name', 'Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both']
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Category','Drug_Name','Brand_Generic','Force_Fill_DML','ROA','Change_Field_1','Active__Obsolete__Medical']
            df = df[columns]
            df.columns = ['Core_Category', 'Brand_Name', 'Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both']
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic, adds * if LD_Y_N equals Y, and adds (M) if Pharm_Med_Both equals MEDICAL
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_CM(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        result_df['Drug_Name3'] = result_df.apply(lambda row: row['Drug_Name2'] + ' (M)' if row['Pharm_Med_Both'] == 'MEDICAL' else row['Drug_Name2'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name3','Pharm_Med_Both']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category','Pharm_Med_Both']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name3']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Cambia_Asuris_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Cambia_Bridgespan_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Cambia_Idaho_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Cambia_Oregon_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Cambia_Utah_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\Cambia_Washington_DML.docx"
                        variables(template)

    # Processing the Horizon Accredo file, produces 1 PDF (BCBSNJ)
    if 'Horizon_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            dfld = dfld[columns]
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df = df[columns]
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_HZ(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name2']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines template for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSNJ_DML.docx"
                        variables(template)

    # Processing the Horizon file, produces 1 PDF (BCBSNJ Fertility)
    if 'Horizon_FS' in file_name:
        # Reads non LD sheet, cleans column names, and limits columns to only those necessary for this process
        for sheet_name in filtered_sheet_names_fert:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Brand_Name','DML','Change_Field_1']
            df = df[columns]
            df['Core_Category'] = 'Fertility and Pregnancy'

            # Checks to ensure the df dataframe exists
            if 'df' in locals() or 'df' in globals():
                result_df = df.astype(str)
                result_df.replace('nan', '', inplace=True)
                result_df.replace('Nan', '', inplace=True)

                result_df = result_df[result_df['DML'] == 'YES']
                result_df = result_df[result_df['Change_Field_1'] != 'Term']
                result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_HZ(row['Brand_Name']), axis=1)
                drug_list = ['CETRORELIX', 'CHORIONIC GONADOTROPIN', 'CLOMIPHENE CITRATE', 'LEUPROLIDE ACETATE', 'NOVAREL', 'PREGNYL']

                # Check if each drug name exists in df['Drug_Name'] and convert to lowercase if found
                for drug in drug_list:
                    if drug in result_df['Drug_Name'].values:
                        result_df.loc[result_df['Drug_Name'] == drug, 'Drug_Name'] = result_df.loc[result_df['Drug_Name'] == drug, 'Drug_Name'].str.lower()
                columns = ['Core_Category','Drug_Name']
                result_df = result_df[columns]          
                result_df = result_df.drop_duplicates()
                result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                result =[]
                current_category = None

                for _, row in result_df.iterrows():
                    if row['Core_Category'] != current_category:
                        result.append([row['Core_Category']])
                        current_category = row['Core_Category']
                    result.append([row['Drug_Name']])

                template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSNJ_Fertility_DML.docx"
                variables(template)

    # Processing the HCSC Accredo file, produces 8 PDFs (BCBSIL, BCBSTX, BCBSNM, BCBSOK, BCBSMT, WHP, SPU WHP, SPU BCBSTX)
    if 'HCSC_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both']
            dfld = dfld[columns]
            dfld['ROA'] = dfld['ROA'].fillna('NA')
            dfld.columns = ['Core_Category', 'Brand_Name', 'Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both']
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:    
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both']
            df = df[columns]
            df['ROA'] = df['ROA'].fillna('NA')
            df.columns = ['Core_Category', 'Brand_Name', 'Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both']
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Modifies drug name using functions
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_HCSC(row['Brand_Name']), axis=1)
                        result_dfp = result_df[result_df['Pharm_Med_Both'].isin(['PHARM', 'BOTH'])]
                        result_dfm = result_df[result_df['Pharm_Med_Both'].isin(['MED', 'BOTH'])]
                        result_dfp.loc[(result_dfp['ROA'].isin(['EX', 'OR'])) & (result_dfp['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Drug_Name','Core_Category', 'ROA']
                        result_dfp = result_dfp[columns]
                        result_dfp = result_dfp.drop_duplicates()
                        result_dfp = result_dfp.sort_values(by=['Drug_Name','Core_Category', 'ROA'],key=lambda col: col.str.lower())
                        result_dfp = result_dfp.sort_values(by=['Drug_Name','Core_Category', 'ROA'], key=custom_sort)
                        result_dfm = result_dfm[columns]
                        result_dfm = result_dfm.drop_duplicates()
                        result_dfm = result_dfm.sort_values(by=['Drug_Name','Core_Category', 'ROA'],key=lambda col: col.str.lower())
                        result_dfm = result_dfm.sort_values(by=['Drug_Name','Core_Category', 'ROA'], key=custom_sort)
                        result =[]

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSIL_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSTX_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\WHP_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSNM_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSMT_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSOK_DML.docx"
                        variables(template)

                        # Maps categories from English to Spanish
                        category_mapping = {b: a for b, a in zip(dfspu['Core Category'], dfspu['Spanish Core Category'])}                
                        result_dfp['Core_Category'] = result_dfp['Core_Category'].map(category_mapping)
                        result_dfp.replace('nan', '', inplace=True)
                        result_dfp.replace('Nan', '', inplace=True)
                        result_dfm['Core_Category'] = result_dfm['Core_Category'].map(category_mapping)
                        result_dfm.replace('nan', '', inplace=True)
                        result_dfm.replace('Nan', '', inplace=True)

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\SPU_WHP_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\SPU_BCBSTX_DML.docx"
                        variables(template)

    # Processing the BCBSWY Accredo file, produces 1 PDF (BCBSWY)
    if 'BCBSWY_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            dfld = dfld[columns]
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df = df[columns]
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_KS_ND_NE_WY(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name2']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSWY_DML.docx"
                        variables(template)

    # Processing the BCBSNE Accredo file, produces 2 PDFs (BCBSNE, HDR)
    if 'BCBSNE_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            dfld = dfld[columns]
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df = df[columns]
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_KS_ND_NE_WY(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name2']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSNE_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\HDR_DML.docx"
                        variables(template)

    # Processing the BCBSND Accredo file, produces 2 PDFs (BCBSND, National Alliance)
    if 'BCBSND_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','Change_Field_1']
            dfld = dfld[columns]
            dfld['ROA'] = 'ZZ'
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            dfld = dfld[columns]
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df = df[columns]
            df.columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR', 'ZZ'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_KS_ND_NE_WY(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name2']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSND_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\National_Alliance_DML.docx"
                        variables(template)

    # Processing the BCBSKS Accredo file, produces 1 PDF (BCBSKS)
    if 'BCBSKS_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            dfld = dfld[columns]
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1']
            df = df[columns]
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_KS_ND_NE_WY(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name2']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines template for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSKS_DML.docx"
                        variables(template)

    # Processing the BCBSMN Accredo file, produces 2 PDFs (BCBSMN, BCBSMN Medicaid, BCBSMN Coupe Health)
    if 'BCBSMN_Accredo_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','BCBSMN_DML','ROA','Change_Field_1','Pharm_Med_Both','Prime_Specialty_Access']
            dfld = dfld[columns]
            dfld.columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both','Prime_Specialty_Access']
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','BCBSMN_DML','ROA','Change_Field_1','Pharm_Med_Both','Prime_Specialty_Access']
            df = df[columns]
            df.columns = ['Core_Category', 'Brand_Name', 'Brand_Generic','DML','ROA','Change_Field_1','Pharm_Med_Both','Prime_Specialty_Access']
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic, adds * if LD_Y_N equals Y, and adds ◸ if Pharm_Med_Both is equal to MED or BOTH
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_MN(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        result_df['Drug_Name3'] = result_df.apply(lambda row: row['Drug_Name2'] + ' ◸' if row['Pharm_Med_Both'] in ['MED','BOTH'] else row['Drug_Name2'], axis=1)
                        result_df_CH = result_df
                        result_df_CH['Drug_Name4'] = result_df.apply(lambda row: f"{row['Drug_Name3']}</u>" if row['Prime_Specialty_Access'] == 'YES' else row['Drug_Name3'], axis=1)
                        
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name2','Drug_Name3','Drug_Name4','Pharm_Med_Both']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        result_df_CH = result_df_CH[columns]
                        result_df_CH = result_df_CH.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category','Pharm_Med_Both']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        result_df_CH = result_df_CH.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category','Pharm_Med_Both']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # If two records have the same Drug_Name, Core_Category and one has ◸ but the other does not, keep only the ◸ record
                        result_df = result_df.groupby(['Drug_Name2', 'Core_Category']).apply(lambda group: group[group['Pharm_Med_Both'].isin(['MED', 'BOTH'])] if any(item in group['Pharm_Med_Both'].values for item in ['MED', 'BOTH']) else group).reset_index(drop=True)
                        result_df_CH = result_df_CH.groupby(['Drug_Name2', 'Core_Category']).apply(lambda group: group[group['Pharm_Med_Both'].isin(['MED', 'BOTH'])] if any(item in group['Pharm_Med_Both'].values for item in ['MED', 'BOTH']) else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name3']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        columns_CH = ['Core_Category','Drug_Name4']
                        result_df_CH = result_df_CH[columns_CH]
                        result_df_CH.columns = ['Core_Category','Drug_Name']
                        result_df_CH = result_df_CH.drop_duplicates()
                        result_df_CH = result_df_CH.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df_CH = result_df_CH.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        result_CH =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])
                        
                        for _, row in result_df_CH.iterrows():
                            if row['Core_Category'] != current_category:
                                result_CH.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result_CH.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSMN_DML.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSMN_DML_Medicaid.docx"
                        variables(template)

                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\BCBSMN_DML_COUPE HEALTH.docx"
                        variables(template)

    # Processing the BCBSAL Accredo file, produces 1 PDF (PrimeTherapeutics_Self_Admin)
    if 'BCBSAL_ACCREDO_FS' in file_name:
        # Reads LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to Y
        for sheet_name in filtered_sheet_names_ld: 
            dfld = xls.parse(sheet_name)
            dfld = Clean_columns(dfld)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Add_Drug_to_Pharmacy_DML_PDF','Add_Drug_to_PDF_with_PA_Indicator']
            dfld = dfld[columns]
            dfld.columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Add_Drug_to_DML_PDF','Add_Drug_to_PDF_with_PA_Indicator']
            dfld['LD_Y_N'] = 'Y'

        # Reads non LD sheet, cleans column names, limits columns to only those necessary for this process, and creates LD_Y_N column set to N
        for sheet_name in filtered_sheet_names:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Add_Drug_to_Pharmacy_DML_PDF','Add_Drug_to_PDF_with_PA_Indicator']
            df = df[columns]
            df.columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Add_Drug_to_DML_PDF','Add_Drug_to_PDF_with_PA_Indicator']
            df['LD_Y_N'] = 'N'

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = pd.concat([df, dfld], ignore_index=True)
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES, change field 1 not equal to Term, and Add_Drug_to_DML_PDF equal to YES
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        result_df = result_df[result_df['Add_Drug_to_DML_PDF'] == 'YES']
                        # Changes CANCER core category to CANCER-ORAL or CANCER-INJECTABLE based on ROA value
                        result_df.loc[(result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-ORAL'
                        result_df.loc[(~result_df['ROA'].isin(['EX', 'OR'])) & (result_df['Core_Category'] == 'CANCER'), 'Core_Category'] = 'CANCER-INJECTABLE'
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic, adds * if LD_Y_N equals Y, and adds (PA) if Add_Drug_to_PDF_with_PA_Indicator equals YES
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_AL(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['LD_Y_N'] == 'Y' else row['Drug_Name1'], axis=1)
                        result_df['Drug_Name3'] = result_df.apply(lambda row: row['Drug_Name2'] + ' (PA)' if row['Add_Drug_to_PDF_with_PA_Indicator'] == 'YES' else row['Drug_Name2'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','LD_Y_N','Drug_Name3','Add_Drug_to_PDF_with_PA_Indicator']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category','Add_Drug_to_PDF_with_PA_Indicator']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Add_Drug_to_PDF_with_PA_Indicator, keep only the (PA) record
                        result_df = result_df.groupby(['Drug_Name', 'LD_Y_N', 'Core_Category']).apply(lambda group: group[group['Add_Drug_to_PDF_with_PA_Indicator'] == 'YES'] if 'YES' in group['Add_Drug_to_PDF_with_PA_Indicator'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name3']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\PrimeTherapeutics_Self_Admin_DML.docx"
                        variables(template)

    # Processing the BCBSAL Accredo file, produces 1 PDF (PrimeTherapeutics_Provider)
    if 'BCBSAL_ACCREDO_FS' in file_name:
        # Reads non LD sheet, cleans column names, and limits columns to only those necessary for this process
        for sheet_name in filtered_sheet_names_med:        
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            columns = ['Core_Category','Brand_Name','Drug_Type_Brand_Generic','DML','ROA','Change_Field_1','Add_Drug_to_MED_DML_PDF','Add_Drug_to_PDF_with_PA_Indicator','Limited_Distribution']
            df = df[columns]
            df.columns = ['Core_Category','Brand_Name','Brand_Generic','DML','ROA','Change_Field_1','Add_Drug_to_DML_PDF','Add_Drug_to_PDF_with_PA_Indicator','Limited_Distribution']

            # Checks to ensure the dfld dataframe exists
            if 'dfld' in locals() or 'dfld' in globals():
                # Checks to ensure the df dataframe exists
                if 'df' in locals() or 'df' in globals():
                    result_df = df
                    result_df = result_df.astype(str)
                    result_df.replace('nan', '', inplace=True)
                    result_df.replace('Nan', '', inplace=True)

                    # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                    if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                        print("Core Category contains blank values. Please update and rerun.")
                        input("Press any key to close...")
                    else:
                        # Filters dataframe to include only DML equal to YES, change field 1 not equal to Term, and Add_Drug_to_DML_PDF equal to YES
                        result_df = result_df[result_df['DML'] == 'YES']
                        result_df = result_df[result_df['Change_Field_1'] != 'Term']
                        result_df = result_df[result_df['Add_Drug_to_DML_PDF'] == 'YES']
                        # Changes CANCER core category to ONCOLOGY
                        result_df['Core_Category'] = result_df['Core_Category'].replace('CANCER', 'ONCOLOGY')
                        # Modifies drug name using functions, determines upper or lower case based on Brand_Generic, adds * if LD_Y_N equals Y, and adds (PA) if Add_Drug_to_PDF_with_PA_Indicator equals YES
                        result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_AL(row['Brand_Name']), axis=1)
                        result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                        result_df['Drug_Name2'] = result_df.apply(lambda row: row['Drug_Name1'] + ' *' if row['Limited_Distribution'] == 'YES' else row['Drug_Name1'], axis=1)
                        result_df['Drug_Name3'] = result_df.apply(lambda row: row['Drug_Name2'] + ' (PA)' if row['Add_Drug_to_PDF_with_PA_Indicator'] == 'YES' else row['Drug_Name2'], axis=1)
                        # Limits fields to necessary fields, removes duplicate records
                        columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','Limited_Distribution','Drug_Name3','Add_Drug_to_PDF_with_PA_Indicator']
                        result_df = result_df[columns]
                        result_df = result_df.drop_duplicates()
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                        result_df = result_df.groupby(['Drug_Name', 'Limited_Distribution', 'Core_Category','Add_Drug_to_PDF_with_PA_Indicator']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                        # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Add_Drug_to_PDF_with_PA_Indicator, keep only the (PA) record
                        result_df = result_df.groupby(['Drug_Name', 'Limited_Distribution', 'Core_Category', 'Brand_Generic']).apply(lambda group: group[group['Add_Drug_to_PDF_with_PA_Indicator'] == 'YES'] if 'YES' in group['Add_Drug_to_PDF_with_PA_Indicator'].values else group).reset_index(drop=True)
                        # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                        columns = ['Core_Category','Drug_Name3']
                        result_df = result_df[columns]
                        result_df.columns = ['Core_Category','Drug_Name']
                        result_df = result_df.drop_duplicates()
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                        result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort)

                        result =[]
                        current_category = None

                        # Inserts core category as header for each list, so data is all in a single column
                        for _, row in result_df.iterrows():
                            if row['Core_Category'] != current_category:
                                result.append([row['Core_Category']])
                                current_category = row['Core_Category']
                            result.append([row['Drug_Name']])

                        # Defines templates for output
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\PrimeTherapeutics_Provider_DML.docx"
                        variables(template)
    
    # Processing the INTEGRATED_NETWORK file, produces 2 PDFs (IntegratedRx - Oncology and IntegratedRx - Cystic Fibrosis)
    if 'INTEGRATED_NETWORK_FS' in file_name:
        for sheet_name in filtered_sheet_names_igrx: 
            df = xls.parse(sheet_name)
            df = Clean_columns(df)
            if 'IGRx_CYSTIC FIBROSIS' in sheet_name:
                columns = ['CORE_COMP','Brand_Name','Brand_Generic','Change_Field_1']
                df = df[columns]
            if 'IGRx_ONCOLOGY' in sheet_name:
                columns = ['CORE_COMP','Drug_Name','Brand_Generic','Change_Field_1']
                df = df[columns]
                df.rename(columns={'Drug_Name': 'Brand_Name'}, inplace=True)
            df.rename(columns={'CORE_COMP': 'Core_Category'}, inplace=True)

            # Checks to ensure the df dataframe exists
            if 'df' in locals() or 'df' in globals():
                result_df = df.astype(str)
                result_df.replace('nan', '', inplace=True)
                result_df.replace('Nan', '', inplace=True)

                # Checks Core Category to see if there are any blank values, will print an error to the user if blanks exist
                if result_df['Core_Category'].isnull().any() or (result_df['Core_Category'] == '').any():
                    print("Core Category contains blank values. Please update and rerun.")
                    input("Press any key to close...")
                else:
                    # Filters dataframe to include only DML equal to YES and change field 1 not equal to Term
                    result_df = result_df[result_df['Change_Field_1'] != 'Term']
                    # Modifies drug name using functions, determines upper or lower case based on Brand_Generic and adds * if LD_Y_N equals Y
                    result_df['Drug_Name'] = result_df.apply(lambda row: modified_clean_drug_name_IGRx(row['Brand_Name']), axis=1)
                    result_df['Drug_Name1'] = result_df.apply(lambda row: row['Drug_Name'].upper() if row['Brand_Generic'] == 'B' else row['Drug_Name'].lower(), axis=1)
                    # Limits fields to necessary fields, removes duplicate records
                    columns = ['Core_Category', 'Drug_Name', 'Brand_Generic','Drug_Name1']
                    result_df = result_df[columns]
                    result_df = result_df.drop_duplicates()
                    # If two records have the same Drug_Name, LD_Y_N, Core_Category and different Brand_Generic indicators, keep only the Generic record
                    result_df = result_df.groupby(['Drug_Name', 'Core_Category']).apply(lambda group: group[group['Brand_Generic'] == 'G'] if 'G' in group['Brand_Generic'].values else group).reset_index(drop=True)
                    # Limits fields to necessary fields, renames them, removes duplicate records, and sorts records
                    columns = ['Core_Category','Drug_Name1']
                    result_df = result_df[columns]
                    result_df.columns = ['Core_Category','Drug_Name']
                    result_df = result_df.drop_duplicates()
                    result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'],key=lambda col: col.str.lower())
                    result_df = result_df.sort_values(by=['Core_Category', 'Drug_Name'], key=custom_sort, ascending=[False, True])

                    result =[]
                    current_category = None

                    # Inserts core category as header for each list, so data is all in a single column
                    for _, row in result_df.iterrows():
                        if row['Core_Category'] != current_category:
                            result.append([row['Core_Category']])
                            current_category = row['Core_Category']
                        result.append([row['Drug_Name']])

                    # Defines templates for output
                    if 'IGRx_ONCOLOGY' in sheet_name:
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\IntegratedRx - Oncology Drug List.docx"
                        variables(template)

                    if 'IGRx_CYSTIC FIBROSIS' in sheet_name:
                        template = r"J:\\Department\\ERA\\Specialty Fee Schedule Maintenance Reporting\\DMLs in review\\PDF Templates\\IntegratedRx - Cystic Fibrosis Drug List.docx"
                        variables(template)

input("Press any key to close...")