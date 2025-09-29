# DML_PDF_Automation

## Purpose
The purpose of this group of Python programs is to automate the processing of Specialty DML PDFs created and maintained by the Specialty Program Management team each month. The program is user-run.

Author: Amy Carlson  
Create Date: 07/23/2024

Owner: Dan Rossmann  
New Owner Date: 01/30/2025

One file or multiple files can be selected by the user or dragged and dropped onto the executable. The program compiles the drug list from both the LD and non-LD tabs, runs various logic depending on the fee schedule being processed, inserts this list into a Word document template, and then saves it as a PDF in `J:\Department\ERA\Specialty Fee Schedule Maintenance Reporting\DMLs in review`, in the appropriate year-month folder.

## Usage
The script can be run by dragging and dropping files onto the executable or by selecting files through a file dialog.

### Command Line Arguments
- If file paths are provided as command line arguments, the script will process those files.
- If no file paths are provided, a file dialog will open to allow the user to select files.

### File Paths
- The script expects the path to the Drug Name crosswalk file to be `J:\Department\ERA\Specialty Fee Schedule Maintenance Reporting\DMLs in review\PDF Templates\DrugNames.xlsx`.

## Output
The processed Word documents and PDFs are saved in the directory `J:\Department\ERA\Specialty Fee Schedule Maintenance Reporting\DMLs in review\{year}\{month}`, where `{year}` and `{month}` are dynamically generated based on the current date.

## Functions
### `convert_to_pdf(in_file, out_file)`
Converts a Word document to a PDF.

### `Clean_columns(df)`
Cleans the column names of a DataFrame by removing special characters and replacing spaces with underscores.

### `custom_sort(col)`
Sorts a DataFrame column by removing special characters and converting to lowercase.

### `replace_footer_date(footer)`
Replaces specific dates in the footer of a Word document with the first day of the next month.

### `word_documentHCSC(in_file, result_dfm, result_dfp, template)`
Inserts data into a Word document template for HCSC clients.

### `word_document(in_file, result, result_df, template)`
Inserts data into a Word document template for all clients except HCSC.

### `variables(template)`
Creates file-related variables for output and calls the appropriate functions to generate the Word document and PDF.

### `clean_drug_name(drug_name)`
Cleans up drug names by removing specific keywords.

### `modified_clean_drug_name(drug_name)`
Modifies drug names based on a predefined dictionary mapping.

## Dependencies
- pandas
- os
- datetime
- dateutil.relativedelta
- sys
- re
- shutil
- docx
- docx2pdf
- tkinter

## How to Run
1. Ensure all dependencies are installed.
2. Run the script by either:
   - Dragging and dropping files onto the executable.
   - Running the script from the command line with file paths as arguments.
   - Running the script without arguments to open a file dialog for selecting files.

## Example
```sh
python DML_PDF_Automation.py path/to/file1.xlsx path/to/file2.xlsx