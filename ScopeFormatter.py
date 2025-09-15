import openpyxl
import os
import re
from openpyxl import Workbook
import glob

def copy_data_below_words(folder_path, sheet_keywords, search_words, output_dir):
    # Search for Excel files in the specified folder
    excel_files = glob.glob(os.path.join(folder_path, '*.xlsx'))

    if not excel_files:
        print(f'No Excel file found in the folder: {folder_path}')
        return

    # Assume there is only one Excel file in the folder
    filename = excel_files[0]

    # Load the workbook
    workbook = openpyxl.load_workbook(filename)

    # Search for the sheet based on keywords
    matching_sheets = []
    for sheet_name in workbook.sheetnames:
        if any(keyword.lower().replace(" ", "") in sheet_name.lower().replace(" ", "") for keyword in sheet_keywords):
            matching_sheets.append(sheet_name)

    # Check if any matching sheet is found
    if not matching_sheets:
        print(f'No matching sheet found in the workbook.')
        workbook.close()
        return

    # Select the first matching sheet
    sheet = workbook[matching_sheets[0]]

    # Create a new workbook to store the search results
    output_workbook = Workbook()
    output_sheet = output_workbook.active

    # Define column names
    column_names = ['Stream', 'Environment Properties', 'Comments']

    # Iterate through search words
    for search_word in search_words:
        found = False

        # Find the search word in the sheet
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value == search_word:
                    found = True
                    # Get the range of cells below the search word
                    start_row = cell.row + 1
                    start_col = cell.column
                    end_row = sheet.max_row
                    end_col = sheet.max_column

                    # Copy the column names to the output sheet
                    output_sheet.append(column_names)

                    # Iterate through the range of cells
                    for row in sheet.iter_rows(min_row=start_row, min_col=start_col, max_row=end_row, max_col=end_col):
                        for cell in row:
                            # Check if the cell is part of a merged cell range
                            is_merged_cell = False
                            for merged_range in sheet.merged_cells.ranges:
                                if cell.coordinate in merged_range:
                                    is_merged_cell = True
                                    # Get the value from the top-left cell of the merged range
                                    top_left_cell = merged_range.min_row, merged_range.min_col
                                    value = sheet.cell(*top_left_cell).value
                                    output_sheet.cell(row=cell.row - start_row + 2, column=cell.column - start_col + 1, value=value)
                                    break

                            if not is_merged_cell:
                                value = cell.value
                                output_sheet.cell(row=cell.row - start_row + 2, column=cell.column - start_col + 1, value=value)

                    break
            if found:
                break

        if found:
            print(f'Data below "{search_word}" in sheet "{sheet.title}" copied to the output sheet.')
        else:
            print(f'"{search_word}" not found in sheet "{sheet.title}".')
    
    # Save the output workbook to a separate file
    # output_workbook.save(output_filename)
    
    # Determine the output file name based on the source file name
    source_filename = os.path.basename(filename)
    
    output_filename = None
    
    # Define the patterns and corresponding output filenames
    patterns = {
        r'\b(DIT[ -]?2|DIT2)\b': "AWSDIT2.xlsx",
        r'\b(MIG[ -]?SIT)\b': "AWSMIGSIT.xlsx",
        r'\b(MIG[ -]?ST)\b': "AWSMIGST.xlsx",
        r'\b(NFR)\b': "AWSNFR.xlsx",
        r'\b(Pre[ -]?Prod|PP)\b': "AWSPre-Prod.xlsx",
        r'\b(Prod(uction)?)\b': "AWSProd.xlsx",
        r'\b(RPP3[ -]?SIT|SIT[ -]?3|SNI[ -]?SIT)\b': "AWSSIT.xlsx",
        r'\b(RPP3[ -]?ST|ST[ -]?3|SNI[ -]?ST)\b': "AWSSNIST.xlsx",
        r'\b(SPT|Sandpit)\b': "AWSSPT.xlsx",
        r'\b(RPP[ -]?ST|ST)\b': "AWSST.xlsx",
        r'\b(TRN|Training)\b': "AWSTRN.xlsx",
        r'\b(RPP3[ -]?UAT|UAT[ -]?3|SNI[ -]?UAT)\b': "AWSUAT3.xlsx",
        r'\b(RPP[ -]?UAT|UAT|UAT[ -]?2)\b': "AWSUAT.xlsx"
    }

    # Find a match and assign the output filename
    output_filename = next((filename for pattern, filename in patterns.items() if re.search(pattern, source_filename, re.IGNORECASE)), "Environment not found")

    # Combine the output directory and the output file name
    output_path = os.path.join(output_dir, output_filename)
    
    # Save the output workbook to a separate file
    output_workbook.save(output_path)
    
    # Print the contents of the output sheet
    print("Contents of the output sheet:")
    for row in output_sheet.iter_rows(values_only=True):
        print(row)

    # Close the workbooks
    workbook.close()
    output_workbook.close()

# Usage example
copy_data_below_words(r'DeploymentScopeDirectory',
                      ['Environment', 'Property', 'Properties'],
                      ['Stream'],
                      r'FormattedScopeDirectory')