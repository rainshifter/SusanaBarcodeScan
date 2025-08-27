from datetime import datetime
from flask import Flask, request, render_template
from openpyxl import load_workbook
import pandas as pd

SOURCE_MASTER_REGISTRATION_PATH = r'C:\Users\Fox\OneDrive\ScanIdPersonnel\Master Registration.xlsx'
TARGET_DAILY_LOG_PATH = r'C:\Users\Fox\OneDrive\ScanIdPersonnel\Events Accumulative.xlsx'

# Preload Flask app and source/destination spreadsheets
app = Flask(__name__)
df_source = pd.read_excel(SOURCE_MASTER_REGISTRATION_PATH, sheet_name=0)
workbook_dest = load_workbook(TARGET_DAILY_LOG_PATH)
workbook_dest_sheet = workbook_dest['Events Acumulate']

def get_last_data_row(ws):
    for row in reversed(range(1, ws.max_row + 1)):
        if any(cell.value not in (None, '') for cell in ws[row]):
            return row
    return 0  # if no data found

@app.route('/scan', methods=['GET'])
def scan():
    code = request.args.get('barcode')
    if not code:
        return 'No barcode received', 400

    if code.isdigit():
        code_int = int(code)
        if code_int == 0: # Represents a "Save workbook" operation
            print('Saving workbook...')
            try:
                workbook_dest.save(TARGET_DAILY_LOG_PATH)
            except Exception as e:
                print(e)
                print('Ensure the workbook is both accessible AND not currently open.')
            return render_template('scan_form.html')

        elif 1 <= code_int <= 999: # Represents an item being scanned

            # Get the column title from the header row
            header_cell = workbook_dest_sheet.cell(row=1, column=code_int)
            column_title = header_cell.value if header_cell.value else f"Column {code_int}"

            # Show input form for submitting item quantities
            return render_template('input_number.html', scanned_code=code_int, column_title=column_title)

        else: # A Unique Identifier (UID) was scanned, so copy the user entry from source to destination spreadsheet
            print(f'Received barcode: {code}')
            process_entry(code)
            return render_template('scan_form.html')
    else:
        return 'Invalid barcode format', 400

@app.route('/submit_number', methods=['POST'])
def submit_number():
    scanned_code = request.form.get('scanned_code')
    user_number = request.form.get('user_number')

    if not scanned_code or not user_number:
        return 'Missing input', 400

    if not scanned_code.isdigit() or not user_number.isdigit():
        return 'Invalid input: must be numeric', 400

    process_entry_with_injection(int(scanned_code), user_number)
    return render_template('scan_form.html', message='Entry submitted!')

def process_entry(code):

    # Clean up column names and data
    df_source.columns = df_source.columns.str.strip()
    df_source['UID'] = df_source['UID'].astype(str).str.strip().str.upper()

    search_value = code.strip().upper()
    result = df_source[df_source['UID'] == search_value].head(1)

    if result.empty:
        print(f'No matching UID found for code {code}')
        return

    result_subset = result.iloc[:, :]
    new_row = result_subset.iloc[0].tolist()

    next_row = get_last_data_row(workbook_dest_sheet) + 1

    dt = datetime.now()
    workbook_dest_sheet.cell(row=next_row, column=1, value=dt)
    workbook_dest_sheet.cell(row=next_row, column=1).number_format = 'M/D/YYYY'

    for col_index, value in enumerate(new_row[1:], start=2):
        workbook_dest_sheet.cell(row=next_row, column=col_index, value=value)

    print('Row appended successfully.')

def process_entry_with_injection(scanned_code_int, user_number):
    last_row = get_last_data_row(workbook_dest_sheet)
    if last_row == 0:
        print('No data rows found to inject into.')
        return

    max_col = workbook_dest_sheet.max_column
    if not (1 <= scanned_code_int <= max_col):
        print(f'scanned_code {scanned_code_int} is out of range of existing columns ({max_col})')
        return

    workbook_dest_sheet.cell(row=last_row, column=scanned_code_int, value=int(user_number))

    print(f"Injected '{user_number}' into row {last_row}, column {scanned_code_int}.")

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000)