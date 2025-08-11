from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

# Directories
RECEIVED_DIR = Path(r"D:\VIQ-2025\Bulk Data Check\Received form centres")
ERROR_DIR = Path(r"D:\VIQ-2025\Bulk Data Check\Error Data")
VALIDATED_DIR = Path(r"D:\VIQ-2025\Bulk Data Check\Data Validated")
ALREADY_REG_DIR = Path(r"D:\VIQ-2025\Bulk Data Check\Bulk data already registered in VIQ")

MASTER_PATH = Path(r"D:\VIQ-2025\Data\Reports\VIQ-2025 Report.xlsx")
DATA_PATH = Path(r"D:\VIQ-2025\Data\VIQ-25_Data.xlsx")


def load_master_columns():
    wb = load_workbook(MASTER_PATH, data_only=True)
    ws = wb["Master"]
    states = {cell.value for cell in ws['N'][1:] if cell.value}
    classes = {cell.value for cell in ws['J'][1:] if cell.value}
    centres = {cell.value for cell in ws['A'][1:] if cell.value}
    test_datetime_mode = {cell.value for cell in ws['G'][1:] if cell.value}
    wb.close()
    return states, classes, centres, test_datetime_mode


def collect_error_rows(df, master_sets):
    states, classes, centres, test_datetime_mode = master_sets
    error_rows = []
    for idx, row in df.iterrows():
        remarks = []
        phone = str(row.get('Phone No', '')).strip()
        if not phone.isdigit() or len(phone) != 10:
            remarks.append('Phone number error')
        email = str(row.get('Email', ''))
        if '@' not in email:
            remarks.append('Email error')
        dob = row.get('DOB')
        try:
            pd.to_datetime(str(dob), format='%d-%m-%Y', errors='raise')
        except Exception:
            remarks.append('DOB format error')
        if row.get('State') not in states:
            remarks.append('State error')
        if row.get('Going to Class') not in classes:
            remarks.append('Going to Class error')
        if row.get('Preferred Study Centre') not in centres:
            remarks.append('Preferred Study Centre error')
        h_val = row.get('Test Date & Time', '')
        i_val = row.get('Test Mode (Online/Offline)', '')
        concat_val = f"{h_val} {i_val}".strip()
        if concat_val not in test_datetime_mode:
            remarks.append('Test Date & Time + Mode mismatch')
        test_mode = str(i_val).strip().lower()
        test_centre = str(row.get('Test Centre (If Offline)', '')).strip()
        if test_mode == 'online':
            if test_centre:
                remarks.append('Test centre should be blank for online')
        elif test_mode == 'offline':
            if test_centre not in centres:
                remarks.append('Test centre mismatch')
        else:
            remarks.append('Test mode invalid')
        if remarks:
            error_row = row.copy()
            error_row['Remarks'] = '; '.join(remarks)
            error_rows.append(error_row)
    return pd.DataFrame(error_rows)


def process_file(path, master_sets, data_df):
    df = pd.read_excel(path)
    error_df = collect_error_rows(df, master_sets)

    wb = load_workbook(path, read_only=True)
    g3_value = wb.active['G3'].value
    wb.close()
    base_name = Path(path).name

    if not error_df.empty:
        error_path = ERROR_DIR / f"{g3_value}.xlsx"
        ERROR_DIR.mkdir(parents=True, exist_ok=True)
        error_df.to_excel(error_path, index=False)
        df = df.drop(error_df.index)

    VALIDATED_DIR.mkdir(parents=True, exist_ok=True)
    validated_path = VALIDATED_DIR / base_name
    df.to_excel(validated_path, index=False)

    df = pd.read_excel(validated_path)

    phone_map_reg = dict(zip(data_df['phone_no'], data_df['registration_number']))
    phone_map_name = dict(zip(data_df['phone_no'], data_df['name']))

    df['Reg No.'] = df['Phone No'].map(phone_map_reg)
    df['Student_Name'] = df['Phone No'].map(phone_map_name)

    first_name_student = df['Student_Name'].astype(str).str.split().str[0]
    first_name_name = df['Name'].astype(str).str.split().str[0]
    mask = first_name_student == first_name_name
    df.loc[mask, 'Already registered'] = 'Registered'

    if mask.any():
        ALREADY_REG_DIR.mkdir(parents=True, exist_ok=True)
        registered_df = df[mask]
        registered_path = ALREADY_REG_DIR / f"{g3_value}_Already registered.xlsx"
        registered_df.to_excel(registered_path, index=False)

    df.to_excel(validated_path, index=False)


def main():
    master_sets = load_master_columns()
    data_df = pd.read_excel(DATA_PATH)
    for file in RECEIVED_DIR.glob('*.xlsx'):
        process_file(file, master_sets, data_df)


if __name__ == "__main__":
    main()
