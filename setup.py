"""
Run once: converts the Excel file to a clean contacts.csv
"""
import openpyxl
import pandas as pd
from io import StringIO
import os

EXCEL_FILE = 'Merchant navy companies data 1.xlsx'
CSV_FILE = 'contacts.csv'

def convert():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb['Sheet1']

    lines = [row[0] for row in ws.iter_rows(values_only=True) if row[0]]
    csv_text = '\n'.join(lines)

    df = pd.read_csv(StringIO(csv_text), dtype=str).fillna('')

    # Rename and restructure columns to match CRM
    df = df.rename(columns={
        'Phone Number': 'Phone',
        'Last Contact Date': 'Last Contact',
        'Next Follow-up Date': 'Next Follow-up',
    })

    # Convert Status -> Applied (Yes/No)
    df['Applied'] = df['Status'].apply(lambda x: 'Yes' if str(x).strip() == 'Applied' else 'No')
    df = df.drop(columns=['Status'], errors='ignore')

    # Add Call Notes column if missing
    if 'Call Notes' not in df.columns:
        df['Call Notes'] = ''

    # Clean up numeric columns
    for col in ['Calls Count', 'Emails Sent']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype(int)

    # Final column order
    final_cols = [
        'Company Name', 'HR Name', 'Email', 'Phone',
        'Applied', 'Applied Date',
        'Last Contact', 'Next Follow-up',
        'Calls Count', 'Emails Sent',
        'Call Notes', 'Notes'
    ]
    for col in final_cols:
        if col not in df.columns:
            df[col] = ''

    df = df[final_cols]
    df.to_csv(CSV_FILE, index=False)
    print(f"Done! Saved {len(df)} companies to {CSV_FILE}")

if __name__ == '__main__':
    convert()
