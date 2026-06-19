from flask import Flask, render_template, request, jsonify
import pandas as pd
import os, json
from datetime import datetime
from io import StringIO
import urllib.parse

app = Flask(__name__)
CSV_FILE    = 'contacts.csv'
CONFIG_FILE = 'config.json'
UPLOAD_FOLDER = 'uploads'

COLUMNS = [
    'Company Name', 'HR Name', 'Email', 'Phone',
    'Applied', 'Applied Date', 'Last Contact', 'Next Follow-up',
    'Calls Count', 'Emails Sent', 'Call Notes', 'Notes'
]

os.makedirs(UPLOAD_FOLDER, exist_ok=True)


# ── helpers ──────────────────────────────────────────────────────────────────

def load_data():
    if os.path.exists(CSV_FILE):
        df = pd.read_csv(CSV_FILE, dtype=str).fillna('')
        for col in ['Calls Count', 'Emails Sent']:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype(int)
        return df
    return pd.DataFrame(columns=COLUMNS)

def save_data(df):
    df.to_csv(CSV_FILE, index=False)

def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE) as f:
            cfg = json.load(f)
        # migrate old flat-string format to {email, slot} objects
        accounts = cfg.get('sender_emails', [])
        if accounts and isinstance(accounts[0], str):
            cfg['sender_emails'] = [{'email': e, 'slot': i} for i, e in enumerate(accounts)]
            save_config(cfg)
        return cfg
    return {'sender_emails': []}

def save_config(cfg):
    with open(CONFIG_FILE, 'w') as f:
        json.dump(cfg, f, indent=2)


def parse_excel(filepath):
    """Parse both single-column-CSV-in-cell format and proper multi-column Excel."""
    import openpyxl
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    first_cell = ws.cell(1, 1).value or ''

    # Format 1: the original single-column CSV-in-cell format
    if ',' in str(first_cell) and ws.max_column == 1:
        lines = [row[0] for row in ws.iter_rows(values_only=True) if row[0]]
        df = pd.read_csv(StringIO('\n'.join(lines)), dtype=str).fillna('')
        df = df.rename(columns={
            'Phone Number': 'Phone',
            'Last Contact Date': 'Last Contact',
            'Next Follow-up Date': 'Next Follow-up',
        })
        if 'Status' in df.columns:
            df['Applied'] = df['Status'].apply(
                lambda x: 'Yes' if str(x).strip() == 'Applied' else 'No')
            df = df.drop(columns=['Status'])
    else:
        # Format 2: normal multi-column Excel
        df = pd.read_excel(filepath, dtype=str).fillna('')
        col_map = {}
        for col in df.columns:
            cl = col.lower().strip()
            if 'company' in cl:
                col_map[col] = 'Company Name'
            elif 'email' in cl or 'mail' in cl:
                col_map[col] = 'Email'
            elif 'phone' in cl or 'mobile' in cl or 'contact' in cl:
                col_map[col] = 'Phone'
            elif ('hr' in cl or ('name' in cl and 'company' not in cl)):
                col_map[col] = 'HR Name'
            elif 'note' in cl:
                col_map[col] = 'Notes'
            elif 'status' in cl or 'applied' in cl:
                col_map[col] = 'Applied'
        df = df.rename(columns=col_map)
        if 'Applied' in df.columns:
            df['Applied'] = df['Applied'].apply(
                lambda x: 'Yes' if str(x).strip().lower() in ('yes', 'applied') else 'No')

    # Ensure all required columns exist
    for col in COLUMNS:
        if col not in df.columns:
            df[col] = ''
    for col in ['Calls Count', 'Emails Sent']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype(int)

    return df[COLUMNS]


# ── routes ────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    df = load_data()
    contacts = df.to_dict('records')
    for i, c in enumerate(contacts):
        c['_idx'] = i
    total     = len(contacts)
    applied   = sum(1 for c in contacts if str(c.get('Applied', '')).lower() == 'yes')
    not_applied = total - applied
    cfg = load_config()
    return render_template('index.html',
                           contacts=contacts,
                           total=total,
                           applied=applied,
                           not_applied=not_applied,
                           sender_emails=cfg.get('sender_emails', []))


# ── Gmail ─────────────────────────────────────────────────────────────────────

@app.route('/gmail_url/<int:idx>')
def gmail_url(idx):
    sender = request.args.get('sender', '')
    df     = load_data()
    row    = df.iloc[idx]
    email  = str(row.get('Email', '')).strip()
    company = str(row.get('Company Name', '')).strip()

    # keep @ unencoded — Gmail compose requires it unencoded in the to= param
    to   = urllib.parse.quote(email, safe='@')
    slot = request.args.get('slot', '0')
    if sender:
        url = f'https://mail.google.com/mail/u/{slot}/?view=cm&fs=1&to={to}'
    else:
        url = f'https://mail.google.com/mail/u/0/?view=cm&fs=1&to={to}'
    return jsonify({'url': url, 'email': email, 'company': company})


# ── Mark applied / not applied ────────────────────────────────────────────────

@app.route('/mark_applied/<int:idx>', methods=['POST'])
def mark_applied(idx):
    df = load_data()
    df.at[idx, 'Applied'] = 'Yes'
    date = datetime.now().strftime('%Y-%m-%d')
    df.at[idx, 'Applied Date'] = date
    df.at[idx, 'Emails Sent'] = int(df.at[idx, 'Emails Sent'] or 0) + 1
    save_data(df)
    return jsonify({'success': True, 'date': date})

@app.route('/mark_not_applied/<int:idx>', methods=['POST'])
def mark_not_applied(idx):
    df = load_data()
    df.at[idx, 'Applied'] = 'No'
    df.at[idx, 'Applied Date'] = ''
    save_data(df)
    return jsonify({'success': True})


# ── Notes / calls ─────────────────────────────────────────────────────────────

@app.route('/update_note/<int:idx>', methods=['POST'])
def update_note(idx):
    note = (request.json or {}).get('note', '')
    df = load_data()
    df.at[idx, 'Notes'] = note
    save_data(df)
    return jsonify({'success': True})

@app.route('/log_call/<int:idx>', methods=['POST'])
def log_call(idx):
    call_note = (request.json or {}).get('call_note', '')
    df = load_data()
    existing  = str(df.at[idx, 'Call Notes']).strip()
    ts        = datetime.now().strftime('%Y-%m-%d %H:%M')
    entry     = f'[{ts}] {call_note}'
    df.at[idx, 'Call Notes']  = f'{existing}\n{entry}'.strip() if existing else entry
    df.at[idx, 'Calls Count'] = int(df.at[idx, 'Calls Count'] or 0) + 1
    df.at[idx, 'Last Contact'] = datetime.now().strftime('%Y-%m-%d')
    save_data(df)
    return jsonify({'success': True})

@app.route('/get_details/<int:idx>')
def get_details(idx):
    df  = load_data()
    row = df.iloc[idx].fillna('').to_dict()
    return jsonify(row)


@app.route('/get_call_logs')
def get_call_logs():
    df   = load_data()
    logs = []
    for _, row in df.iterrows():
        notes = str(row.get('Call Notes', '')).strip()
        if notes:
            logs.append({
                'company':      str(row.get('Company Name', '')),
                'email':        str(row.get('Email', '')),
                'calls':        int(row.get('Calls Count', 0)),
                'last_contact': str(row.get('Last Contact', '')),
                'notes':        notes,
            })
    logs.sort(key=lambda x: x['last_contact'], reverse=True)
    return jsonify(logs)


# ── Add / Delete company ──────────────────────────────────────────────────────

@app.route('/add_company', methods=['POST'])
def add_company():
    data    = request.json or {}
    company = data.get('company', '').strip()
    email   = data.get('email', '').strip()

    if not company:
        return jsonify({'success': False, 'error': 'Company name is required'}), 400
    if not email or '@' not in email or '.' not in email.split('@')[-1]:
        return jsonify({'success': False, 'error': f'"{email}" is not a valid email address'}), 400

    df = load_data()
    new_row = {col: '' for col in COLUMNS}
    new_row.update({
        'Company Name': company,
        'HR Name':      data.get('hr_name', '').strip(),
        'Email':        email,
        'Phone':        data.get('phone', '').strip(),
        'Applied':      'No',
        'Calls Count':  0,
        'Emails Sent':  0,
        'Notes':        data.get('notes', '').strip(),
    })
    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
    save_data(df)
    return jsonify({'success': True})

@app.route('/delete_company/<int:idx>', methods=['DELETE'])
def delete_company(idx):
    df = load_data()
    if idx < 0 or idx >= len(df):
        return jsonify({'success': False, 'error': 'Index out of range'}), 400
    df = df.drop(index=idx).reset_index(drop=True)
    save_data(df)
    return jsonify({'success': True})


# ── Upload Excel ──────────────────────────────────────────────────────────────

@app.route('/upload_excel', methods=['POST'])
def upload_excel():
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': 'No file sent'}), 400
    f = request.files['file']
    if not f.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'success': False, 'error': 'Please upload an .xlsx or .xls file'}), 400

    path = os.path.join(UPLOAD_FOLDER, 'uploaded.xlsx')
    f.save(path)

    try:
        new_df = parse_excel(path)
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

    existing = load_data()
    existing_emails = set(existing['Email'].str.lower().str.strip())

    added = 0
    skipped = 0
    for _, row in new_df.iterrows():
        email = str(row.get('Email', '')).lower().strip()
        if email and email in existing_emails:
            skipped += 1
        else:
            existing = pd.concat([existing, pd.DataFrame([row])], ignore_index=True)
            if email:
                existing_emails.add(email)
            added += 1

    save_data(existing)
    os.remove(path)
    return jsonify({'success': True, 'added': added, 'skipped': skipped,
                    'total': len(existing)})


# ── Settings (sender emails) ──────────────────────────────────────────────────

@app.route('/get_settings')
def get_settings():
    return jsonify(load_config())

@app.route('/save_settings', methods=['POST'])
def save_settings():
    data = request.json or {}
    cfg  = load_config()
    cfg['sender_emails'] = data.get('sender_emails', [])
    save_config(cfg)
    return jsonify({'success': True})


if __name__ == '__main__':
    import socket, webbrowser, threading

    def find_port(preferred=5000):
        for p in [preferred] + list(range(5001, 5020)):
            with socket.socket() as s:
                try:
                    s.bind(('127.0.0.1', p))
                    return p
                except OSError:
                    continue
        raise RuntimeError('No free port found between 5000-5019')

    port = find_port()
    url  = f'http://127.0.0.1:{port}'
    print(f'Starting Job Application Tracker...')
    print(f'Open {url} in your browser')

    # Open browser automatically after 1 second
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    app.run(debug=False, port=port)
