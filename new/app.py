# stock_on_hand cleaning function
def clean_stock_on_hand_excel(file_path, cleaned_csv_path, user_date):
    df = pd.read_excel(file_path, dtype=str)
    # Remove 1000-separator commas from all numeric fields
    for col in df.columns:
        df[col] = df[col].astype(str).str.replace(',', '', regex=False)
    # Remove header row for CSV
    df = df.iloc[1:] if df.shape[0] > 1 else df
    # Add two new columns: AM (empty), AN (user_date)
    df['AM'] = ''
    df['AN'] = user_date
    # Save as CSV without header
    df.to_csv(cleaned_csv_path, index=False, header=False)
    return cleaned_csv_path
# Stock on Hand upload endpoint
@app.route('/upload_stock_on_hand', methods=['POST'])
def upload_stock_on_hand_file():
    if 'file' not in request.files or 'date' not in request.form:
        return jsonify({'error': 'File and date required'}), 400
    file = request.files['file']
    user_date = request.form['date']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        file_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(file_path)
        cleaned_csv_path = os.path.join(CLEANED_FOLDER, filename + '.csv')
        try:
            clean_stock_on_hand_excel(file_path, cleaned_csv_path, user_date)
        except Exception as e:
            return jsonify({'error': f'Failed to clean file: {str(e)}'}), 500
        return jsonify({'message': 'File cleaned successfully', 'cleaned_csv': cleaned_csv_path}), 200
    else:
        return jsonify({'error': 'Invalid file type'}), 400
from flask import Flask, request, send_file, jsonify, send_from_directory
import pandas as pd
import os
import tempfile
from werkzeug.utils import secure_filename

app = Flask(__name__)
UPLOAD_FOLDER = 'uploads'
CLEANED_FOLDER = 'cleaned'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(CLEANED_FOLDER, exist_ok=True)

# Allowed extensions
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def clean_bulk_po_excel(file_path, cleaned_csv_path):
    df = pd.read_excel(file_path, dtype=str)
    # Remove 1000-separator commas from all numeric fields
    for col in df.columns:
        df[col] = df[col].astype(str).str.replace(',', '', regex=False)
    # Convert po_number and upc to int (as string, no decimals)
    for col in ['po_number', 'upc']:
        if col in df.columns:
            df[col] = df[col].str.extract(r'(\d+)')[0]
    # Ensure decimal fields are formatted
    decimal_cols = ['landing_rate', 'cost_price', 'margin_percentage', 'cess_value', 'sgst_value', 'igst_value', 'cgst_value', 'tax_value', 'total_amount', 'mrp']
    for col in decimal_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).round(2)
    # Remove header row for CSV
    df.to_csv(cleaned_csv_path, index=False, header=False)
    return cleaned_csv_path

# sr_data cleaning function
def clean_sr_data_excel(file_path, cleaned_csv_path):
    df = pd.read_excel(file_path, dtype=str)
    # Replace commas with semicolons in 'Bill-To Street' (R column, index 17)
    if len(df.columns) > 17:
        df.iloc[:, 17] = df.iloc[:, 17].astype(str).str.replace(',', ';', regex=False)
    # Delete columns: T (19), BS (70), BU (72), BV (73), BW (74), BX (75) (after each deletion, columns shift left)
    delete_indices = [19, 70, 72, 73, 74, 75]
    for idx in sorted(delete_indices, reverse=True):
        if len(df.columns) > idx:
            df.drop(df.columns[idx], axis=1, inplace=True)
    # Convert 'Customer Reference' (N column, index 13) to number, remove commas
    if len(df.columns) > 13:
        df.iloc[:, 13] = df.iloc[:, 13].astype(str).str.replace(',', '', regex=False)
        df.iloc[:, 13] = df.iloc[:, 13].str.extract(r'(\d+)')[0]
    # Remove 1000-separator commas from all numeric fields
    for col in df.columns:
        df[col] = df[col].astype(str).str.replace(',', '', regex=False)
    # Remove header row for CSV
    df.to_csv(cleaned_csv_path, index=False, header=False)
    return cleaned_csv_path


# Bulk PO upload endpoint
@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        file_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(file_path)
        cleaned_csv_path = os.path.join(CLEANED_FOLDER, filename + '.csv')
        try:
            clean_bulk_po_excel(file_path, cleaned_csv_path)
        except Exception as e:
            return jsonify({'error': f'Failed to clean file: {str(e)}'}), 500
        return jsonify({'message': 'File cleaned successfully', 'cleaned_csv': cleaned_csv_path}), 200
    else:
        return jsonify({'error': 'Invalid file type'}), 400

# SR Data upload endpoint
@app.route('/upload_sr_data', methods=['POST'])
def upload_sr_data_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        file_path = os.path.join(UPLOAD_FOLDER, filename)
        file.save(file_path)
        cleaned_csv_path = os.path.join(CLEANED_FOLDER, filename + '.csv')
        try:
            clean_sr_data_excel(file_path, cleaned_csv_path)
        except Exception as e:
            return jsonify({'error': f'Failed to clean file: {str(e)}'}), 500
        return jsonify({'message': 'File cleaned successfully', 'cleaned_csv': cleaned_csv_path}), 200
    else:
        return jsonify({'error': 'Invalid file type'}), 400

@app.route('/download', methods=['GET'])
def download_cleaned():
    filename = request.args.get('filename')
    if not filename:
        return jsonify({'error': 'No filename provided'}), 400
    cleaned_csv_path = os.path.join(CLEANED_FOLDER, filename)
    if not os.path.exists(cleaned_csv_path):
        return jsonify({'error': 'File not found'}), 404
    return send_file(cleaned_csv_path, as_attachment=True)


# Serve the HTML page at root
@app.route('/')
def index():
    return send_file(os.path.join(os.path.dirname(__file__), 'index.html'))

if __name__ == '__main__':
    app.run(debug=True, port=5000)
