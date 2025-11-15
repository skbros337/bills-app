import os
from flask import Flask, render_template, request, redirect, send_file, flash, url_for
from werkzeug.utils import secure_filename
from datetime import datetime
from openpyxl import Workbook, load_workbook

app = Flask(__name__)
app.secret_key = 'your_secret_key_here'  # Replace with a secure secret key

UPLOAD_FOLDER = 'static/uploads'
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

EXCEL_FILE = 'bills.xlsx'
FIELDS = ['Vendor', 'Invoice Number', 'Bill Amount', 'Bill Date', 'Description', 'Photo Link']

def safe_filename(name):
    """Sanitize filename by keeping alphanumeric, _, -, and space."""
    return "".join(c for c in name if c.isalnum() or c in (' ', '_', '-')).rstrip()

@app.route('/')
def home():
    return render_template('home.html')

@app.route('/vendor-bill', methods=['GET', 'POST'])
def vendor_bill():
    if request.method == 'POST':
        vendor = request.form.get('vendor', '').strip()
        invoice_num = request.form.get('invoice_num', '').strip()
        amount = request.form.get('amount', '').strip()
        date_str = request.form.get('date', '').strip()
        description = request.form.get('description', '').strip()
        file = request.files.get('photo')

        # Validate date
        try:
            bill_date = datetime.strptime(date_str, '%Y-%m-%d')
        except ValueError:
            flash("Invalid date format. Please use YYYY-MM-DD.")
            return redirect(url_for('vendor_bill'))

        if bill_date < datetime(2020, 1, 1):
            flash("Bill date must be on or after January 1, 2020.")
            return redirect(url_for('vendor_bill'))

        if not file or file.filename == '':
            flash("Bill photo is required.")
            return redirect(url_for('vendor_bill'))

        # Sanitize and create filename for uploaded photo
        filename_base = f"{safe_filename(vendor)}_{safe_filename(invoice_num)}"
        ext = os.path.splitext(file.filename)[1]
        new_filename = filename_base + ext
        filepath = os.path.join(UPLOAD_FOLDER, new_filename)

        # Save the uploaded photo (overwrite if exists)
        file.save(filepath)

        # Load or create Excel workbook/worksheet
        if os.path.exists(EXCEL_FILE):
            wb = load_workbook(EXCEL_FILE)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Bills"
            ws.append(FIELDS)

        next_row = ws.max_row + 1

        # Write bill data to Excel row (excluding photo link)
        data = [vendor, invoice_num, float(amount), date_str, description]
        for col, value in enumerate(data, start=1):
            ws.cell(row=next_row, column=col, value=value)

        # Write photo filename as clickable hyperlink in last column
        photo_cell = ws.cell(row=next_row, column=len(FIELDS))
        photo_cell.value = new_filename
        # Format file path as absolute path and hyperlink
        abs_path = os.path.abspath(filepath)
        photo_cell.hyperlink = abs_path
        photo_cell.style = 'Hyperlink'
        ws.column_dimensions[photo_cell.column_letter].width = max(30, len(new_filename))

        wb.save(EXCEL_FILE)

        flash("Bill Added Successfully!")
        return redirect(url_for('vendor_bill'))

    # Vendor autocomplete: load unique vendors from Excel
    try:
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        vendors_set = set()
        for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
            for cell in row:
                if cell.value:
                    vendors_set.add(cell.value)
        unique_vendors = sorted(vendors_set)
    except Exception:
        unique_vendors = []

    return render_template('index.html', vendors=unique_vendors)

@app.route('/download')
def download():
    return send_file(EXCEL_FILE, as_attachment=True)

if __name__ == "__main__":
    app.run(host='0.0.0.0', debug=True)
