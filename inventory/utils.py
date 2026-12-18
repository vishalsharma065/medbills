import openpyxl
import csv
import io
import datetime
from django.db import transaction
from .models import Medicine, Distribution

def generate_receipt_number():
    date_str = datetime.datetime.now().strftime('%Y%m%d')
    prefix = f'REC-{date_str}-'
    
    today_distributions = Distribution.objects.filter(receipt_number__startswith=prefix)
    if today_distributions.exists():
        numbers = []
        for dist in today_distributions:
            try:
                num = int(dist.receipt_number.split('-')[-1])
                numbers.append(num)
            except (ValueError, IndexError):
                pass
        next_num = max(numbers, default=0) + 1
    else:
        next_num = 1
        
    return f'{prefix}{next_num:04d}'


def is_serial_col_header(header_name):
    h = str(header_name).lower().strip()
    return h in ['s.no', 's. no', 'sl.no', 'sl. no', 'sr.no', 'sr. no', 'sno', 'slno', 'serial', 'serial no', 'no', '#', 'id', 's_no', 's.no.']


def process_excel_import(file_obj):
    filename = str(getattr(file_obj, 'name', '')).lower()
    rows = []

    if filename.endswith('.csv'):
        # Parse CSV file
        file_content = file_obj.read()
        try:
            content_text = file_content.decode('utf-8-sig')
        except UnicodeDecodeError:
            content_text = file_content.decode('latin-1', errors='ignore')

        csv_reader = csv.reader(io.StringIO(content_text))
        for row in csv_reader:
            if row and any(str(c).strip() for c in row):
                rows.append([str(c).strip() for c in row])
    else:
        # Parse Excel file
        wb = openpyxl.load_workbook(file_obj, data_only=True)
        sheet = wb.active
        for row in sheet.iter_rows(values_only=True):
            if row and any(cell is not None for cell in row):
                rows.append([str(c or '').strip() for c in row])

    if not rows:
        return 0, 0, 0

    # Inspect headers (row 0)
    headers = [str(h).strip().lower() for h in rows[0]]
    data_rows = rows[1:]

    name_col = -1
    cat_col = -1
    stock_col = -1
    batch_col = -1
    exp_col = -1

    # 1. Match header names explicitly
    for idx, h in enumerate(headers):
        if is_serial_col_header(h):
            continue  # Explicitly skip serial number columns!

        if 'name' in h or 'medicine' in h or 'item' in h or 'drug' in h or 'product' in h or 'description' in h:
            if name_col == -1: name_col = idx
        elif 'cat' in h or 'type' in h:
            if cat_col == -1: cat_col = idx
        elif 'stock' in h or 'qty' in h or 'quantity' in h or 'count' in h:
            if stock_col == -1: stock_col = idx
        elif 'batch' in h or 'lot' in h:
            if batch_col == -1: batch_col = idx
        elif 'exp' in h or 'expiry' in h:
            if exp_col == -1: exp_col = idx

    # 2. Smart fallback if name_col not found in header
    if name_col == -1:
        for col_idx in range(len(headers)):
            if is_serial_col_header(headers[col_idx]):
                continue
            has_letters = False
            for d_row in data_rows[:10]:
                if col_idx < len(d_row):
                    cell_str = str(d_row[col_idx])
                    if any(c.isalpha() for c in cell_str):
                        has_letters = True
                        break
            if has_letters:
                name_col = col_idx
                break

    if name_col == -1:
        if len(headers) > 1 and is_serial_col_header(headers[0]):
            name_col = 1
        else:
            name_col = 0

    if cat_col == -1:
        cat_col = (name_col + 1) if (name_col + 1) < len(headers) else -1
    if stock_col == -1:
        stock_col = (name_col + 2) if (name_col + 2) < len(headers) else -1

    valid_categories = dict(Medicine.CATEGORY_CHOICES)

    created_count = 0
    updated_count = 0
    skipped_count = 0

    with transaction.atomic():
        for row in data_rows:
            if not row or not any(row):
                continue

            raw_name = row[name_col] if name_col < len(row) else ''
            raw_name = str(raw_name).strip()

            if not raw_name or raw_name.lower() in ['none', 'name', 'medicine name', 'item name']:
                continue

            # Reject pure numbers / serial numbers
            clean_num_check = raw_name.replace('.', '').replace('-', '').strip()
            if clean_num_check.isdigit():
                skipped_count += 1
                continue

            raw_cat = 'Tablet'
            if cat_col != -1 and cat_col < len(row) and row[cat_col]:
                cat_val = str(row[cat_col]).strip().capitalize()
                for key in valid_categories:
                    if key.lower() == cat_val.lower():
                        raw_cat = key
                        break
                else:
                    raw_cat = 'Other'

            raw_stock = 0
            if stock_col != -1 and stock_col < len(row) and row[stock_col]:
                try:
                    raw_stock = int(float(row[stock_col]))
                    if raw_stock < 0: raw_stock = 0
                except (ValueError, TypeError):
                    raw_stock = 0

            raw_batch = ''
            if batch_col != -1 and batch_col < len(row) and row[batch_col]:
                raw_batch = str(row[batch_col]).strip()

            raw_exp = None
            if exp_col != -1 and exp_col < len(row) and row[exp_col]:
                exp_val = str(row[exp_col]).strip()
                for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%m/%d/%Y'):
                    try:
                        raw_exp = datetime.datetime.strptime(exp_val, fmt).date()
                        break
                    except ValueError:
                        pass

            med, created = Medicine.objects.get_or_create(
                name__iexact=raw_name,
                defaults={
                    'name': raw_name,
                    'category': raw_cat,
                    'batch_number': raw_batch,
                    'expiry_date': raw_exp,
                    'current_stock': raw_stock
                }
            )

            if created:
                created_count += 1
            else:
                med.current_stock += raw_stock
                med.category = raw_cat
                if raw_batch: med.batch_number = raw_batch
                if raw_exp: med.expiry_date = raw_exp
                med.save()
                updated_count += 1

    return created_count, updated_count, skipped_count
