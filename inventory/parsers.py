
def format_date_ddmmyyyy(d):
    """
    Standardizes any date object or date string to strict DD/MM/YYYY format.
    Never outputs text month names (e.g. October) or ISO dates (YYYY-MM-DD).
    """
    if not d:
        return ""
    if isinstance(d, (datetime.date, datetime.datetime)):
        return d.strftime("%d/%m/%Y")
    if isinstance(d, str):
        cleaned = clean_date_str(d)
        if cleaned:
            return cleaned.strftime("%d/%m/%Y")
        m = re.search(r'(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})', d)
        if m:
            return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{m.group(3)}"
        return d.strip()
    return ""

import re
import csv
import io
import datetime
import openpyxl
import pdfplumber
from django.db import transaction
from django.db.models import Max
from .models import Medicine, StockTransaction, UploadLog, UnmatchedRecord
from .ledger_engine import recalculate_all_balances, recalculate_single_medicine


def parse_date_str(date_str):
    if not date_str:
        return None
    date_str = str(date_str).strip()
    date_str = re.sub(r'[^A-Za-z0-9]', '-', date_str)
    date_str = re.sub(r'-+', '-', date_str).strip('-')
    
    for fmt in ('%d-%b-%Y', '%d-%B-%Y', '%d-%m-%Y', '%Y-%m-%d', '%d-%m-%y', '%m-%d-%Y'):
        try:
            return datetime.datetime.strptime(date_str, fmt).date()
        except ValueError:
            pass
            
    m = re.match(r'^(\d{1,2})-([A-Za-z]{3,9})-(\d{2,4})$', date_str, re.IGNORECASE)
    if m:
        day, mon, yr = m.groups()
        if len(yr) == 2: yr = '20' + yr
        for fmt in ('%d-%b-%Y', '%d-%B-%Y'):
            try:
                return datetime.datetime.strptime(f'{day}-{mon}-{yr}', fmt).date()
            except ValueError:
                pass
    return None


def extract_drug_code(name_text):
    m = re.search(r'\[([A-Za-z0-9\._\-]+)\]', str(name_text))
    return m.group(1).strip() if m else ''


def clean_drug_name(name_text):
    cleaned = re.sub(r'\[.*?\]', '', str(name_text))
    cleaned = re.sub(r'\s+', ' ', cleaned).strip(' -')
    return cleaned or str(name_text).strip()


def detect_category(name_text):
    n = str(name_text).lower()
    if 'tab' in n: return 'Tablet'
    if 'cap' in n: return 'Capsule'
    if 'inj' in n or 'vial' in n or 'ampoule' in n: return 'Injection'
    if 'syr' in n or 'liquid' in n or 'susp' in n: return 'Syrup'
    if 'drop' in n: return 'Drop'
    if 'cream' in n or 'gel' in n or 'oint' in n: return 'Ointment'
    if 'sol' in n or 'mouth' in n or 'gargle' in n: return 'Solution'
    if 'powder' in n or 'sachet' in n or 'granule' in n: return 'Powder'
    if 'cotton' in n or 'bandage' in n: return 'Cotton'
    if 'syringe' in n or 'gloves' in n or 'cannula' in n or 'needle' in n or 'iv set' in n or 'catgut' in n or 'clamp' in n:
        return 'Consumable'
    if 'iv' in n or 'saline' in n or 'infusion' in n or 'dextrose' in n:
        return 'IV Fluid'
    return 'Other'


def parse_stock_register(file_obj, filename='Facility_Stock_Register.csv'):
    """Parses the Facility Stock Register CSV/Excel (Previous stock list)."""
    rows = []
    if filename.lower().endswith('.csv'):
        content = file_obj.read()
        try:
            text = content.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = content.decode('latin-1', errors='ignore')
        reader = csv.reader(io.StringIO(text))
        for r in reader:
            if r and any(str(c).strip() for c in r):
                rows.append([str(c).strip() for c in r])
    else:
        wb = openpyxl.load_workbook(file_obj, data_only=True)
        sheet = wb.active
        for row in sheet.iter_rows(values_only=True):
            if row and any(cell is not None for cell in row):
                rows.append([str(c or '').strip() for c in row])

    header_idx = -1
    sl_col = -1
    name_col = -1
    stock_col = -1

    for idx, row in enumerate(rows):
        row_str = ' '.join(c.lower() for c in row)
        if 'drug' in row_str and ('stock' in row_str or 'available' in row_str):
            header_idx = idx
            for c_idx, cell in enumerate(row):
                cl = cell.lower()
                if 'sl' in cl or 'sr' in cl or 's.no' in cl:
                    sl_col = c_idx
                elif 'drug' in cl or 'medicine' in cl or 'item' in cl:
                    name_col = c_idx
                elif 'stock' in cl or 'quantity' in cl or 'available' in cl:
                    stock_col = c_idx
            break

    if header_idx == -1 or name_col == -1 or stock_col == -1:
        for idx, row in enumerate(rows):
            if len(row) >= 4 and any(c.isdigit() for c in row[3:]):
                header_idx = idx - 1
                sl_col = 1
                name_col = 2
                stock_col = 3
                break

    if header_idx == -1:
        header_idx = 6
        sl_col = 1
        name_col = 2
        stock_col = 3

    if sl_col == -1:
        sl_col = 1

    created_meds = 0
    updated_meds = 0
    row_counter = 0

    with transaction.atomic():
        for row in rows[header_idx + 1:]:
            if len(row) <= name_col:
                continue
            raw_name = row[name_col].strip()
            if not raw_name or raw_name.lower() in ['none', 'drug name', 'available stock']:
                continue

            row_counter += 1
            sl_val = row_counter
            if sl_col != -1 and len(row) > sl_col and row[sl_col]:
                clean_sl = re.sub(r'[^0-9]', '', str(row[sl_col]))
                if clean_sl:
                    sl_val = int(clean_sl)

            raw_stock = 0
            if len(row) > stock_col and row[stock_col]:
                clean_stock_str = re.sub(r'[^0-9]', '', str(row[stock_col]))
                if clean_stock_str:
                    raw_stock = int(clean_stock_str)

            code = extract_drug_code(raw_name)
            clean_name = clean_drug_name(raw_name)
            category = detect_category(raw_name)

            med, created = Medicine.objects.get_or_create(
                name=raw_name,
                defaults={
                    'sl_no': sl_val,
                    'code': code,
                    'clean_name': clean_name,
                    'category': category,
                    'opening_stock': raw_stock,
                    'current_stock': raw_stock,
                }
            )

            if created:
                created_meds += 1
            else:
                med.sl_no = sl_val
                med.opening_stock = raw_stock
                med.current_stock = raw_stock
                med.code = code or med.code
                med.clean_name = clean_name or med.clean_name
                med.category = category or med.category
                med.save()
                updated_meds += 1

            StockTransaction.objects.update_or_create(
                medicine=med,
                transaction_type='OPENING',
                defaults={
                    'invoice_no': '',
                    'coming_from': '',
                    'inward_qty': raw_stock,
                    'balance': raw_stock,
                    'source_file': filename,
                }
            )

    UploadLog.objects.create(
        file_name=filename,
        file_type='STOCK_REGISTER',
        records_added=created_meds + updated_meds,
        status='SUCCESS',
        details=f'Created {created_meds} new, updated {updated_meds} existing medicines'
    )
    return created_meds, updated_meds


def parse_issue_register_pdf(file_obj, filename='SALE_ISSUE_REGISTER.pdf'):
    """
    Parses the 127-page Sale / Issue Register PDF.
    Extracts all distribution records, matches against medicines, and logs unmatched.
    """
    # Build fast lookup indexes from existing previous stock list
    meds_by_code = {m.code.upper(): m for m in Medicine.objects.all() if m.code}
    meds_by_clean = {re.sub(r'[^a-z0-9]', '', m.clean_name.lower()): m for m in Medicine.objects.all() if m.clean_name}
    meds_by_full = {re.sub(r'[^a-z0-9]', '', m.name.lower()): m for m in Medicine.objects.all() if m.name}

    matched_records = 0
    unmatched_records = 0
    current_sub_store = 'General Issue'

    # Clear old issue transactions from this file if re-uploading
    StockTransaction.objects.filter(transaction_type='ISSUE', source_file=filename).delete()
    UnmatchedRecord.objects.filter(source_file=filename).delete()

    with pdfplumber.open(file_obj) as pdf:
        with transaction.atomic():
            for page in pdf.pages:
                tables = page.extract_tables()
                if not tables:
                    continue
                for table in tables:
                    for row in table:
                        if not row or len(row) < 5:
                            continue
                        row_text = ' '.join(str(c or '') for c in row)
                        
                        # Detect Sub Store / Recipient headers
                        m_sub = re.search(r'Sub Store Name:\s*([^,]+)', row_text, re.IGNORECASE)
                        if m_sub:
                            current_sub_store = m_sub.group(1).strip()
                            continue

                        # Check if this row is an issue record (starts with numeric SNo)
                        first_cell = str(row[0] or '').strip()
                        if not first_cell.isdigit():
                            continue

                        sno = first_cell
                        d_str = str(row[1] or '').replace(chr(10), '').strip()
                        date_val = parse_date_str(d_str)
                        drug_name = str(row[4] or '').strip()
                        batch_no = str(row[5] or '').strip()
                        qty_str = re.sub(r'[^0-9]', '', str(row[6] or ''))
                        qty = int(qty_str) if qty_str else 0
                        
                        try:
                            val = float(str(row[7] or '').replace(',', '').strip())
                        except (ValueError, IndexError):
                            val = 0.0

                        if not drug_name:
                            continue

                        # Match with previous stock list
                        code = extract_drug_code(drug_name).upper()
                        clean = clean_drug_name(drug_name)
                        clean_k = re.sub(r'[^a-z0-9]', '', clean.lower())
                        full_k = re.sub(r'[^a-z0-9]', '', drug_name.lower())

                        med = None
                        if code and code in meds_by_code:
                            med = meds_by_code[code]
                        elif clean_k in meds_by_clean:
                            med = meds_by_clean[clean_k]
                        elif full_k in meds_by_full:
                            med = meds_by_full[full_k]

                        if med:
                            StockTransaction.objects.create(
                                medicine=med,
                                transaction_type='ISSUE',
                                invoice_no='',
                                outward_date=date_val or datetime.date.today(),
                                issued_to=current_sub_store,
                                outward_qty=qty,
                                batch_no=batch_no,
                                value=val,
                                source_file=filename,
                            )
                            matched_records += 1
                        else:
                            UnmatchedRecord.objects.create(
                                source_file=filename,
                                row_sno=sno,
                                date_str=d_str,
                                recipient=current_sub_store,
                                raw_drug_name=drug_name,
                                drug_code=code,
                                batch_no=batch_no,
                                quantity=qty,
                                reason='Item code / Drug not present in previous stock list'
                            )
                            unmatched_records += 1

    # Recalculate chronological running balances for all medicines
    recalculate_all_balances()

    UploadLog.objects.create(
        file_name=filename,
        file_type='ISSUE_REGISTER',
        records_added=matched_records,
        status='SUCCESS',
        details=f'Successfully matched {matched_records} distribution records. {unmatched_records} unmatched records preserved for validation.'
    )
    return matched_records, unmatched_records


def parse_issue_register_excel(file_obj, filename='Sale_Issue_Register.xlsx'):
    """Parses distribution records from Excel (.xlsx/.xls) or CSV."""
    meds_by_code = {m.code.upper(): m for m in Medicine.objects.all() if m.code}
    meds_by_clean = {re.sub(r'[^a-z0-9]', '', m.clean_name.lower()): m for m in Medicine.objects.all() if m.clean_name}
    meds_by_full = {re.sub(r'[^a-z0-9]', '', m.name.lower()): m for m in Medicine.objects.all() if m.name}

    rows = []
    if filename.lower().endswith('.csv'):
        content = file_obj.read()
        try:
            text = content.decode('utf-8-sig')
        except UnicodeDecodeError:
            text = content.decode('latin-1', errors='ignore')
        reader = csv.reader(io.StringIO(text))
        for r in reader:
            if r and any(str(c).strip() for c in r):
                rows.append([str(c).strip() for c in r])
    else:
        wb = openpyxl.load_workbook(file_obj, data_only=True)
        sheet = wb.active
        for row in sheet.iter_rows(values_only=True):
            if row and any(cell is not None for cell in row):
                rows.append([str(c or '').strip() for c in row])

    matched = 0
    unmatched = 0
    current_sub_store = 'General Issue'

    StockTransaction.objects.filter(transaction_type='ISSUE', source_file=filename).delete()
    UnmatchedRecord.objects.filter(source_file=filename).delete()

    with transaction.atomic():
        for r in rows:
            r_str = ' '.join(r)
            m_sub = re.search(r'Sub Store Name:\s*([^,]+)', r_str, re.IGNORECASE)
            if m_sub:
                current_sub_store = m_sub.group(1).strip()
                continue
            if len(r) >= 5 and any(str(c).isdigit() for c in r[-2:]):
                drug_str = r[3] if len(r) > 3 else r[1]
                qty_str = re.sub(r'[^0-9]', '', str(r[-2] or r[-1]))
                qty = int(qty_str) if qty_str else 0
                date_val = parse_date_str(r[1]) if len(r) > 1 else None
                recip = r[2] if len(r) > 2 and 'SDH' not in r[2] else current_sub_store

                code = extract_drug_code(drug_str).upper()
                clean_k = re.sub(r'[^a-z0-9]', '', clean_drug_name(drug_str).lower())

                med = None
                if code and code in meds_by_code: med = meds_by_code[code]
                elif clean_k in meds_by_clean: med = meds_by_clean[clean_k]

                if med and qty > 0:
                    StockTransaction.objects.create(
                        medicine=med,
                        transaction_type='ISSUE',
                        invoice_no='',
                        outward_date=date_val or datetime.date.today(),
                        issued_to=recip,
                        outward_qty=qty,
                        source_file=filename,
                    )
                    matched += 1
                elif qty > 0:
                    UnmatchedRecord.objects.create(
                        source_file=filename,
                        recipient=recip,
                        raw_drug_name=drug_str,
                        drug_code=code,
                        quantity=qty,
                        reason='Item not found in previous stock list'
                    )
                    unmatched += 1

    recalculate_all_balances()
    return matched, unmatched



def clean_date_str(val):
    if not val:
        return None
    s = re.sub(r"\s+", "", str(val)).strip()
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None



def extract_and_stage_new_stock(file_obj, filename="New_Stock.pdf", batch_token=""):
    """
    Section 1, 2 & 3:
    Extracts actual stock receipt date and quantities from PDF/Excel/CSV,
    matches against master medicines, and saves to StagedStockReceipt for manual review.
    """
    from .models import StagedStockReceipt

    meds_by_code = {m.code.upper(): m for m in Medicine.objects.all() if m.code}
    meds_by_clean = {re.sub(r"[^a-z0-9]", "", m.clean_name.lower()): m for m in Medicine.objects.all() if m.clean_name}
    meds_by_full = {re.sub(r"[^a-z0-9]", "", m.name.lower()): m for m in Medicine.objects.all() if m.name}

    staged_records = []
    fname_lower = filename.lower()

    current_coming_from = "Against Online Received"
    if fname_lower.endswith(".pdf"):
        with pdfplumber.open(file_obj) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                if not tables:
                    continue
                for t in tables:
                    header_map = {}
                    for row in t:
                        if not row or len(row) < 3:
                            continue
                        row_text = " ".join(str(c or "").strip() for c in row)
                        m_proc = re.search(r"Process Name\s*:\s*([^,\r\n]+)", row_text, re.IGNORECASE)
                        if m_proc:
                            current_coming_from = m_proc.group(1).strip()
                        elif "process name" in row_text.lower():
                            parts = [p.strip() for p in re.split(r"[:,]", row_text) if p.strip()]
                            for idx_p, p in enumerate(parts):
                                if "process name" in p.lower() and idx_p + 1 < len(parts):
                                    current_coming_from = parts[idx_p + 1]

                        first = str(row[0] or "").strip()
                        # Detect Header Row
                        if "sno" in first.lower() or "s.no" in first.lower():
                            for c_idx, col in enumerate(row):
                                cl = re.sub(r"\s+", " ", str(col or "")).strip().lower()
                                if any(k in cl for k in ["issue no", "issue date", "issue"]) and "date of" not in cl:
                                    header_map["issue"] = c_idx
                                elif any(k in cl for k in ["item code", "drug code", "code"]) and "name" not in cl:
                                    header_map["code"] = c_idx
                                elif any(k in cl for k in ["received date", "receipt date", "inward date", "date of receipt"]):
                                    header_map["date"] = c_idx
                                elif any(k in cl for k in ["drug name", "medicine name", "item particulars", "particulars"]):
                                    header_map["drug"] = c_idx
                                elif any(k in cl for k in ["coming from", "supplier", "distributor", "source", "vendor", "from store", "received from"]) or cl == "from":
                                    header_map["from"] = c_idx
                                elif "batch" in cl:
                                    header_map["batch"] = c_idx
                                elif any(k in cl for k in ["received quantity", "inward quantity", "quantity", "qty"]):
                                    if "value" not in cl and "date" not in cl:
                                        header_map["qty"] = c_idx
                                elif "expiry" in cl:
                                    header_map["expiry"] = c_idx
                                elif "value" in cl:
                                    header_map["value"] = c_idx
                            continue

                        # Data Row (starts with integer SNo)
                        if first.isdigit():
                            issue_col = header_map.get("issue", 1)
                            d_col = header_map.get("date", 2)
                            drug_col = header_map.get("drug", 4)
                            code_col = header_map.get("code", -1)
                            b_col = header_map.get("batch", 5)
                            q_col = header_map.get("qty", 8)
                            exp_col = header_map.get("expiry", 7)
                            val_col = header_map.get("value", 9)
                            from_col = header_map.get("from", -1)

                            from_val = str(row[from_col] or "").strip() if from_col != -1 and len(row) > from_col else ""
                            coming_from_val = from_val or current_coming_from or "Against Online Received" 

                            raw_issue_str = str(row[issue_col] or "").strip() if len(row) > issue_col else ""
                            issue_no = ""
                            parsed_issue_d = None
                            if "/" in raw_issue_str:
                                parts = [p.strip() for p in raw_issue_str.split("/") if p.strip()]
                                if len(parts) >= 2:
                                    issue_no = parts[0]
                                    parsed_issue_d = clean_date_str(parts[1])
                                elif len(parts) == 1:
                                    issue_no = parts[0]
                            else:
                                issue_no = raw_issue_str

                            raw_d = str(row[d_col] or "").strip() if len(row) > d_col else ""
                            parsed_d = clean_date_str(raw_d)
                            raw_drug = re.sub(r"\s+", " ", str(row[drug_col] or "")).strip() if len(row) > drug_col else ""
                            raw_code = str(row[code_col] or "").strip().upper() if code_col != -1 and len(row) > code_col else ""
                            raw_code = re.sub(r"[\[\]]", "", raw_code).strip()
                            batch = str(row[b_col] or "").strip() if len(row) > b_col else ""
                            raw_q = str(row[q_col] or "").replace(",", "").strip() if len(row) > q_col else ""
                            raw_exp = str(row[exp_col] or "").strip() if len(row) > exp_col else ""
                            parsed_exp = clean_date_str(raw_exp)

                            try:
                                qty = int(float(raw_q)) if raw_q else 0
                            except ValueError:
                                qty = 0

                            try:
                                val_str = str(row[val_col] or "").replace(",", "").strip() if len(row) > val_col else "0"
                                val = float(val_str)
                            except ValueError:
                                val = 0.0

                            if not raw_drug:
                                continue

                            code = raw_code or extract_drug_code(raw_drug).upper()
                            if not code and re.match(r"^[DSR]\d{3,5}$", raw_drug.upper()):
                                code = raw_drug.upper()

                            clean = clean_drug_name(raw_drug)
                            clean_k = re.sub(r"[^a-z0-9]", "", clean.lower())
                            full_k = re.sub(r"[^a-z0-9]", "", raw_drug.lower())

                            med = None
                            if code and code in meds_by_code:
                                med = meds_by_code[code]
                            elif clean_k and clean_k in meds_by_clean:
                                med = meds_by_clean[clean_k]
                            elif full_k and full_k in meds_by_full:
                                med = meds_by_full[full_k]
                            else:
                                if len(clean_k) >= 6:
                                    for ck, m in meds_by_clean.items():
                                        if len(ck) >= 6 and (clean_k in ck or ck in clean_k):
                                            med = m
                                            break

                            is_flagged = False
                            flag_reason = ""
                            if parsed_d is None:
                                is_flagged = True
                                flag_reason = f"Unclear receipt date: '{raw_d}'"
                            elif qty <= 0:
                                is_flagged = True
                                flag_reason = f"Invalid/zero quantity: '{raw_q}'"

                            staged_records.append(StagedStockReceipt(
                                batch_token=batch_token,
                                source_file=filename,
                                row_sno=first,
                                issue_no=issue_no,
                                issue_date=parsed_issue_d,
                                coming_from=coming_from_val,
                                raw_drug_name=raw_drug,
                                drug_code=code,
                                clean_name=clean or raw_drug,
                                matched_medicine=med,
                                receipt_date=parsed_d,
                                raw_date_str=raw_d,
                                quantity=qty,
                                batch_no=batch,
                                expiry_date=parsed_exp,
                                value=val,
                                is_new_medicine=(med is None),
                                is_flagged=is_flagged,
                                flag_reason=flag_reason,
                                status="PENDING"
                            ))

    elif fname_lower.endswith((".xlsx", ".xls")):
        wb = openpyxl.load_workbook(file_obj, data_only=True)
        sheet = wb.active
        rows = list(sheet.iter_rows(values_only=True))
        header_map = {}
        data_start_idx = 1
        for r_idx, row in enumerate(rows):
            if not row or not any(cell is not None for cell in row):
                continue
            r_str = [re.sub(r"\s+", " ", str(c or "")).strip().lower() for c in row]
            has_drug = any(re.search(r"drug|medicine|particulars", c) for c in r_str)
            has_qty = any(re.search(r"qty|quantity|received|inward", c) for c in r_str if "value" not in c and "date" not in c)
            if has_drug and has_qty:
                for c_idx, cl in enumerate(r_str):
                    if any(k in cl for k in ["item code", "drug code", "code"]) and "name" not in cl:
                        header_map["code"] = c_idx
                    elif any(k in cl for k in ["received date", "receipt date", "inward date", "date of receipt", "date"]):
                        if "exp" not in cl and "mfg" not in cl and "manuf" not in cl:
                            header_map["date"] = c_idx
                    elif any(k in cl for k in ["drug name", "medicine name", "item particulars", "particulars", "drug", "medicine"]):
                        if "code" not in cl and "qty" not in cl:
                            header_map["drug"] = c_idx
                    elif "batch" in cl:
                        header_map["batch"] = c_idx
                    elif any(k in cl for k in ["received quantity", "inward quantity", "quantity", "qty"]):
                        if "value" not in cl and "date" not in cl:
                            header_map["qty"] = c_idx
                    elif "expiry" in cl or "exp" in cl:
                        header_map["expiry"] = c_idx
                    elif "value" in cl or "amount" in cl:
                        header_map["value"] = c_idx
                data_start_idx = r_idx + 1
                break

        for r_idx, row in enumerate(rows[data_start_idx:]):
            if not row or not any(cell is not None for cell in row):
                continue
            drug_col = header_map.get("drug", 2 if len(row) > 2 else 0)
            code_col = header_map.get("code", 3 if len(row) > 3 else -1)
            q_col = header_map.get("qty", 4 if len(row) > 4 else 1)
            d_col = header_map.get("date", 1 if len(row) > 1 else -1)
            b_col = header_map.get("batch", -1)
            exp_col = header_map.get("expiry", -1)

            raw_drug = re.sub(r"\s+", " ", str(row[drug_col] or "")).strip() if len(row) > drug_col else ""
            raw_code = str(row[code_col] or "").strip().upper() if code_col != -1 and len(row) > code_col else ""
            raw_code = re.sub(r"[\[\]]", "", raw_code).strip()
            if not raw_drug or raw_drug.lower() in ["none", "drug name", "item name", "total"]:
                continue

            raw_d = str(row[d_col] or "").strip() if d_col != -1 and len(row) > d_col else ""
            parsed_d = clean_date_str(raw_d)
            raw_q = str(row[q_col] or "").replace(",", "").strip() if len(row) > q_col else ""
            try:
                qty = int(float(raw_q)) if raw_q else 0
            except ValueError:
                qty = 0

            batch = str(row[b_col] or "").strip() if b_col != -1 and len(row) > b_col else ""
            raw_exp = str(row[exp_col] or "").strip() if exp_col != -1 and len(row) > exp_col else ""
            parsed_exp = clean_date_str(raw_exp)

            code = raw_code or extract_drug_code(raw_drug).upper()
            if not code and re.match(r"^[DSR]\d{3,5}$", raw_drug.upper()):
                code = raw_drug.upper()

            clean = clean_drug_name(raw_drug)
            clean_k = re.sub(r"[^a-z0-9]", "", clean.lower())
            full_k = re.sub(r"[^a-z0-9]", "", raw_drug.lower())

            med = None
            if code and code in meds_by_code: med = meds_by_code[code]
            elif clean_k and clean_k in meds_by_clean: med = meds_by_clean[clean_k]
            elif full_k and full_k in meds_by_full: med = meds_by_full[full_k]
            else:
                if len(clean_k) >= 6:
                    for ck, m in meds_by_clean.items():
                        if len(ck) >= 6 and (clean_k in ck or ck in clean_k):
                            med = m
                            break

            is_flagged = False
            flag_reason = ""
            if parsed_d is None:
                is_flagged = True
                flag_reason = f"Unclear receipt date: '{raw_d}'"
            elif qty <= 0:
                is_flagged = True
                flag_reason = f"Invalid/zero quantity: '{raw_q}'"

            staged_records.append(StagedStockReceipt(
                batch_token=batch_token,
                source_file=filename,
                row_sno=str(r_idx + 1),
                coming_from="Against Online Received",
                raw_drug_name=raw_drug,
                drug_code=code,
                clean_name=clean or raw_drug,
                matched_medicine=med,
                receipt_date=parsed_d,
                raw_date_str=raw_d,
                quantity=qty,
                batch_no=batch,
                expiry_date=parsed_exp,
                is_new_medicine=(med is None),
                is_flagged=is_flagged,
                flag_reason=flag_reason,
                status="PENDING"
            ))

    elif fname_lower.endswith(".csv"):
        content_bytes = file_obj.read()
        try:
            text_str = content_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text_str = content_bytes.decode("latin-1", errors="ignore")
        reader = list(csv.reader(io.StringIO(text_str)))
        header_map = {}
        data_start_idx = 1
        for r_idx, row in enumerate(reader):
            if not row or not any(str(c).strip() for c in row):
                continue
            r_str = [re.sub(r"\s+", " ", str(c or "")).strip().lower() for c in row]
            has_drug = any(re.search(r"drug|medicine|particulars", c) for c in r_str)
            has_qty = any(re.search(r"qty|quantity|received|inward", c) for c in r_str if "value" not in c and "date" not in c)
            if has_drug and has_qty:
                for c_idx, cl in enumerate(r_str):
                    if any(k in cl for k in ["item code", "drug code", "code"]) and "name" not in cl:
                        header_map["code"] = c_idx
                    elif any(k in cl for k in ["received date", "receipt date", "inward date", "date of receipt", "date"]):
                        if "exp" not in cl and "mfg" not in cl:
                            header_map["date"] = c_idx
                    elif any(k in cl for k in ["drug name", "medicine name", "item particulars", "particulars", "drug", "medicine"]):
                        if "code" not in cl and "qty" not in cl:
                            header_map["drug"] = c_idx
                    elif "batch" in cl:
                        header_map["batch"] = c_idx
                    elif any(k in cl for k in ["received quantity", "inward quantity", "quantity", "qty"]):
                        if "value" not in cl and "date" not in cl:
                            header_map["qty"] = c_idx
                    elif "expiry" in cl or "exp" in cl:
                        header_map["expiry"] = c_idx
                data_start_idx = r_idx + 1
                break

        for r_idx, row in enumerate(reader[data_start_idx:]):
            if not row or not any(str(c).strip() for c in row):
                continue
            drug_col = header_map.get("drug", 2 if len(row) > 2 else 0)
            code_col = header_map.get("code", 3 if len(row) > 3 else -1)
            q_col = header_map.get("qty", 4 if len(row) > 4 else 1)
            d_col = header_map.get("date", 1 if len(row) > 1 else -1)
            b_col = header_map.get("batch", -1)
            exp_col = header_map.get("expiry", -1)

            raw_drug = re.sub(r"\s+", " ", str(row[drug_col] or "")).strip() if len(row) > drug_col else ""
            raw_code = str(row[code_col] or "").strip().upper() if code_col != -1 and len(row) > code_col else ""
            raw_code = re.sub(r"[\[\]]", "", raw_code).strip()
            if not raw_drug or raw_drug.lower() in ["none", "drug name", "item name", "total"]:
                continue

            raw_d = str(row[d_col] or "").strip() if d_col != -1 and len(row) > d_col else ""
            parsed_d = clean_date_str(raw_d)
            raw_q = str(row[q_col] or "").replace(",", "").strip() if len(row) > q_col else ""
            try:
                qty = int(float(raw_q)) if raw_q else 0
            except ValueError:
                qty = 0

            batch = str(row[b_col] or "").strip() if b_col != -1 and len(row) > b_col else ""
            raw_exp = str(row[exp_col] or "").strip() if exp_col != -1 and len(row) > exp_col else ""
            parsed_exp = clean_date_str(raw_exp)

            code = raw_code or extract_drug_code(raw_drug).upper()
            if not code and re.match(r"^[DSR]\d{3,5}$", raw_drug.upper()):
                code = raw_drug.upper()

            clean = clean_drug_name(raw_drug)
            clean_k = re.sub(r"[^a-z0-9]", "", clean.lower())
            full_k = re.sub(r"[^a-z0-9]", "", raw_drug.lower())

            med = None
            if code and code in meds_by_code: med = meds_by_code[code]
            elif clean_k and clean_k in meds_by_clean: med = meds_by_clean[clean_k]
            elif full_k and full_k in meds_by_full: med = meds_by_full[full_k]
            else:
                if len(clean_k) >= 6:
                    for ck, m in meds_by_clean.items():
                        if len(ck) >= 6 and (clean_k in ck or ck in clean_k):
                            med = m
                            break

            is_flagged = False
            flag_reason = ""
            if parsed_d is None:
                is_flagged = True
                flag_reason = f"Unclear receipt date: '{raw_d}'"
            elif qty <= 0:
                is_flagged = True
                flag_reason = f"Invalid/zero quantity: '{raw_q}'"

            staged_records.append(StagedStockReceipt(
                batch_token=batch_token,
                source_file=filename,
                row_sno=str(r_idx + 1),
                coming_from="Against Online Received",
                raw_drug_name=raw_drug,
                drug_code=code,
                clean_name=clean or raw_drug,
                matched_medicine=med,
                receipt_date=parsed_d,
                raw_date_str=raw_d,
                quantity=qty,
                batch_no=batch,
                expiry_date=parsed_exp,
                is_new_medicine=(med is None),
                is_flagged=is_flagged,
                flag_reason=flag_reason,
                status="PENDING"
            ))

    with transaction.atomic():
        StagedStockReceipt.objects.bulk_create(staged_records)

    total_rows = len(staged_records)
    matched_cnt = sum(1 for s in staged_records if not s.is_new_medicine)
    new_cnt = sum(1 for s in staged_records if s.is_new_medicine)
    flagged_cnt = sum(1 for s in staged_records if s.is_flagged)
    total_units = sum(s.quantity for s in staged_records)
    dates = [s.receipt_date for s in staged_records if s.receipt_date]
    detected_date = dates[0] if dates else None

    return total_rows, matched_cnt, new_cnt, flagged_cnt, total_units, detected_date


def commit_staged_stock_receipts(batch_token):
    """
    Section 4 & 5:
    Validates and commits staged stock receipts into the official registers.
    - Matched medicines: creates StockTransaction(RECEIPT)
    - New medicines: creates Medicine with opening stock and StockTransaction(OPENING)
    - Chronologically updates running balances
    """
    from .models import StagedStockReceipt

    staged_items = list(StagedStockReceipt.objects.filter(batch_token=batch_token, status="PENDING"))
    if not staged_items:
        return 0, 0, 0

    source_file = staged_items[0].source_file
    committed_receipts = 0
    new_medicines_created = 0

    meds_by_code = {m.code.upper(): m for m in Medicine.objects.all() if m.code}
    meds_by_clean = {re.sub(r"[^a-z0-9]", "", m.clean_name.lower()): m for m in Medicine.objects.all() if m.clean_name}

    with transaction.atomic():
        for item in staged_items:
            med = item.matched_medicine
            if not med:
                # Check cache again in case another row created it
                if item.drug_code and item.drug_code in meds_by_code:
                    med = meds_by_code[item.drug_code]
                elif item.clean_name:
                    ck = re.sub(r"[^a-z0-9]", "", item.clean_name.lower())
                    if ck in meds_by_clean:
                        med = meds_by_clean[ck]

            if med:
                StockTransaction.objects.create(
                    medicine=med,
                    transaction_type="RECEIPT",
                    issue_no=item.issue_no,
                    issue_date=item.issue_date,
                    invoice_no=item.issue_no,
                    inward_date=item.receipt_date,
                    coming_from=item.coming_from or "Against Online Received",
                    inward_qty=item.quantity,
                    batch_no=item.batch_no,
                    expiry_date=item.expiry_date,
                    source_file=source_file,
                )
                committed_receipts += 1
            else:
                max_sl = Medicine.objects.aggregate(Max("sl_no"))["sl_no__max"] or 0
                next_sl = max_sl + 1
                cat = detect_category(item.raw_drug_name)

                new_med = Medicine.objects.create(
                    name=item.raw_drug_name,
                    sl_no=next_sl,
                    code=item.drug_code,
                    clean_name=item.clean_name or item.raw_drug_name,
                    category=cat,
                    opening_stock=item.quantity,
                    current_stock=item.quantity,
                    total_received=0,
                    total_distributed=0
                )
                StockTransaction.objects.create(
                    medicine=new_med,
                    transaction_type="OPENING",
                    invoice_no="",
                    inward_date=item.receipt_date,
                    coming_from="",
                    inward_qty=item.quantity,
                    balance=item.quantity,
                    batch_no=item.batch_no,
                    expiry_date=item.expiry_date,
                    source_file=source_file,
                )
                if item.drug_code:
                    meds_by_code[item.drug_code] = new_med
                if item.clean_name:
                    meds_by_clean[re.sub(r"[^a-z0-9]", "", item.clean_name.lower())] = new_med
                new_medicines_created += 1

            item.status = "CONFIRMED"
            item.save()

    # Section 4: Recalculate running balances across the timeline
    recalculate_all_balances()

    UploadLog.objects.create(
        file_name=source_file,
        file_type="RECEIPT_REGISTER",
        records_added=committed_receipts + new_medicines_created,
        status="SUCCESS",
        details=f"Verified & committed {committed_receipts} new stock receipts and initialized {new_medicines_created} new medicine registers from {source_file}."
    )

    return committed_receipts, new_medicines_created, len(staged_items)


def parse_new_stock_receipt(file_obj, filename="New_Stock_Received.xlsx", default_date=None):
    """Direct wrapper: stages and commits in one shot."""
    import uuid
    token = uuid.uuid4().hex[:16]
    extract_and_stage_new_stock(file_obj, filename, batch_token=token)
    matched, new_created, total = commit_staged_stock_receipts(token)
    return matched, new_created, 0
