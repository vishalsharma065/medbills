import uuid
import io
import os
import tempfile
import urllib.parse
from django.shortcuts import render, get_object_or_404, redirect
from django.contrib import messages
from django.http import HttpResponse, Http404
from django.db.models import Sum, Count, Q
from django.core.paginator import Paginator

from .models import Medicine, StockTransaction, UploadLog, UnmatchedRecord, StagedStockReceipt
from .parsers import (
    extract_and_stage_new_stock,
    commit_staged_stock_receipts,
    parse_stock_register,
    parse_issue_register_pdf,
    parse_issue_register_excel,
    parse_new_stock_receipt,
    parse_date_str
)
from .ledger_engine import recalculate_all_balances, recalculate_single_medicine, get_transaction_sort_key
from .bill_generator import (
    generate_single_medicine_excel,
    generate_single_medicine_pdf,
    generate_consolidated_medicine_pdf,
    generate_master_excel_register,
    generate_all_registers_zip,
    format_date_ddmmyyyy,
    clean_pdf_filename,
    get_opening_display_date
)


def stock_register_home_view(request):
    """Primary Hub: Manage previous stock list, ingest distributions, add new stock, and view all registers."""
    if request.method == 'POST':
        action = request.POST.get('action')
        
        # 1. Upload Previous Stock List (CSV/Excel)
        if action == 'upload_stock':
            uploaded_file = request.FILES.get('stock_file')
            if not uploaded_file:
                messages.error(request, 'Please select a CSV or Excel previous stock list file.')
                return redirect('stock_register_home')
            
            replace_existing = request.POST.get('replace_existing') == '1'
            if replace_existing:
                StockTransaction.objects.all().delete()
                Medicine.objects.all().delete()
                UnmatchedRecord.objects.all().delete()
            
            created, updated = parse_stock_register(uploaded_file, uploaded_file.name)
            total = Medicine.objects.count()
            total_stock = sum(m.opening_stock for m in Medicine.objects.all())
            messages.success(
                request,
                f"Previous Stock List '{uploaded_file.name}' processed successfully! "
                f"Loaded {total} medicines with {total_stock:,} total opening units."
            )
            return redirect('stock_register_home')
            
        # 2. Upload Distribution Records (PDF or Excel)
        elif action == 'upload_distribution':
            uploaded_file = request.FILES.get('distribution_file')
            if not uploaded_file:
                messages.error(request, 'Please select a distribution file (PDF or Excel).')
                return redirect('stock_register_home')
            
            fname = uploaded_file.name.lower()
            if fname.endswith('.pdf'):
                matched, unmatched = parse_issue_register_pdf(uploaded_file, uploaded_file.name)
            else:
                matched, unmatched = parse_issue_register_excel(uploaded_file, uploaded_file.name)
                
            messages.success(
                request,
                f"Distribution file '{uploaded_file.name}' processed successfully! "
                f"Matched and deducted {matched:,} distribution entries. "
                f"{unmatched} unmatched records recorded in the validation report."
            )
            return redirect('stock_register_home')

        # 3. Upload New Stock Received (PDF, Excel, or CSV)
        elif action == 'upload_new_stock':
            uploaded_file = request.FILES.get('receipt_file')
            if not uploaded_file:
                messages.error(request, 'Please select a new stock file (PDF, Excel, or CSV).')
                return redirect('stock_register_home')

            commit_mode = request.POST.get('commit_mode', 'direct')
            batch_token = uuid.uuid4().hex[:16]
            total_rows, matched_cnt, new_cnt, flagged_cnt, total_units, detected_date = extract_and_stage_new_stock(
                uploaded_file, uploaded_file.name, batch_token=batch_token
            )
            if total_rows == 0:
                messages.error(request, f"Could not extract any valid medicine stock rows from '{uploaded_file.name}'.")
                return redirect('stock_register_home')

            # If user chose direct update, commit immediately and update sheets!
            if commit_mode == 'direct':
                committed, new_created, total = commit_staged_stock_receipts(batch_token)
                d_str = detected_date.strftime("%d/%m/%Y") if detected_date else "documented dates"
                messages.success(
                    request,
                    f"New Stock File '{uploaded_file.name}' Processed! "
                    f"Updated {committed} medicine register sheets with +{total_units:,} units (Receipt Date: {d_str}), "
                    f"and initialized {new_created} new medicine registers."
                )
                return redirect('stock_register_home')
            else:
                messages.info(
                    request,
                    f"Extracted {total_rows} items ({total_units:,} units) from '{uploaded_file.name}'. "
                    f"Please verify dates and quantities below before committing to registers."
                )
                return redirect('preview_stock_receipt', batch_token=batch_token)

        # 3b. Quick 1-Click Process Preloaded receive.pdf (201 Records)
        elif action == 'process_receive_pdf':
            pdf_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'sample_data', 'receive.pdf')
            if os.path.exists(pdf_path):
                batch_token = uuid.uuid4().hex[:16]
                with open(pdf_path, 'rb') as f:
                    total_rows, matched_cnt, new_cnt, flagged_cnt, total_units, detected_date = extract_and_stage_new_stock(
                        f, 'receive.pdf', batch_token=batch_token
                    )
                committed, new_created, total = commit_staged_stock_receipts(batch_token)
                messages.success(
                    request,
                    f"Processed 'receive.pdf'! Added {committed} new stock receipts (+{total_units:,} units dated 16/10/2026) "
                    f"and initialized {new_created} new registers. All sheets updated!"
                )
            else:
                messages.error(request, 'receive.pdf not found in sample_data directory.')
            return redirect('stock_register_home')

        # 4. Quick 1-Click Load Preloaded Stock (296 Meds)
        elif action == 'reload_sample_stock':
            sample_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'sample_data', 'Facility_Stock_Register.csv')
            if os.path.exists(sample_path):
                StockTransaction.objects.all().delete()
                Medicine.objects.all().delete()
                UnmatchedRecord.objects.all().delete()
                with open(sample_path, 'rb') as f:
                    created, updated = parse_stock_register(f, 'Facility Stock RegisterGaya-SDH-Sherghatty_SDH-Drug-.csv')
                total = Medicine.objects.count()
                total_stock = sum(m.opening_stock for m in Medicine.objects.all())
                messages.success(
                    request,
                    f"Reloaded Previous Stock List! {total} medicines with {total_stock:,} opening units loaded."
                )
            else:
                messages.error(request, 'Preloaded stock CSV file not found on disk.')
            return redirect('stock_register_home')

        # 5. Quick 1-Click Process Preloaded Distribution PDF (1,279 Entries)
        elif action == 'process_sample_distribution':
            sample_pdf = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'sample_data', 'Sale_Issue_Register.pdf')
            if os.path.exists(sample_pdf):
                with open(sample_pdf, 'rb') as f:
                    matched, unmatched = parse_issue_register_pdf(f, 'Sale / Issue Register.pdf')
                messages.success(
                    request,
                    f"Processed 127-Page Distribution PDF! Matched and deducted {matched:,} distribution records. "
                    f"{unmatched} unmatched records recorded in the validation audit."
                )
            else:
                messages.error(request, 'Preloaded distribution PDF not found on disk.')
            return redirect('stock_register_home')

        # 6. Quick 1-Click Load Sample New Stock Received
        elif action == 'load_sample_new_stock':
            sample_receipt = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'sample_data', 'New_Stock_Received_Sample.csv')
            if os.path.exists(sample_receipt):
                with open(sample_receipt, 'rb') as f:
                    matched, created_new, flagged = parse_new_stock_receipt(f, 'New_Stock_Received_Sample.csv')
                messages.success(
                    request,
                    f"Loaded Sample New Stock Received! Added {matched} receipts to existing medicines, "
                    f"created {created_new} brand new medicine register, and updated balances."
                )
            else:
                messages.error(request, 'Sample new stock file not found on disk.')
            return redirect('stock_register_home')

        # 7. Clear All Data
        elif action == 'clear_all':
            StockTransaction.objects.all().delete()
            Medicine.objects.all().delete()
            UnmatchedRecord.objects.all().delete()
            UploadLog.objects.all().delete()
            messages.warning(request, 'Database reset completely. Ready for fresh file upload.')
            return redirect('stock_register_home')

    # Load all medicines in exact register order (sl_no)
    medicines = list(Medicine.objects.all().order_by('sl_no', 'id'))
    total_meds = len(medicines)
    total_opening_units = sum(m.opening_stock for m in medicines)
    total_received_units = sum(m.total_received for m in medicines)
    total_distributed_units = sum(m.total_distributed for m in medicines)
    total_current_balance = sum(m.current_stock for m in medicines)
    
    in_stock_count = sum(1 for m in medicines if m.current_stock > 0)
    zero_stock_count = sum(1 for m in medicines if m.current_stock == 0)
    overdrawn_count = sum(1 for m in medicines if m.current_stock < 0)
    unmatched_count = UnmatchedRecord.objects.count()
    total_distribution_entries = StockTransaction.objects.filter(transaction_type='ISSUE').count()
    total_receipt_entries = StockTransaction.objects.filter(transaction_type='RECEIPT').count()

    pending_staged = StagedStockReceipt.objects.filter(status='PENDING')
    pending_staged_count = pending_staged.count()
    first_staged = pending_staged.first()
    pending_batch_token = first_staged.batch_token if first_staged else None
    pending_file_name = first_staged.source_file if first_staged else ''

    categories = sorted(list(set(m.category for m in medicines if m.category)))
    recent_uploads = UploadLog.objects.all()[:8]

    context = {
        'medicines': medicines,
        'total_meds': total_meds,
        'total_opening_units': total_opening_units,
        'total_received_units': total_received_units,
        'total_distributed_units': total_distributed_units,
        'total_current_balance': total_current_balance,
        'in_stock_count': in_stock_count,
        'zero_stock_count': zero_stock_count,
        'overdrawn_count': overdrawn_count,
        'unmatched_count': unmatched_count,
        'total_distribution_entries': total_distribution_entries,
        'total_receipt_entries': total_receipt_entries,
        'pending_staged_count': pending_staged_count,
        'pending_batch_token': pending_batch_token,
        'pending_file_name': pending_file_name,
        'categories': categories,
        'recent_uploads': recent_uploads,
    }
    return render(request, 'inventory/stock_register_home.html', context)


def medicine_register_view(request, pk):
    """
    Individual 14-column register view strictly following Section 1 template:
    | S. No. | Issue No. | Issue Date | Date | Drug Name | Expiry Date | Batch No. | Coming From | Quantity | Date | Issued To | Quantity | Balance | Signature |
    All dates formatted as DD/MM/YYYY.
    Row 1: Opening stock with 01/11/2026.
    Row 2: Blank row.
    Row 3..N: Chronological Transactions (Receipts & Distributions).
    """
    medicine = get_object_or_404(Medicine, pk=pk)
    recalculate_single_medicine(medicine)
    
    prev_med = Medicine.objects.filter(sl_no__lt=medicine.sl_no).order_by('-sl_no').first()
    next_med = Medicine.objects.filter(sl_no__gt=medicine.sl_no).order_by('sl_no').first()
    
    txs = list(medicine.transactions.exclude(transaction_type='OPENING'))
    txs.sort(key=get_transaction_sort_key)
    
    running_balance = medicine.opening_stock
    distribution_rows = []
    
    s_counter = 2
    for tx in txs:
        prev_bal = running_balance
        if tx.transaction_type == 'RECEIPT':
            running_balance += tx.inward_qty
            distribution_rows.append({
                'sno': s_counter,
                'tx': tx,
                'type': 'RECEIPT',
                'issue_no': tx.issue_no or '',
                'issue_date': format_date_ddmmyyyy(tx.issue_date),
                'date_in': format_date_ddmmyyyy(tx.inward_date),
                'drug_name': medicine.clean_name or medicine.name,
                'expiry_date': format_date_ddmmyyyy(tx.expiry_date),
                'batch_no': tx.batch_no or '',
                'coming_from': tx.coming_from or '',
                'quantity_in': tx.inward_qty,
                'date_out': '',
                'issued_to': '',
                'quantity_out': '',
                'balance': running_balance,
                'signature': '',
                'is_negative': False,
                'prev_balance': prev_bal,
            })
        else: # ISSUE
            running_balance -= tx.outward_qty
            is_negative = (running_balance < 0)
            distribution_rows.append({
                'sno': s_counter,
                'tx': tx,
                'type': 'ISSUE',
                'issue_no': '',
                'issue_date': '',
                'date_in': '',
                'drug_name': '',
                'expiry_date': '',
                'batch_no': '',
                'coming_from': '',
                'quantity_in': '',
                'date_out': format_date_ddmmyyyy(tx.outward_date),
                'issued_to': tx.issued_to or '',
                'quantity_out': tx.outward_qty,
                'balance': running_balance,
                'signature': '',
                'is_negative': is_negative,
                'prev_balance': prev_bal,
            })
        s_counter += 1
        
    context = {
        'medicine': medicine,
        'opening_date': get_opening_display_date(txs, fallback='01/11/2026'),
        'distribution_rows': distribution_rows,
        'total_received': sum(tx.inward_qty for tx in txs if tx.transaction_type == 'RECEIPT'),
        'total_issued': sum(tx.outward_qty for tx in txs if tx.transaction_type == 'ISSUE'),
        'final_balance': running_balance,
        'prev_med': prev_med,
        'next_med': next_med,
    }
    return render(request, 'inventory/medicine_register_bill.html', context)


def export_single_register_excel_view(request, pk):
    """Exports single medicine register to Excel (.xlsx) in the 14-column template."""
    medicine = get_object_or_404(Medicine, pk=pk)
    recalculate_single_medicine(medicine)
    
    buf = io.BytesIO()
    generate_single_medicine_excel(medicine, buf)
    buf.seek(0)
    
    filename = f"{clean_pdf_filename(medicine.clean_name or medicine.name)}.xlsx"
    
    response = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


def export_single_register_pdf_view(request, pk):
    """Feature A: Exports standalone A4 Landscape PDF for a single medicine."""
    medicine = get_object_or_404(Medicine, pk=pk)
    recalculate_single_medicine(medicine)
    
    buf = io.BytesIO()
    generate_single_medicine_pdf(medicine, buf)
    buf.seek(0)
    
    filename = f"{clean_pdf_filename(medicine.clean_name or medicine.name)}.pdf"
    
    response = HttpResponse(buf.getvalue(), content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response


def export_consolidated_pdf_view(request):
    """Feature B: Combines all medicine registers into a single consolidated PDF document."""
    recalculate_all_balances()
    buf = io.BytesIO()
    generate_consolidated_medicine_pdf(buf)
    buf.seek(0)
    
    response = HttpResponse(buf.getvalue(), content_type='application/pdf')
    response['Content-Disposition'] = 'attachment; filename="Consolidated_Medicine_Register_SDH_Sherghatty.pdf"'
    return response


def export_master_excel_view(request):
    """Exports master Excel workbook containing registers for all medicines."""
    recalculate_all_balances()
    buf = io.BytesIO()
    generate_master_excel_register(buf)
    buf.seek(0)
    
    response = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = 'attachment; filename="SDH_Sherghatty_Master_Stock_Register.xlsx"'
    return response


def export_all_registers_zip_view(request):
    """Generates a ZIP archive containing individual register files for all medicines (Feature A batch)."""
    recalculate_all_balances()
    file_format = request.GET.get('format', 'excel').lower()
    if file_format not in ['excel', 'pdf']:
        file_format = 'excel'
        
    ext = 'xlsx' if file_format == 'excel' else 'pdf'
    with tempfile.NamedTemporaryFile(suffix='.zip', delete=False) as tmp:
        tmp_path = tmp.name
        
    try:
        generate_all_registers_zip(tmp_path, file_format=file_format)
        with open(tmp_path, 'rb') as f:
            data = f.read()
            
        response = HttpResponse(data, content_type='application/zip')
        response['Content-Disposition'] = f'attachment; filename="Sherghatty_SDH_All_{ext.upper()}_Registers.zip"'
        return response
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def validation_report_view(request):
    """Section 6 Data Validation & Audit Report."""
    medicines = Medicine.objects.all().order_by('sl_no', 'id')
    overdrawn_meds = [m for m in medicines if m.current_stock < 0]
    unmatched_records = UnmatchedRecord.objects.all().order_by('id')
    
    total_meds = len(medicines)
    total_issues = StockTransaction.objects.filter(transaction_type='ISSUE').count()
    unmatched_count = unmatched_records.count()
    matched_count = total_issues

    context = {
        'total_meds': total_meds,
        'matched_count': matched_count,
        'unmatched_count': unmatched_count,
        'overdrawn_meds': overdrawn_meds,
        'unmatched_records': unmatched_records,
    }
    return render(request, 'inventory/validation_report.html', context)


def preview_stock_receipt_view(request, batch_token):
    """
    Section 3: Interactive Data Validation & Verification Screen
    Displays extracted receipt date, quantities, and medicine matches for confirmation
    before any official register is updated.
    """
    items = list(StagedStockReceipt.objects.filter(batch_token=batch_token, status='PENDING'))
    if not items:
        messages.warning(request, 'No pending stock receipts found for this session.')
        return redirect('stock_register_home')

    if request.method == 'POST':
        action = request.POST.get('action')
        
        if action == 'confirm':
            # Check if user set a bulk date override
            bulk_date_str = request.POST.get('bulk_date', '').strip()
            if bulk_date_str:
                bulk_d = parse_date_str(bulk_date_str)
                if bulk_d:
                    StagedStockReceipt.objects.filter(batch_token=batch_token, status='PENDING').update(receipt_date=bulk_d)

            committed, new_created, total = commit_staged_stock_receipts(batch_token)
            messages.success(
                request,
                f"Verification Approved! Successfully committed {committed:,} stock receipts to existing registers "
                f"and initialized {new_created} new medicine register(s). Running balances updated."
            )
            return redirect('stock_register_home')

        elif action == 'discard':
            StagedStockReceipt.objects.filter(batch_token=batch_token).delete()
            messages.info(request, 'Staged stock receipt upload discarded. No registers were modified.')
            return redirect('stock_register_home')

        elif action == 'update_row':
            row_id = request.POST.get('row_id')
            row_item = get_object_or_404(StagedStockReceipt, id=row_id, batch_token=batch_token)
            new_qty = request.POST.get('quantity')
            new_date_str = request.POST.get('receipt_date')
            if new_qty:
                try:
                    row_item.quantity = int(new_qty)
                except ValueError:
                    pass
            if new_date_str:
                d = parse_date_str(new_date_str)
                if d:
                    row_item.receipt_date = d
            new_issue_no = request.POST.get('issue_no')
            if new_issue_no is not None:
                row_item.issue_no = new_issue_no.strip()
            new_coming_from = request.POST.get('coming_from')
            if new_coming_from is not None:
                row_item.coming_from = new_coming_from.strip()
            row_item.is_flagged = False
            row_item.flag_reason = ''
            row_item.save()
            messages.success(request, f"Updated row #{row_item.row_sno} ({row_item.clean_name}): Qty={row_item.quantity:,}, Date={row_item.receipt_date}")
            return redirect('preview_stock_receipt', batch_token=batch_token)

    source_file = items[0].source_file
    total_count = len(items)
    total_units = sum(i.quantity for i in items)
    matched_count = sum(1 for i in items if not i.is_new_medicine)
    new_count = sum(1 for i in items if i.is_new_medicine)
    flagged_count = sum(1 for i in items if i.is_flagged)
    dates = [i.receipt_date for i in items if i.receipt_date]
    detected_date = dates[0] if dates else None

    context = {
        'batch_token': batch_token,
        'source_file': source_file,
        'items': items,
        'total_count': total_count,
        'total_units': total_units,
        'matched_count': matched_count,
        'new_count': new_count,
        'flagged_count': flagged_count,
        'detected_date': detected_date,
    }
    return render(request, 'inventory/preview_stock_receipt.html', context)
