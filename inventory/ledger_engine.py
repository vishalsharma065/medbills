from django.db import transaction
import datetime
from .models import Medicine, StockTransaction


def get_transaction_sort_key(tx):
    if tx.transaction_type == 'OPENING':
        return (datetime.date(1990, 1, 1), 0, tx.id)
    d = tx.outward_date or tx.inward_date or tx.created_at.date()
    priority = 1 if tx.transaction_type == 'RECEIPT' else 2
    return (d, priority, tx.id)


def recalculate_single_medicine(medicine):
    """
    Recalculates running balance strictly per medicine:
    Remaining Balance = Previous Balance - Quantity Distributed.
    Flags any transaction where distribution exceeds available stock.
    """
    txs = list(medicine.transactions.all())
    txs.sort(key=get_transaction_sort_key)

    running_balance = medicine.opening_stock
    total_in = 0
    total_out = 0

    with transaction.atomic():
        for tx in txs:
            if tx.transaction_type == 'OPENING':
                running_balance = medicine.opening_stock
                tx.balance = running_balance
                tx.inward_qty = medicine.opening_stock
                tx.is_flagged = False
                tx.flag_reason = ''
            elif tx.transaction_type == 'RECEIPT':
                running_balance += tx.inward_qty
                total_in += tx.inward_qty
                tx.balance = running_balance
                tx.is_flagged = False
                tx.flag_reason = ''
            elif tx.transaction_type == 'ISSUE':
                prev_bal = running_balance
                running_balance -= tx.outward_qty
                total_out += tx.outward_qty
                tx.balance = running_balance
                
                if running_balance < 0:
                    tx.is_flagged = True
                    tx.flag_reason = f"Outward quantity ({tx.outward_qty}) exceeds available balance ({prev_bal})"
                else:
                    tx.is_flagged = False
                    tx.flag_reason = ''
                    
            tx.save(update_fields=['balance', 'inward_qty', 'is_flagged', 'flag_reason'])

        medicine.current_stock = running_balance
        medicine.total_received = total_in
        medicine.total_distributed = total_out
        medicine.save(update_fields=['current_stock', 'total_received', 'total_distributed'])

    return len(txs), running_balance


def recalculate_all_balances():
    medicines = Medicine.objects.all()
    count = 0
    for med in medicines:
        recalculate_single_medicine(med)
        count += 1
    return count
