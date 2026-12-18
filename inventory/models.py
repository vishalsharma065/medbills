from django.db import models
from django.utils import timezone
from datetime import timedelta
from django.contrib.auth.models import User
import re

class Medicine(models.Model):
    CATEGORY_CHOICES = [
        ('Tablet', 'Tablet'),
        ('Capsule', 'Capsule'),
        ('Syrup', 'Syrup'),
        ('Injection', 'Injection'),
        ('Powder', 'Powder'),
        ('Consumable', 'Consumable'),
        ('Cotton', 'Cotton'),
        ('Ointment', 'Ointment'),
        ('Drop', 'Drop'),
        ('IV Fluid', 'IV Fluid'),
        ('Solution', 'Solution'),
        ('Other', 'Other'),
    ]

    sl_no = models.PositiveIntegerField(default=0, db_index=True, help_text='Original Serial Number from Facility Stock Register')
    code = models.CharField(max_length=50, blank=True, default='', db_index=True, help_text='Item Code (e.g. D0061, S0009)')
    name = models.CharField(max_length=300, unique=True, db_index=True, help_text='Full official name from BMSICL')
    clean_name = models.CharField(max_length=300, blank=True, default='', help_text='Cleaned medicine name without codes')
    category = models.CharField(max_length=100, choices=CATEGORY_CHOICES, default='Tablet')
    batch_number = models.CharField(max_length=100, blank=True, default='', help_text='Default/Latest Batch')
    expiry_date = models.DateField(null=True, blank=True, help_text='Default/Latest Expiry Date')
    opening_stock = models.PositiveIntegerField(default=0, help_text='Stock recorded at register initiation')
    current_stock = models.IntegerField(default=0, help_text='Live balance stock')
    total_received = models.PositiveIntegerField(default=0, help_text='Total units inward received')
    total_distributed = models.PositiveIntegerField(default=0, help_text='Total units outward issued')
    unit = models.CharField(max_length=50, default='Nos')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['sl_no', 'code', 'name']
        verbose_name = 'Medicine'
        verbose_name_plural = 'Medicines'

    def __str__(self):
        code_prefix = f'[{self.code}] ' if self.code else ''
        return f'{code_prefix}{self.clean_name or self.name} (Stock: {self.current_stock})'

    def save(self, *args, **kwargs):
        if not self.code:
            m = re.search(r'\[([A-Za-z0-9\._\-]+)\]', self.name)
            if m:
                self.code = m.group(1).strip()
        if not self.clean_name:
            cleaned = re.sub(r'\[.*?\]', '', self.name)
            cleaned = re.sub(r'\s+', ' ', cleaned).strip(' -')
            self.clean_name = cleaned or self.name
        super().save(*args, **kwargs)

    @property
    def transaction_count(self):
        return self.transactions.count()


class StockTransaction(models.Model):
    TYPE_CHOICES = [
        ('OPENING', 'Opening Stock'),
        ('RECEIPT', 'Inward Receipt'),
        ('ISSUE', 'Outward Distribution'),
    ]

    medicine = models.ForeignKey(Medicine, related_name='transactions', on_delete=models.CASCADE)
    transaction_type = models.CharField(max_length=20, choices=TYPE_CHOICES, default='ISSUE')
    
    # INWARD COLUMNS (2 to 9 in 14-col template)
    issue_no = models.CharField(max_length=100, blank=True, default='', help_text='Issue No. from receiving document')
    issue_date = models.DateField(null=True, blank=True, help_text='Issue Date from receiving document')
    invoice_no = models.CharField(max_length=100, blank=True, default='', help_text='Invoice / PO No / Voucher No')
    inward_date = models.DateField(null=True, blank=True, help_text='Receipt Date')
    coming_from = models.CharField(max_length=255, blank=True, default='', help_text='Distributor / Supplier / BMSICL')
    inward_qty = models.PositiveIntegerField(default=0, help_text='Inward quantity received')

    # OUTWARD COLUMNS (7 to 9 in template)
    outward_date = models.DateField(null=True, blank=True, help_text='Issue Date')
    issued_to = models.CharField(max_length=255, blank=True, default='', help_text='Sub Store / Ward / ANM / Recipient')
    outward_qty = models.PositiveIntegerField(default=0, help_text='Outward quantity distributed')

    # BALANCE & AUDIT (10 & 11 in template)
    balance = models.IntegerField(default=0, help_text='Running stock balance after transaction')
    batch_no = models.CharField(max_length=100, blank=True, default='')
    expiry_date = models.DateField(null=True, blank=True)
    value = models.DecimalField(max_digits=12, decimal_places=2, default=0.00, help_text='Value in Rs')
    process_name = models.CharField(max_length=100, blank=True, default='')
    source_file = models.CharField(max_length=255, blank=True, default='')
    is_flagged = models.BooleanField(default=False)
    flag_reason = models.CharField(max_length=255, blank=True, default='')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['inward_date', 'outward_date', 'id']

    @property
    def effective_date(self):
        return self.inward_date or self.outward_date or self.created_at.date()

    def __str__(self):
        return f'[{self.transaction_type}] {self.medicine.clean_name}: In={self.inward_qty}, Out={self.outward_qty}, Bal={self.balance}'


class Distribution(models.Model):
    receipt_number = models.CharField(max_length=50, unique=True)
    recipient_name = models.CharField(max_length=200)
    organization = models.CharField(max_length=200, blank=True, default='')
    issued_at = models.DateTimeField(default=timezone.now)
    created_by = models.ForeignKey(User, on_delete=models.SET_NULL, null=True, blank=True)

    class Meta:
        ordering = ['-issued_at']

    def __str__(self):
        return f'{self.receipt_number} - {self.recipient_name}'

    @property
    def total_items_count(self):
        return self.items.count()

    @property
    def total_quantity(self):
        return sum(item.quantity for item in self.items.all())


class DistributionItem(models.Model):
    distribution = models.ForeignKey(Distribution, related_name='items', on_delete=models.CASCADE)
    medicine = models.ForeignKey(Medicine, on_delete=models.SET_NULL, null=True, blank=True)
    medicine_name = models.CharField(max_length=200)
    quantity = models.PositiveIntegerField()


class UploadLog(models.Model):
    FILE_TYPE_CHOICES = [
        ('STOCK_REGISTER', 'Facility Stock Register (Opening Stock)'),
        ('ISSUE_REGISTER', 'Sale / Issue Register PDF (Distributions)'),
        ('RECEIPT_REGISTER', 'Online Received / Inward Receipts'),
    ]
    file_name = models.CharField(max_length=255)
    file_type = models.CharField(max_length=50, choices=FILE_TYPE_CHOICES)
    uploaded_at = models.DateTimeField(auto_now_add=True)
    records_added = models.PositiveIntegerField(default=0)
    status = models.CharField(max_length=50, default='SUCCESS')
    details = models.TextField(blank=True, default='')

    class Meta:
        ordering = ['-uploaded_at']

    def __str__(self):
        return f'{self.file_name} ({self.file_type})'

class UnmatchedRecord(models.Model):
    source_file = models.CharField(max_length=255)
    row_sno = models.CharField(max_length=50, blank=True, default='')
    issue_no = models.CharField(max_length=100, blank=True, default='')
    issue_date = models.DateField(null=True, blank=True)
    date_str = models.CharField(max_length=50, blank=True, default='')
    recipient = models.CharField(max_length=255, blank=True, default='')
    raw_drug_name = models.CharField(max_length=300)
    drug_code = models.CharField(max_length=50, blank=True, default='')
    batch_no = models.CharField(max_length=100, blank=True, default='')
    quantity = models.PositiveIntegerField(default=0)
    reason = models.CharField(max_length=255, default='Not in previous stock list')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['id']

    def __str__(self):
        return f"{self.row_sno}: {self.raw_drug_name} ({self.quantity} units) - {self.reason}"


class StagedStockReceipt(models.Model):
    batch_token = models.CharField(max_length=64, db_index=True)
    source_file = models.CharField(max_length=255)
    row_sno = models.CharField(max_length=50, blank=True, default='')
    issue_no = models.CharField(max_length=100, blank=True, default='', help_text='Issue No. from receiving document')
    issue_date = models.DateField(null=True, blank=True, help_text='Issue Date from receiving document')
    coming_from = models.CharField(max_length=255, blank=True, default='', help_text='Distributor / Supplier / BMSICL / Process')
    raw_drug_name = models.CharField(max_length=300)
    drug_code = models.CharField(max_length=50, blank=True, default='')
    clean_name = models.CharField(max_length=300, blank=True, default='')
    matched_medicine = models.ForeignKey(Medicine, null=True, blank=True, on_delete=models.SET_NULL)
    receipt_date = models.DateField(null=True, blank=True)
    raw_date_str = models.CharField(max_length=50, blank=True, default='')
    quantity = models.PositiveIntegerField(default=0)
    batch_no = models.CharField(max_length=100, blank=True, default='')
    expiry_date = models.DateField(null=True, blank=True)
    unit = models.CharField(max_length=50, default='Nos')
    value = models.DecimalField(max_digits=12, decimal_places=2, default=0.00)
    is_new_medicine = models.BooleanField(default=False)
    is_flagged = models.BooleanField(default=False)
    flag_reason = models.CharField(max_length=255, blank=True, default='')
    status = models.CharField(max_length=50, default='PENDING')
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['id']

    def __str__(self):
        return f"{self.raw_drug_name} - Qty: {self.quantity} ({self.receipt_date})"
