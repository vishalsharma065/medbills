from django import forms
from .models import Medicine, StockTransaction

class StockRegisterUploadForm(forms.Form):
    file = forms.FileField(
        label='Select Facility Stock Register (CSV or Excel)',
        help_text='Accepts .csv, .xlsx, .xls exported from BMSICL Facility Stock Register',
        widget=forms.FileInput(attrs={'class': 'form-control', 'accept': '.csv, .xlsx, .xls'})
    )

class IssueRegisterUploadForm(forms.Form):
    file = forms.FileField(
        label='Select Sale / Issue Register PDF or Excel',
        help_text='Accepts .pdf (100+ pages supported) or .xlsx from BMSICL IssueDetailRpt',
        widget=forms.FileInput(attrs={'class': 'form-control', 'accept': '.pdf, .xlsx, .xls, .csv'})
    )

class ReceiptRegisterUploadForm(forms.Form):
    file = forms.FileField(
        label='Select Received Stock File (Excel or CSV)',
        help_text='Accepts .xlsx, .xls, .csv from BMSICL Against Online Received report',
        widget=forms.FileInput(attrs={'class': 'form-control', 'accept': '.xlsx, .xls, .csv'})
    )

class ManualTransactionForm(forms.ModelForm):
    class Meta:
        model = StockTransaction
        fields = [
            'medicine', 'transaction_type', 'invoice_no',
            'inward_date', 'coming_from', 'inward_qty',
            'outward_date', 'issued_to', 'outward_qty',
            'batch_no', 'expiry_date'
        ]
        widgets = {
            'inward_date': forms.DateInput(attrs={'type': 'date', 'class': 'form-control'}),
            'outward_date': forms.DateInput(attrs={'type': 'date', 'class': 'form-control'}),
            'expiry_date': forms.DateInput(attrs={'type': 'date', 'class': 'form-control'}),
            'medicine': forms.Select(attrs={'class': 'form-select select2'}),
            'transaction_type': forms.Select(attrs={'class': 'form-select'}),
            'invoice_no': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. PO 10282600380'}),
            'coming_from': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. BMSICL'}),
            'issued_to': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. VHSND BAR BHARARI'}),
            'batch_no': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. CHT-60709'}),
            'inward_qty': forms.NumberInput(attrs={'class': 'form-control', 'min': 0}),
            'outward_qty': forms.NumberInput(attrs={'class': 'form-control', 'min': 0}),
        }
