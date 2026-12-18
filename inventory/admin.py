from django.contrib import admin
from .models import Medicine, StockTransaction, Distribution, DistributionItem, UploadLog

@admin.register(Medicine)
class MedicineAdmin(admin.ModelAdmin):
    list_display = ('code', 'clean_name', 'current_stock', 'opening_stock', 'total_received', 'total_distributed', 'updated_at')
    list_filter = ('category',)
    search_fields = ('code', 'name', 'clean_name')

@admin.register(StockTransaction)
class StockTransactionAdmin(admin.ModelAdmin):
    list_display = ('id', 'medicine', 'transaction_type', 'inward_qty', 'outward_qty', 'balance', 'issued_to', 'coming_from', 'batch_no')
    list_filter = ('transaction_type', 'inward_date', 'outward_date')
    search_fields = ('medicine__name', 'medicine__code', 'issued_to', 'invoice_no', 'batch_no')

@admin.register(UploadLog)
class UploadLogAdmin(admin.ModelAdmin):
    list_display = ('file_name', 'file_type', 'records_added', 'status', 'uploaded_at')
    list_filter = ('file_type', 'status')

class DistributionItemInline(admin.TabularInline):
    model = DistributionItem
    extra = 0
    readonly_fields = ('medicine_name', 'quantity')

@admin.register(Distribution)
class DistributionAdmin(admin.ModelAdmin):
    list_display = ('receipt_number', 'recipient_name', 'organization', 'issued_at', 'total_items_count')
    search_fields = ('receipt_number', 'recipient_name', 'organization')
    list_filter = ('issued_at',)
    inlines = [DistributionItemInline]
