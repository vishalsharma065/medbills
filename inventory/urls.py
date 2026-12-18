from django.urls import path
from . import views

urlpatterns = [
    # Main Dashboard & Stock Register Hub
    path('', views.stock_register_home_view, name='stock_register_home'),
    
    # Medicine 14-Column Register View (Section 1 template)
    path('medicines/<int:pk>/register/', views.medicine_register_view, name='medicine_register'),
    path('medicines/<int:pk>/register/excel/', views.export_single_register_excel_view, name='export_single_register_excel'),
    path('medicines/<int:pk>/register/pdf/', views.export_single_register_pdf_view, name='export_single_register_pdf'),
    
    # Feature B: Consolidated Medicine Register PDF (A-Z with Dedicated Index)
    path('export/consolidated-pdf/', views.export_consolidated_pdf_view, name='export_consolidated_pdf'),
    
    # Master Excel and Batch ZIP Exports
    path('export/master-excel/', views.export_master_excel_view, name='export_master_excel'),
    path('export/all-registers-zip/', views.export_all_registers_zip_view, name='export_all_registers_zip'),
    
    # Section 6: Data Validation & Audit Report
    path('stock-receipts/validate/<str:batch_token>/', views.preview_stock_receipt_view, name='preview_stock_receipt'),
    path('validation/', views.validation_report_view, name='validation_report'),
]
