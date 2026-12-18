import openpyxl
import datetime
from io import BytesIO
from django.test import TestCase
from django.contrib.auth.models import User
from inventory.models import Medicine, Distribution, DistributionItem
from inventory.utils import generate_receipt_number, process_excel_import

class MedicineInventoryTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user(username='testuser', password='password123')
        self.client.force_login(self.user)
        self.med1 = Medicine.objects.create(name='Paracetamol 500mg', category='Tablet', current_stock=100)

    def test_medicine_creation(self):
        self.assertEqual(self.med1.name, 'Paracetamol 500mg')
        self.assertEqual(self.med1.current_stock, 100)

    def test_receipt_number_generation(self):
        receipt_no1 = generate_receipt_number()
        self.assertTrue(receipt_no1.startswith('REC-'))

    def test_distribution_stock_deduction_and_deletion(self):
        receipt_no = generate_receipt_number()
        dist = Distribution.objects.create(
            receipt_number=receipt_no,
            recipient_name='Community Health Center',
            organization='Health Dept',
            created_by=self.user
        )

        issue_qty = 20
        self.med1.current_stock -= issue_qty
        self.med1.save()

        DistributionItem.objects.create(
            distribution=dist,
            medicine=self.med1,
            medicine_name=self.med1.name,
            quantity=issue_qty
        )

        self.med1.refresh_from_db()
        self.assertEqual(self.med1.current_stock, 80)

        # Test Individual Deletion & Stock Restoration
        response = self.client.post(f'/distributions/{dist.pk}/delete/')
        self.assertEqual(response.status_code, 302)
        
        self.med1.refresh_from_db()
        self.assertEqual(self.med1.current_stock, 100)  # Stock restored!
        self.assertFalse(Distribution.objects.filter(pk=dist.pk).exists())

    def test_bulk_delete_by_date(self):
        today_str = datetime.date.today().strftime('%Y-%m-%d')
        dist = Distribution.objects.create(
            receipt_number='REC-BULK-001',
            recipient_name='Dr. Test',
            created_by=self.user
        )
        self.med1.current_stock -= 15
        self.med1.save()
        DistributionItem.objects.create(distribution=dist, medicine=self.med1, medicine_name=self.med1.name, quantity=15)

        response = self.client.post('/distributions/delete-by-date/', {
            'target_date': today_str,
            'restore_stock': 'yes'
        })
        self.assertEqual(response.status_code, 302)
        
        self.med1.refresh_from_db()
        self.assertEqual(self.med1.current_stock, 100)  # Stock restored!
        self.assertFalse(Distribution.objects.filter(receipt_number='REC-BULK-001').exists())
