from pathlib import Path

from django.conf import settings
from django.core.management.base import BaseCommand

from billing.excel_io import import_bill_from_workbook
from billing.models import Bill, CompanyProfile


class Command(BaseCommand):
    help = 'Seed the database with the reference bill from AQ_RA_2.xlsx if not already present.'

    def handle(self, *args, **options):
        CompanyProfile.get_default()
        ref_path = Path(settings.BASE_DIR) / 'AQ_RA_2.xlsx'
        if not ref_path.exists():
            self.stdout.write(self.style.WARNING(f'Reference file not found: {ref_path}'))
            return

        if Bill.objects.filter(client_name__iexact='Aquaplast', bill_number='R.A Bill No.2').exists():
            self.stdout.write(self.style.SUCCESS('Reference bill already exists.'))
            return

        with ref_path.open('rb') as f:
            bill = import_bill_from_workbook(f)
        self.stdout.write(
            self.style.SUCCESS(
                f'Imported reference bill #{bill.id}: {bill} (Grand Total: {bill.grand_total:.2f})'
            )
        )
