import io
import json
from decimal import Decimal
from pathlib import Path

import openpyxl
from django.conf import settings
from django.contrib.auth import get_user_model
from django.test import Client, TestCase
from django.urls import reverse

from .excel_io import (
    export_bill_to_workbook,
    export_quotation_to_workbook,
    import_bill_from_workbook,
    sync_rate_list_from_reference,
)
from .models import (
    AbstractItem,
    Bill,
    ClientInquiry,
    ClientReview,
    IndividualPayment,
    MeasurementRow,
    MeasurementSection,
    QuotationItem,
    RateListItem,
    ShowcaseProject,
    SiteQuotation,
    SteelRow,
    SteelSection,
    SupplyBill,
    SupplyBillItem,
    UserAccessProfile,
    WorkSite,
    parse_calc_nos,
)


class BillingTests(TestCase):
    def setUp(self):
        self.client = Client()
        User = get_user_model()
        self.user = User.objects.create_user(username='engineer', password='StrongPassword123!')
        self.client.force_login(self.user)
        self.ref_path = Path(settings.BASE_DIR) / 'AQ_RA_2.xlsx'

    def test_parse_calc_nos(self):
        self.assertEqual(parse_calc_nos('16x10'), Decimal('160'))
        self.assertEqual(parse_calc_nos('10X17'), Decimal('170'))
        self.assertEqual(parse_calc_nos('37*6'), Decimal('222'))
        self.assertEqual(parse_calc_nos('10+5'), Decimal('15'))
        self.assertIsNone(parse_calc_nos('invalid'))

    def test_import_reference_excel_exact_totals(self):
        with self.ref_path.open('rb') as f:
            bill = import_bill_from_workbook(f)

        self.assertEqual(bill.client_name, 'Aquaplast')
        self.assertEqual(bill.building_name, 'Building-C76')
        self.assertEqual(bill.bill_number, 'R.A Bill No.2')
        self.assertAlmostEqual(float(bill.subtotal_amount), 735716.475, places=3)
        self.assertAlmostEqual(float(bill.sgst_amount), 66214.48275, places=3)
        self.assertAlmostEqual(float(bill.cgst_amount), 66214.48275, places=3)
        self.assertAlmostEqual(float(bill.grand_total), 868145.4405, places=3)

        m_sections = list(bill.measurement_sections.all())
        self.assertEqual(len(m_sections), 3)
        self.assertAlmostEqual(float(m_sections[0].total_quantity), 1431.84821, places=4)
        self.assertAlmostEqual(float(m_sections[1].total_quantity), 133.8888, places=4)
        self.assertAlmostEqual(float(m_sections[2].total_quantity), 1549.207175, places=4)

        s_sections = list(bill.steel_sections.all())
        self.assertEqual(len(s_sections), 2)
        self.assertAlmostEqual(float(s_sections[0].total_weight), 3064.9958, places=3)
        self.assertAlmostEqual(float(s_sections[1].total_weight), 25283.4482, places=3)

    def test_export_workbook_formulas_and_structure(self):
        with self.ref_path.open('rb') as f:
            bill = import_bill_from_workbook(f)

        # Add a linked measurement abstract item to verify cross-sheet formula generation
        m_sec = bill.measurement_sections.first()
        AbstractItem.objects.create(
            bill=bill,
            serial_no='4',
            description='Linked Item',
            unit='Sq.ft',
            source_type=AbstractItem.SOURCE_MEASUREMENT,
            measurement_section=m_sec,
            round_quantity=True,
            rate=Decimal('100.00'),
            order=4,
        )

        wb = export_bill_to_workbook(bill)
        self.assertEqual(wb.sheetnames, ['ABSTRACT', 'MEASUREMENT', 'SARIYA'])

        ws_abs = wb['ABSTRACT']
        self.assertIn('MALLICK CONSTRUCTION', ws_abs['B2'].value)
        self.assertEqual(ws_abs['G10'].value, '=E10*F10')
        self.assertEqual(ws_abs['E13'].value, '=ROUND(MEASUREMENT!H15, 2)')
        self.assertEqual(ws_abs['F10'].number_format, '"₹" #,##,##0.00')
        self.assertEqual(ws_abs['G10'].number_format, '"₹" #,##,##0.00')
        self.assertEqual(ws_abs['E10'].number_format, '#,##,##0.00')

        ws_meas = wb['MEASUREMENT']
        self.assertEqual(ws_meas['A11'].value, 1)
        self.assertEqual(ws_meas['B11'].value, 'Building C 76')
        self.assertEqual(ws_meas['H12'].value, '=PRODUCT(C12:G12)')
        self.assertEqual(ws_meas['H15'].value, '=SUM(H12:H14)')
        self.assertEqual(ws_meas['H12'].number_format, '#,##,##0.00;[Red]-#,##,##0.00')

        ws_sar = wb['SARIYA']
        self.assertEqual(ws_sar['H7'].value, '=F7*G7')
        self.assertEqual(ws_sar['N7'].value, '=IF(C7=25,H7,0)*3.858')
        self.assertEqual(ws_sar['C7'].number_format, '0" mm"')
        self.assertEqual(ws_sar['N7'].number_format, '#,##,##0.00;-#,##,##0.00;"-"')

        # Verify Excel page setup: Portrait A4 for Abstract/Measurement, Landscape A4 for Sariya
        self.assertEqual(ws_abs.page_setup.orientation, ws_abs.ORIENTATION_PORTRAIT)
        self.assertEqual(int(ws_abs.page_setup.paperSize), int(ws_abs.PAPERSIZE_A4))
        self.assertEqual(ws_meas.page_setup.orientation, ws_meas.ORIENTATION_PORTRAIT)
        self.assertEqual(ws_sar.page_setup.orientation, ws_sar.ORIENTATION_LANDSCAPE)
        self.assertEqual(int(ws_sar.page_setup.paperSize), int(ws_sar.PAPERSIZE_A4))

        # Verify Letterpad (Letter) Excel export option
        wb_letter = export_bill_to_workbook(bill, paper_size='letter')
        self.assertEqual(int(wb_letter['SARIYA'].page_setup.paperSize), int(wb_letter['SARIYA'].PAPERSIZE_LETTER))
        self.assertEqual(wb_letter['SARIYA'].page_setup.orientation, wb_letter['SARIYA'].ORIENTATION_LANDSCAPE)

        # Verify Print view landscape & A4 / Letterpad rendering
        p_sariya = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=sariya&paper=a4')
        self.assertEqual(p_sariya.status_code, 200)
        self.assertContains(p_sariya, 'size: A4 landscape;')
        p_letter = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=all&paper=letter&letterpad=1')
        self.assertEqual(p_letter.status_code, 200)
        self.assertContains(p_letter, 'size: letter portrait;')
        self.assertContains(p_letter, 'size: letter landscape;')

        # Save to bytes and ensure openpyxl reloads cleanly
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        wb2 = openpyxl.load_workbook(buf)
        self.assertEqual(wb2.sheetnames, ['ABSTRACT', 'MEASUREMENT', 'SARIYA'])

    def test_views_and_inline_ajax_workflow(self):
        # Create bill via POST
        resp = self.client.post(reverse('billing:bill_create'), {
            'client_name': 'Apex Infra',
            'building_name': 'Tower A',
            'bill_number': 'R.A Bill No.1',
            'bill_date': '2026-11-25',
            'sgst_rate': '9.00',
            'cgst_rate': '9.00',
            'contractor_name': 'MALLICK CONSTRUCTION',
            'contractor_tagline': 'Engineer & Contractor',
            'contractor_address': 'Raipur',
            'contractor_phone': '8085407804',
            'contractor_email': 'test@example.com',
        })
        self.assertEqual(resp.status_code, 302)
        bill = Bill.objects.get(client_name='Apex Infra')

        # Dashboard & detail & print & export
        self.assertEqual(self.client.get(reverse('billing:dashboard')).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:bill_detail', args=[bill.id])).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:bill_print', args=[bill.id])).status_code, 200)

        # Add Measurement section + deduction row via AJAX
        self.client.post(reverse('billing:measurement_section_add', args=[bill.id]), {'title': 'Ground Slab'})
        sec = bill.measurement_sections.first()
        row = sec.rows.first()
        resp = self.client.post(
            reverse('billing:measurement_row_update', args=[row.id]),
            data=json.dumps({'length': '20', 'breadth': '10', 'nos_1': '1', 'nos_2': '1'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.json()['section_total'], '200.00')

        # Add cutout deduction
        resp = self.client.post(
            reverse('billing:measurement_row_add', args=[sec.id]),
            data=json.dumps({'particulars': 'Cutout', 'nos_1': '-1', 'nos_2': '1', 'length': '5', 'breadth': '4'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp.json()['section_total'], '180.00')

        # Send measurement section to Abstract
        self.client.post(reverse('billing:measurement_section_send_to_abstract', args=[sec.id]))
        abs_item = bill.abstract_items.first()
        self.assertEqual(abs_item.quantity, Decimal('180.00'))

        # Update rate via AJAX
        resp = self.client.post(
            reverse('billing:abstract_item_update', args=[abs_item.id]),
            data=json.dumps({'rate': '250'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp.json()['item']['amount'], '45000.00')
        self.assertEqual(resp.json()['summary']['grand_total'], '53100.00')

        # Add Steel section & bar row with calc_nos='10x4'
        self.client.post(reverse('billing:steel_section_add', args=[bill.id]), {'title': 'Footing Steel'})
        ssec = bill.steel_sections.first()
        resp = self.client.post(
            reverse('billing:steel_row_add', args=[ssec.id]),
            data=json.dumps({'description': 'Main Bar', 'diameter': '12', 'calc_nos': '10x4', 'cutting_length': '2.5'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp.json()['row']['total_cutting_length'], '100.00')
        self.assertEqual(resp.json()['section_total'], '89.00')

        # Export Excel response
        xlsx_resp = self.client.get(reverse('billing:bill_export_excel', args=[bill.id]))
        self.assertEqual(xlsx_resp.status_code, 200)
        self.assertIn('spreadsheetml', xlsx_resp['Content-Type'])

        # Duplicate bill -> dynamic next RA number in same work site & current year
        self.client.post(reverse('billing:bill_duplicate', args=[bill.id]))
        dup = Bill.objects.filter(client_name='Apex Infra').exclude(id=bill.id).get()
        self.assertEqual(dup.work_site_id, bill.work_site_id)
        self.assertIn('/RA-02', dup.bill_number)

    def test_work_site_organization_workflow(self):
        import datetime

        # Create a work site via view
        resp = self.client.post(reverse('billing:work_site_create'), {
            'name': 'Raipur Warehouse Phase 2',
            'site_code': 'RW-02',
            'client_name': 'Surya Logistics',
            'location': 'Mana Camp, Raipur',
            'status': WorkSite.STATUS_ACTIVE,
            'default_sgst_rate': '9.00',
            'default_cgst_rate': '9.00',
            'notes': 'Main civil + steel',
        })
        self.assertEqual(resp.status_code, 302)
        site = WorkSite.objects.get(site_code='RW-02')
        self.assertEqual(site.suggest_next_bill_number(datetime.date(2026, 11, 25)), 'RW-02/2026/RA-01')

        # Dynamic next-bill-number API
        api_resp = self.client.get(reverse('billing:next_bill_number_api'), {'site': site.id, 'date': '2026-11-25'})
        self.assertEqual(api_resp.status_code, 200)
        self.assertEqual(api_resp.json()['bill_number'], 'RW-02/2026/RA-01')

        # Create bill with blank bill_number -> auto-generates 'RW-02/2026/RA-01'
        self.client.post(reverse('billing:site_bill_create', args=[site.id]), {
            'work_site': site.id,
            'client_name': site.client_name,
            'building_name': site.name,
            'bill_number': '',
            'bill_date': '2026-11-25',
            'sgst_rate': '9.00',
            'cgst_rate': '9.00',
            'contractor_name': 'MALLICK CONSTRUCTION',
            'contractor_tagline': 'Engineer & Contractor',
            'contractor_address': 'Raipur',
            'contractor_phone': '8085407804',
            'contractor_email': 'test@example.com',
        })
        self.assertEqual(site.bills.count(), 1)
        b1 = site.bills.first()
        self.assertEqual(b1.bill_number, 'RW-02/2026/RA-01')
        self.assertEqual(site.suggest_next_bill_number(datetime.date(2026, 11, 25)), 'RW-02/2026/RA-02')
        # Year rollover resets sequence cleanly
        self.assertEqual(site.suggest_next_bill_number(datetime.date(2027, 1, 10)), 'RW-02/2027/RA-01')

        # User can freely edit the bill number to a custom string
        self.client.post(reverse('billing:bill_edit', args=[b1.id]), {
            'work_site': site.id,
            'client_name': site.client_name,
            'building_name': site.name,
            'bill_number': 'CUSTOM-RA-01-SPECIAL',
            'bill_date': '2026-11-25',
            'sgst_rate': '9.00',
            'cgst_rate': '9.00',
            'contractor_name': 'MALLICK CONSTRUCTION',
            'contractor_tagline': 'Engineer & Contractor',
            'contractor_address': 'Raipur',
            'contractor_phone': '8085407804',
            'contractor_email': 'test@example.com',
        })
        b1.refresh_from_db()
        self.assertEqual(b1.bill_number, 'CUSTOM-RA-01-SPECIAL')

        # Check Work Site pages render cleanly
        self.assertEqual(self.client.get(reverse('billing:dashboard')).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:all_bills')).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:work_site_detail', args=[site.id])).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:work_site_edit', args=[site.id])).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:site_bill_create', args=[site.id])).status_code, 200)

        # Delete work site preserves bills as unassigned
        self.client.post(reverse('billing:work_site_delete', args=[site.id]))
        self.assertFalse(WorkSite.objects.filter(id=site.id).exists())
        self.assertTrue(Bill.objects.filter(client_name='Surya Logistics', work_site__isnull=True).exists())

    def test_optional_one_percent_tds_in_abstract_total(self):
        bill = Bill.objects.create(
            client_name='TDS Client',
            building_name='Block B',
            sgst_rate=Decimal('9.00'),
            cgst_rate=Decimal('9.00'),
        )
        AbstractItem.objects.create(
            bill=bill,
            serial_no='1',
            description='Slab Work',
            unit='Sq.ft',
            manual_quantity=Decimal('100.00'),
            rate=Decimal('1000.00'),
            order=1,
        )

        # Disabled by default
        self.assertFalse(bill.apply_tds)
        self.assertEqual(bill.subtotal_amount, Decimal('100000.00'))
        self.assertEqual(bill.grand_total, Decimal('118000.00'))
        self.assertEqual(bill.tds_amount, Decimal('0.00'))
        self.assertEqual(bill.net_payable, Decimal('118000.00'))

        # Print & Excel omit TDS when off
        print_off = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=abstract')
        self.assertNotContains(print_off, 'Less: TDS 1%')
        wb_off = export_bill_to_workbook(bill)
        abs_off_labels = [wb_off['ABSTRACT'].cell(r, 5).value for r in range(1, wb_off['ABSTRACT'].max_row + 1)]
        self.assertNotIn('Less: TDS 1%', abs_off_labels)

        # Toggle ON via AJAX
        resp = self.client.post(
            reverse('billing:bill_toggle_tds', args=[bill.id]),
            data=json.dumps({'apply_tds': True}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp.status_code, 200)
        summary = resp.json()['summary']
        self.assertTrue(summary['apply_tds'])
        self.assertEqual(summary['grand_total'], '118000.00')
        self.assertEqual(summary['tds_amount'], '1000.00')
        self.assertEqual(summary['net_payable'], '117000.00')

        bill.refresh_from_db()
        self.assertTrue(bill.apply_tds)
        self.assertEqual(bill.tds_amount, Decimal('1000.00'))
        self.assertEqual(bill.net_payable, Decimal('117000.00'))

        # Detail & Print views show TDS & Net Payable
        detail_resp = self.client.get(reverse('billing:bill_detail', args=[bill.id]))
        self.assertContains(detail_resp, 'Less: TDS 1%')
        self.assertContains(detail_resp, '1,17,000.00')

        print_on = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=abstract')
        self.assertContains(print_on, 'Less: TDS 1%')
        self.assertContains(print_on, 'Net Payable')
        self.assertContains(print_on, '1,17,000.00')

        # Excel export includes TDS & Net Payable formulas referencing Subtotal & Grand Total
        wb_on = export_bill_to_workbook(bill)
        ws_abs = wb_on['ABSTRACT']
        rows_by_label = {
            str(ws_abs.cell(r, 5).value or '').strip(): r
            for r in range(1, ws_abs.max_row + 1)
        }
        self.assertIn('Total', rows_by_label)
        self.assertIn('Grand Total', rows_by_label)
        self.assertIn('Less: TDS 1%', rows_by_label)
        self.assertIn('Net Payable', rows_by_label)
        total_r = rows_by_label['Total']
        grand_r = rows_by_label['Grand Total']
        tds_r = rows_by_label['Less: TDS 1%']
        net_r = rows_by_label['Net Payable']
        self.assertEqual(ws_abs.cell(tds_r, 7).value, f'=G{total_r}*1%')
        self.assertEqual(ws_abs.cell(net_r, 7).value, f'=G{grand_r}-G{tds_r}')

        # Duplicate preserves apply_tds
        self.client.post(reverse('billing:bill_duplicate', args=[bill.id]))
        dup = Bill.objects.filter(client_name='TDS Client').exclude(id=bill.id).get()
        self.assertTrue(dup.apply_tds)

        # Toggle OFF via AJAX
        resp_off = self.client.post(
            reverse('billing:bill_toggle_tds', args=[bill.id]),
            data=json.dumps({'apply_tds': False}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp_off.status_code, 200)
        self.assertFalse(resp_off.json()['summary']['apply_tds'])
        self.assertEqual(resp_off.json()['summary']['net_payable'], '118000.00')


class AuthenticationSecurityTests(TestCase):
    def setUp(self):
        self.client = Client()

    def test_first_time_setup_and_lockdown(self):
        # When zero users exist, /accounts/login/ redirects to /accounts/setup/
        resp = self.client.get(reverse('login'))
        self.assertRedirects(resp, reverse('first_time_setup'))

        # Creating the first admin account succeeds and logs in
        resp = self.client.post(reverse('first_time_setup'), {
            'username': 'parikshit',
            'password': 'MallickSecurePassword#2026',
            'password_confirmation': 'MallickSecurePassword#2026',
        })
        # Django 6 UserCreationForm uses password1/password2; verify with standard field names
        User = get_user_model()
        if User.objects.count() == 0:
            resp = self.client.post(reverse('first_time_setup'), {
                'username': 'parikshit',
                'password1': 'MallickSecurePassword#2026',
                'password2': 'MallickSecurePassword#2026',
            })
        self.assertEqual(User.objects.count(), 1)
        admin_user = User.objects.get(username='parikshit')
        self.assertTrue(admin_user.is_staff)
        self.assertTrue(admin_user.is_superuser)
        self.assertRedirects(resp, reverse('billing:dashboard'))

        # Setup page permanently locks itself once any user exists
        self.client.logout()
        resp = self.client.get(reverse('first_time_setup'))
        self.assertRedirects(resp, reverse('login'))
        resp = self.client.post(reverse('first_time_setup'), {
            'username': 'attacker',
            'password1': 'MallickSecurePassword#2026',
            'password2': 'MallickSecurePassword#2026',
        })
        self.assertRedirects(resp, reverse('login'))
        self.assertFalse(User.objects.filter(username='attacker').exists())

    def test_all_billing_routes_require_login(self):
        User = get_user_model()
        User.objects.create_user(username='staff1', password='MallickSecurePassword#2026', is_staff=True)
        site = WorkSite.objects.create(client_name='Test Co', name='Site A')
        bill = Bill.objects.create(work_site=site, client_name='Test Co', building_name='Site A')

        protected_get_urls = [
            reverse('billing:dashboard'),
            reverse('billing:all_bills'),
            reverse('billing:company_settings'),
            reverse('billing:user_list'),
            reverse('billing:work_site_create'),
            reverse('billing:work_site_detail', args=[site.id]),
            reverse('billing:work_site_edit', args=[site.id]),
            reverse('billing:site_bill_create', args=[site.id]),
            reverse('billing:bill_create'),
            reverse('billing:bill_detail', args=[bill.id]),
            reverse('billing:bill_edit', args=[bill.id]),
            reverse('billing:bill_export_excel', args=[bill.id]),
            reverse('billing:bill_print', args=[bill.id]),
        ]
        for url in protected_get_urls:
            resp = self.client.get(url)
            self.assertEqual(resp.status_code, 302, f'{url} did not redirect unauthenticated user')
            self.assertIn('/accounts/login/', resp['Location'])

        # AJAX calls return 401 JSON when unauthenticated
        ajax_resp = self.client.post(
            reverse('billing:abstract_item_add', args=[bill.id]),
            data='{}',
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(ajax_resp.status_code, 401)

    def test_login_logout_and_staff_user_management(self):
        User = get_user_model()
        User.objects.create_user(username='admin1', password='MallickSecurePassword#2026', is_staff=True)

        # Bad password fails
        bad = self.client.post(reverse('login'), {'username': 'admin1', 'password': 'wrong'})
        self.assertEqual(bad.status_code, 200)
        self.assertFalse(bad.wsgi_request.user.is_authenticated)

        # Valid login works
        ok = self.client.post(reverse('login'), {'username': 'admin1', 'password': 'MallickSecurePassword#2026'})
        self.assertRedirects(ok, reverse('billing:dashboard'))

        # Admin can create a non-staff billing user
        resp = self.client.post(reverse('billing:user_list'), {
            'username': 'site_clerk',
            'password1': 'ClerkSecurePass#2026',
            'password2': 'ClerkSecurePass#2026',
        })
        self.assertRedirects(resp, reverse('billing:user_list'))
        clerk = User.objects.get(username='site_clerk')
        self.assertFalse(clerk.is_staff)

        # Toggle active off
        self.client.post(reverse('billing:user_toggle_active', args=[clerk.id]))
        clerk.refresh_from_db()
        self.assertFalse(clerk.is_active)

        # Non-staff user gets 403 on user management
        clerk.is_active = True
        clerk.save()
        self.client.force_login(clerk)
        self.assertEqual(self.client.get(reverse('billing:user_list')).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:dashboard')).status_code, 200)

        # Logout via POST clears session
        out = self.client.post(reverse('logout'))
        self.assertRedirects(out, reverse('login'))
        self.assertEqual(self.client.get(reverse('billing:dashboard')).status_code, 302)


class PublicClientWebsiteTests(TestCase):
    def setUp(self):
        self.client = Client()

    def test_public_landing_page_and_inquiry_flow(self):
        # Unauthenticated visitor can open the landing page
        resp = self.client.get(reverse('billing:public_home'))
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, 'MALLICK CONSTRUCTION')
        self.assertContains(resp, 'Request a Free Site Quote')
        self.assertContains(resp, 'Building C-76 Commercial RCC')
        self.assertContains(resp, 'Rajesh Agrawal')

        # Visitor submits a quote inquiry via AJAX
        inq_resp = self.client.post(
            reverse('billing:public_inquiry_submit'),
            {
                'name': 'Amit Sharma',
                'company_name': 'Shree Infra',
                'phone': '9826012345',
                'email': 'amit@shreeinfra.in',
                'project_type': 'Industrial Shed / Warehouse',
                'location': 'Urla, Raipur',
                'estimated_area': '15,000 Sq.ft',
                'message': 'Need RCC columns and industrial flooring quote.',
            },
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(inq_resp.status_code, 200)
        self.assertTrue(inq_resp.json()['ok'])
        inquiry = ClientInquiry.objects.get(name='Amit Sharma')
        self.assertEqual(inquiry.status, ClientInquiry.STATUS_NEW)

        # Public site manager requires login
        mgr_url = reverse('billing:public_site_manager')
        self.assertEqual(self.client.get(mgr_url).status_code, 302)

        # Admin can view inquiry, update status, and add a featured project & review
        User = get_user_model()
        admin = User.objects.create_user(username='site_admin', password='MallickSecurePassword#2026', is_staff=True)
        self.client.force_login(admin)

        mgr_resp = self.client.get(mgr_url)
        self.assertEqual(mgr_resp.status_code, 200)
        self.assertContains(mgr_resp, 'Amit Sharma')

        self.client.post(
            reverse('billing:inquiry_update_status', args=[inquiry.id]),
            {'status': ClientInquiry.STATUS_CONTACTED},
        )
        inquiry.refresh_from_db()
        self.assertEqual(inquiry.status, ClientInquiry.STATUS_CONTACTED)

        self.client.post(
            reverse('billing:showcase_project_add'),
            {
                'title': 'Naya Raipur Office Annex',
                'client_name': 'CG Builders',
                'location': 'Naya Raipur',
                'category': ShowcaseProject.CATEGORY_COMMERCIAL,
                'completion_year': '2026',
                'area_or_scope': '18,000 Sq.ft RCC',
                'summary': 'Turnkey RCC frame and exterior finishing.',
                'image_filename': 'billing/images/project-commercial.jpg',
                'is_featured': 'on',
                'display_order': '4',
            },
        )
        self.client.post(
            reverse('billing:client_review_add'),
            {
                'client_name': 'Neha Tiwari',
                'company_or_role': 'Director, CG Builders',
                'project_name': 'Naya Raipur Office Annex',
                'rating': '5',
                'quote': 'Very clean RCC finish and timely execution.',
                'is_published': 'on',
                'display_order': '4',
            },
        )

        # New project & review appear on public landing page
        self.client.logout()
        resp2 = self.client.get(reverse('billing:public_home'))
        self.assertContains(resp2, 'Naya Raipur Office Annex')
        self.assertContains(resp2, 'Neha Tiwari')

    def test_database_url_missing_name_fallback(self):
        import os
        from unittest.mock import patch

        from mallick_billing.settings import _build_database_config

        with patch.dict(os.environ, {'DATABASE_URL': 'postgresql://u:p@db.example.com:5432?sslmode=require'}, clear=False):
            cfg = _build_database_config()
            self.assertEqual(cfg['ENGINE'], 'django.db.backends.postgresql')
            self.assertEqual(cfg['NAME'], 'postgres')

        with patch.dict(
            os.environ,
            {
                'DATABASE_URL': "psql 'postgresql://u:p@db.example.com:5432/'",
                'PGDATABASE': 'neondb',
            },
            clear=False,
        ):
            cfg = _build_database_config()
            self.assertEqual(cfg['NAME'], 'neondb')

    def test_ensure_vercel_migrations_noop_when_up_to_date(self):
        from unittest.mock import patch

        from mallick_billing.wsgi import _ensure_vercel_migrations

        with patch('django.core.management.call_command') as mock_call:
            _ensure_vercel_migrations()
            mock_call.assert_not_called()


class SiteQuotationTests(TestCase):
    def setUp(self):
        self.client = Client()
        User = get_user_model()
        self.user = User.objects.create_user(username='estimator', password='StrongPassword123!')
        self.client.force_login(self.user)

    def test_rate_list_seeded_and_sync_from_xlsm(self):
        # Migration seeds all 12 items from RATE_LIST_2026.xlsm
        self.assertEqual(RateListItem.objects.count(), 12)
        pcc = RateListItem.objects.get(description__icontains='PCC Work')
        self.assertEqual(pcc.unit, 'CUM')
        self.assertEqual(pcc.rate, Decimal('2800.00'))

        ref_xlsm = Path(settings.BASE_DIR) / 'RATE_LIST_2026.xlsm'
        if ref_xlsm.exists():
            pcc.rate = Decimal('100.00')
            pcc.save()
            synced = sync_rate_list_from_reference(ref_xlsm)
            self.assertEqual(synced, 12)
            pcc.refresh_from_db()
            self.assertEqual(pcc.rate, Decimal('2800.00'))
            rcc = RateListItem.objects.get(description__icontains='RCC Work')
            self.assertEqual(rcc.rate, Decimal('3300.00'))
            unskilled = RateListItem.objects.get(description__icontains='Unskilled Labour')
            self.assertEqual(unskilled.rate, Decimal('600.00'))
            self.assertFalse(unskilled.supports_height_escalation)

    def test_site_quotation_workflow_height_escalation_export_and_convert_to_bill(self):
        import datetime

        site = WorkSite.objects.create(
            name='Raipur Logistics Hub',
            site_code='RLH-01',
            client_name='Bharat Cement',
            location='Urla, Raipur',
            default_sgst_rate=Decimal('9.00'),
            default_cgst_rate=Decimal('9.00'),
        )

        # Next quotation number API
        api_resp = self.client.get(reverse('billing:next_quotation_number_api'), {'site': site.id, 'date': '2026-11-28'})
        self.assertEqual(api_resp.status_code, 200)
        self.assertEqual(api_resp.json()['quotation_number'], 'RLH-01/2026/QTN-01')

        # Create quotation form omits client info, work site, and valid_until
        qtn_form_page = self.client.get(reverse('billing:quotation_create'))
        self.assertNotContains(qtn_form_page, 'id_client_name')
        self.assertNotContains(qtn_form_page, 'id_work_site')
        self.assertNotContains(qtn_form_page, 'id_valid_until')

        # Create quotation with pre-loaded 2026 rate list (per-unit rates, no quantities/totals)
        resp = self.client.post(reverse('billing:site_quotation_create', args=[site.id]), {
            'quotation_number': '',
            'quotation_date': '2026-11-28',
            'subject': 'Quotation for Warehouse RCC & Brick Work',
            'status': SiteQuotation.STATUS_DRAFT,
            'contractor_name': 'MALLICK CONSTRUCTION',
            'contractor_tagline': 'Engineer & Contractor',
            'contractor_address': 'MANA CAMP, RAIPUR, CHHATTISGARH',
            'contractor_phone': '7797775199, 8085407804',
            'contractor_email': 'parikshitmallickxxx@gmail.com',
            'contractor_gstin': '22FRBPM1596N1ZE',
            'terms_and_conditions': 'Note: ± 3.00 mtrs. Extra in every ± 3.00 mtrs. 10% will be added.',
            'load_rate_list': 'on',
        })
        self.assertEqual(resp.status_code, 302)
        qtn = SiteQuotation.objects.get(work_site=site)
        self.assertIsNone(qtn.valid_until)
        self.assertEqual(qtn.quotation_number, 'RLH-01/2026/QTN-01')
        self.assertEqual(qtn.quotation_mode, SiteQuotation.MODE_RATE_LIST)
        self.assertEqual(qtn.items.count(), 12)
        self.assertEqual(site.suggest_next_quotation_number(datetime.date(2026, 11, 28)), 'RLH-01/2026/QTN-02')

        # Inline AJAX update: set ±6.00m (+10%) on PCC Work (base rate 2800 -> 3080 per CUM)
        pcc_item = qtn.items.get(description__icontains='PCC Work')
        upd = self.client.post(
            reverse('billing:quotation_item_update', args=[pcc_item.id]),
            data=json.dumps({
                'base_rate': '2800',
                'extra_height_slabs': '1',
                'rate': '2800',
            }),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(upd.status_code, 200)
        payload = upd.json()
        self.assertEqual(payload['item']['rate'], '3080.00')

        # Bulk apply height (±9.00m => +20%) skips labour items
        self.client.post(reverse('billing:quotation_apply_height', args=[qtn.id]), {'extra_height_slabs': '2'})
        pcc_item.refresh_from_db()
        labour_item = qtn.items.get(description__icontains='Unskilled Labour')
        self.assertEqual(pcc_item.rate, Decimal('3360.00'))
        self.assertEqual(labour_item.extra_height_slabs, 0)
        self.assertEqual(labour_item.rate, Decimal('600.00'))

        # Detail & Print views show per-unit rates without quantity/total amount columns
        detail_resp = self.client.get(reverse('billing:quotation_detail', args=[qtn.id]))
        self.assertEqual(detail_resp.status_code, 200)
        self.assertNotContains(detail_resp, 'Estimated Grand Total')
        self.assertNotContains(detail_resp, 'Est. Qty')

        print_resp = self.client.get(reverse('billing:quotation_print', args=[qtn.id]) + '?paper=a4&letterpad=0')
        self.assertEqual(print_resp.status_code, 200)
        self.assertContains(print_resp, 'RLH-01/2026/QTN-01')
        self.assertContains(print_resp, '22FRBPM1596N1ZE')
        self.assertContains(print_resp, 'Rate / Unit')
        self.assertNotContains(print_resp, 'Estimated Grand Total')
        self.assertNotContains(print_resp, 'Valid Till:')

        xlsx_resp = self.client.get(reverse('billing:quotation_export_excel', args=[qtn.id]))
        self.assertEqual(xlsx_resp.status_code, 200)
        wb = export_quotation_to_workbook(qtn)
        ws = wb['QUOTATION']
        self.assertEqual(ws['E8'].value, 'Rate / Unit (₹)')
        self.assertEqual(ws['E9'].value, 3360.0)

        # Convert Quotation -> R.A. Bill
        conv_resp = self.client.post(reverse('billing:quotation_create_bill', args=[qtn.id]))
        self.assertEqual(conv_resp.status_code, 302)
        qtn.refresh_from_db()
        self.assertIsNotNone(qtn.converted_bill)
        self.assertEqual(qtn.status, SiteQuotation.STATUS_APPROVED)
        self.assertEqual(qtn.converted_bill.abstract_items.count(), 12)
        self.assertEqual(qtn.converted_bill.work_site_id, site.id)

        # Duplicate quotation
        dup_resp = self.client.post(reverse('billing:quotation_duplicate', args=[qtn.id]))
        self.assertEqual(dup_resp.status_code, 302)
        self.assertEqual(site.quotations.count(), 2)

        # Authentication check on quotation & rate list endpoints
        self.client.logout()
        self.assertEqual(self.client.get(reverse('billing:quotation_list')).status_code, 302)
        self.assertEqual(self.client.get(reverse('billing:rate_list_manager')).status_code, 302)

    def test_measurement_nos_quantity_without_dimensions(self):
        import datetime

        bill = Bill.objects.create(
            client_name='Test Client',
            building_name='Block A',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 11, 28),
        )
        sec = MeasurementSection.objects.create(bill=bill, serial_no=1, title='Points', order=1)

        # Model property: no length/breadth/height -> Nos1 * Nos2
        row_both = MeasurementRow.objects.create(section=sec, particulars='Doors', nos_1=Decimal('4'), nos_2=Decimal('3'))
        self.assertEqual(row_both.quantity, Decimal('12'))

        # Deduction without dimensions
        row_ded = MeasurementRow.objects.create(section=sec, particulars='Less Door', nos_1=Decimal('-1'), nos_2=Decimal('2'))
        self.assertEqual(row_ded.quantity, Decimal('-2'))

        # Only nos_1 set, nos_2 None
        row_single = MeasurementRow.objects.create(section=sec, particulars='Window', nos_1=Decimal('5'), nos_2=None)
        self.assertEqual(row_single.quantity, Decimal('5'))

        # All fields None -> 0
        row_empty = MeasurementRow.objects.create(section=sec, particulars='Empty', nos_1=None, nos_2=None)
        self.assertEqual(row_empty.quantity, Decimal('0'))

        self.assertEqual(sec.total_quantity, Decimal('15'))

        # AJAX add & update without length/breadth/height
        add_resp = self.client.post(
            reverse('billing:measurement_row_add', args=[sec.id]),
            data=json.dumps({'particulars': 'Fan Points', 'nos_1': '6', 'nos_2': '2'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(add_resp.status_code, 200)
        add_data = add_resp.json()
        self.assertEqual(add_data['row']['quantity'], '12.00')
        self.assertEqual(add_data['row']['particulars'], 'Fan Points')
        self.assertEqual(add_data['row']['nos_1'], '6')
        self.assertEqual(add_data['row']['nos_2'], '2')
        self.assertTrue(add_data['row']['update_url'].endswith('/update/'))
        self.assertTrue(add_data['row']['delete_url'].endswith('/delete/'))
        self.assertEqual(add_data['section_total'], '27.00')

        added_id = add_resp.json()['row']['id']
        upd_resp = self.client.post(
            reverse('billing:measurement_row_update', args=[added_id]),
            data=json.dumps({'nos_1': '8', 'nos_2': '3', 'length': '', 'breadth': '', 'height': ''}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(upd_resp.status_code, 200)
        self.assertEqual(upd_resp.json()['row']['quantity'], '24.00')
        self.assertEqual(upd_resp.json()['section_total'], '39.00')

        # Excel export writes PRODUCT formula for Nos-only row too, under its section heading
        wb = export_bill_to_workbook(bill)
        ws_meas = wb['MEASUREMENT']
        self.assertEqual(ws_meas['A11'].value, 1)
        self.assertEqual(ws_meas['B11'].value, 'Points')
        self.assertEqual(ws_meas['H12'].value, '=PRODUCT(C12:G12)')

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        reimported = import_bill_from_workbook(buf)
        reimported_rows = list(reimported.measurement_sections.first().rows.all())
        self.assertEqual(reimported_rows[0].quantity, Decimal('12'))

        # Measurement print preview renders each section's header name
        MeasurementSection.objects.create(bill=bill, serial_no=2, title='First Floor Slab', order=2)
        print_resp = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=measurement&paper=a4')
        self.assertEqual(print_resp.status_code, 200)
        self.assertContains(print_resp, '<td colspan="8">Points</td>', html=True)
        self.assertContains(print_resp, '<td colspan="8">First Floor Slab</td>', html=True)

    def test_measurement_section_copy_and_paste(self):
        import datetime

        bill1 = Bill.objects.create(
            client_name='Client A',
            building_name='Tower 1',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 11, 28),
        )
        bill2 = Bill.objects.create(
            client_name='Client B',
            building_name='Tower 2',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 11, 28),
        )
        sec = MeasurementSection.objects.create(bill=bill1, serial_no=1, title='Ground Slab', order=1)
        MeasurementRow.objects.create(
            section=sec,
            serial_no='1',
            particulars='Main Slab',
            nos_1=Decimal('1'),
            nos_2=Decimal('1'),
            length=Decimal('20'),
            breadth=Decimal('10'),
            remark='Base',
            order=1,
        )
        MeasurementRow.objects.create(
            section=sec,
            serial_no='2',
            particulars='Cutout',
            nos_1=Decimal('-1'),
            nos_2=Decimal('1'),
            length=Decimal('5'),
            breadth=Decimal('4'),
            order=2,
        )

        # Paste before copy shows warning and creates nothing
        empty_paste = self.client.post(reverse('billing:measurement_section_paste', args=[bill1.id]))
        self.assertEqual(empty_paste.status_code, 302)
        self.assertEqual(bill1.measurement_sections.count(), 1)

        # Copy section
        copy_resp = self.client.post(reverse('billing:measurement_section_copy', args=[sec.id]))
        self.assertEqual(copy_resp.status_code, 302)
        self.assertEqual(copy_resp.url, f"{reverse('billing:bill_detail', args=[bill1.id])}?tab=measurement")

        # Paste button appears on Measurement tab
        tab_resp = self.client.get(reverse('billing:bill_detail', args=[bill1.id]) + '?tab=measurement')
        self.assertContains(tab_resp, 'Paste Section (Ground Slab)')

        # Paste into same bill -> appends (Copy) and duplicates all rows
        paste_same = self.client.post(reverse('billing:measurement_section_paste', args=[bill1.id]))
        self.assertEqual(paste_same.status_code, 302)
        self.assertEqual(bill1.measurement_sections.count(), 2)
        pasted_same = bill1.measurement_sections.order_by('id').last()
        self.assertEqual(pasted_same.title, 'Ground Slab (Copy)')
        self.assertEqual(pasted_same.serial_no, 2)
        self.assertEqual(pasted_same.rows.count(), 2)
        self.assertEqual(pasted_same.total_quantity, Decimal('180'))

        # Paste into another bill -> keeps original title and duplicates all rows
        paste_other = self.client.post(reverse('billing:measurement_section_paste', args=[bill2.id]))
        self.assertEqual(paste_other.status_code, 302)
        self.assertEqual(bill2.measurement_sections.count(), 1)
        pasted_other = bill2.measurement_sections.first()
        self.assertEqual(pasted_other.title, 'Ground Slab')
        self.assertEqual(pasted_other.total_quantity, Decimal('180'))

    def test_steel_section_copy_and_paste(self):
        import datetime

        bill1 = Bill.objects.create(
            client_name='Client A',
            building_name='Tower 1',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 11, 28),
        )
        bill2 = Bill.objects.create(
            client_name='Client B',
            building_name='Tower 2',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 11, 28),
        )
        sec = SteelSection.objects.create(bill=bill1, serial_no=1, title='Slab Steel 1', order=1)
        SteelRow.objects.create(
            section=sec,
            serial_no='',
            description='Footing Zone',
            is_header=True,
            order=1,
        )
        SteelRow.objects.create(
            section=sec,
            serial_no='1',
            description='Main Bar',
            diameter=10,
            calc_nos='2x5',
            shape='L',
            no_of_bars=Decimal('10'),
            cutting_length=Decimal('5'),
            order=2,
        )
        expected_weight = sec.total_weight
        self.assertEqual(expected_weight, Decimal('31.00'))

        # Paste before copy creates nothing
        empty_paste = self.client.post(reverse('billing:steel_section_paste', args=[bill1.id]))
        self.assertEqual(empty_paste.status_code, 302)
        self.assertEqual(bill1.steel_sections.count(), 1)

        # Copy section
        copy_resp = self.client.post(reverse('billing:steel_section_copy', args=[sec.id]))
        self.assertEqual(copy_resp.status_code, 302)
        self.assertEqual(copy_resp.url, f"{reverse('billing:bill_detail', args=[bill1.id])}?tab=sariya")

        # Copy Section and Paste Section buttons appear on Sariya tab
        tab_resp = self.client.get(reverse('billing:bill_detail', args=[bill1.id]) + '?tab=sariya')
        self.assertContains(tab_resp, 'Copy Section')
        self.assertContains(tab_resp, 'Paste Section (Slab Steel 1)')

        # Paste into same bill -> appends (Copy), increments serial_no, duplicates all rows
        paste_same = self.client.post(reverse('billing:steel_section_paste', args=[bill1.id]))
        self.assertEqual(paste_same.status_code, 302)
        self.assertEqual(paste_same.url, f"{reverse('billing:bill_detail', args=[bill1.id])}?tab=sariya")
        self.assertEqual(bill1.steel_sections.count(), 2)
        pasted_same = bill1.steel_sections.order_by('id').last()
        self.assertEqual(pasted_same.title, 'Slab Steel 1 (Copy)')
        self.assertEqual(pasted_same.serial_no, 2)
        self.assertEqual(pasted_same.rows.count(), 2)
        pasted_header, pasted_item = list(pasted_same.rows.order_by('order', 'id'))
        self.assertTrue(pasted_header.is_header)
        self.assertEqual(pasted_header.description, 'Footing Zone')
        self.assertFalse(pasted_item.is_header)
        self.assertEqual(pasted_item.calc_nos, '2x5')
        self.assertEqual(pasted_item.shape, 'L')
        self.assertEqual(pasted_item.diameter, 10)
        self.assertEqual(pasted_item.no_of_bars, Decimal('10'))
        self.assertEqual(pasted_item.cutting_length, Decimal('5'))
        self.assertEqual(pasted_same.total_weight, expected_weight)

        # Paste again into same bill -> appends (Copy 2)
        self.client.post(reverse('billing:steel_section_paste', args=[bill1.id]))
        self.assertEqual(bill1.steel_sections.count(), 3)
        self.assertEqual(bill1.steel_sections.order_by('id').last().title, 'Slab Steel 1 (Copy 2)')

        # Paste into another bill -> keeps original title and duplicates all rows
        paste_other = self.client.post(reverse('billing:steel_section_paste', args=[bill2.id]))
        self.assertEqual(paste_other.status_code, 302)
        self.assertEqual(bill2.steel_sections.count(), 1)
        pasted_other = bill2.steel_sections.first()
        self.assertEqual(pasted_other.title, 'Slab Steel 1')
        self.assertEqual(pasted_other.total_weight, expected_weight)

    def test_section_delete_auto_renumbers_measurement_and_sariya(self):
        import datetime

        bill = Bill.objects.create(
            client_name='Renumber Client',
            building_name='Tower R',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 12, 1),
        )
        m1 = MeasurementSection.objects.create(bill=bill, serial_no=1, title='Excavation', order=1)
        m2 = MeasurementSection.objects.create(bill=bill, serial_no=2, title='PCC', order=2)
        m3 = MeasurementSection.objects.create(bill=bill, serial_no=3, title='RCC', order=3)

        s1 = SteelSection.objects.create(bill=bill, serial_no=1, title='Footing Steel', order=1)
        s2 = SteelSection.objects.create(bill=bill, serial_no=2, title='Column Steel', order=2)
        s3 = SteelSection.objects.create(bill=bill, serial_no=3, title='Slab Steel', order=3)

        # Delete first measurement section -> remaining m2, m3 become 1, 2
        del_m1 = self.client.post(reverse('billing:measurement_section_delete', args=[m1.id]))
        self.assertEqual(del_m1.status_code, 302)
        m2.refresh_from_db()
        m3.refresh_from_db()
        self.assertEqual((m2.serial_no, m2.order), (1, 1))
        self.assertEqual((m3.serial_no, m3.order), (2, 2))

        meas_tab = self.client.get(reverse('billing:bill_detail', args=[bill.id]) + '?tab=measurement')
        self.assertContains(meas_tab, '<span class="pill">Section 1</span>', html=True)
        self.assertContains(meas_tab, '<span class="pill">Section 2</span>', html=True)
        self.assertNotContains(meas_tab, '<span class="pill">Section 3</span>', html=True)

        meas_print = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=measurement')
        self.assertContains(meas_print, '<td class="center">1</td>', html=True)
        self.assertContains(meas_print, '<td class="center">2</td>', html=True)
        self.assertNotContains(meas_print, '<td class="center">3</td>', html=True)

        # Adding a new measurement section after delete continues at 3
        self.client.post(reverse('billing:measurement_section_add', args=[bill.id]), {'title': 'Brickwork'})
        m4 = bill.measurement_sections.get(title='Brickwork')
        self.assertEqual((m4.serial_no, m4.order), (3, 3))

        # Delete first steel section -> remaining s2, s3 become 1, 2
        del_s1 = self.client.post(reverse('billing:steel_section_delete', args=[s1.id]))
        self.assertEqual(del_s1.status_code, 302)
        s2.refresh_from_db()
        s3.refresh_from_db()
        self.assertEqual((s2.serial_no, s2.order), (1, 1))
        self.assertEqual((s3.serial_no, s3.order), (2, 2))

        sariya_tab = self.client.get(reverse('billing:bill_detail', args=[bill.id]) + '?tab=sariya')
        self.assertContains(sariya_tab, '<span class="pill pill-steel">Section 1</span>', html=True)
        self.assertContains(sariya_tab, '<span class="pill pill-steel">Section 2</span>', html=True)
        self.assertNotContains(sariya_tab, '<span class="pill pill-steel">Section 3</span>', html=True)

        sariya_print = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=sariya')
        self.assertContains(sariya_print, '<td class="center">1</td>', html=True)
        self.assertContains(sariya_print, '<td class="center">2</td>', html=True)
        self.assertNotContains(sariya_print, '<td class="center">3</td>', html=True)

        # Adding a new steel section after delete continues at 3
        self.client.post(reverse('billing:steel_section_add', args=[bill.id]), {'title': 'Beam Steel'})
        s4 = bill.steel_sections.get(title='Beam Steel')
        self.assertEqual((s4.serial_no, s4.order), (3, 3))

        # Legacy gapped section serials also auto-heal on print/detail
        SteelSection.objects.filter(id=s2.id).update(serial_no=4, order=4)
        SteelSection.objects.filter(id=s3.id).update(serial_no=9, order=9)
        self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=sariya')
        self.assertEqual(
            list(bill.steel_sections.values_list('title', 'serial_no')),
            [('Beam Steel', 1), ('Column Steel', 2), ('Slab Steel', 3)],
        )

    def test_admin_navbar_dropdowns_render(self):
        resp = self.client.get(reverse('billing:dashboard'))
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, 'nav-dropdown-menu')
        self.assertContains(resp, '<span>Billing</span>', html=True)
        self.assertContains(resp, '<span>Website</span>', html=True)
        self.assertContains(resp, '<span>+ New</span>', html=True)
        self.assertContains(resp, reverse('billing:all_bills'))
        self.assertContains(resp, reverse('billing:quotation_list'))
        self.assertContains(resp, reverse('billing:rate_list_manager'))
        self.assertContains(resp, reverse('billing:public_site_manager'))
        self.assertContains(resp, reverse('billing:company_settings'))

    def test_bill_making_autosave_elements_render(self):
        import datetime

        create_resp = self.client.get(reverse('billing:bill_create'))
        self.assertEqual(create_resp.status_code, 200)
        self.assertContains(create_resp, 'id="bill-making-form"')
        self.assertContains(create_resp, 'id="bill-form-autosave-status"')
        self.assertContains(create_resp, 'id="bill-form-restore-banner"')

        bill = Bill.objects.create(
            client_name='AutoSave Client',
            building_name='Block B',
            bill_number='R.A Bill No.1',
            bill_date=datetime.date(2026, 11, 28),
            contractor_gstin='22FRBPM1596N1ZE',
        )
        detail_resp = self.client.get(reverse('billing:bill_detail', args=[bill.id]))
        self.assertEqual(detail_resp.status_code, 200)
        self.assertContains(detail_resp, 'id="bill-workspace"')
        self.assertContains(detail_resp, 'id="autosave-status"')
        self.assertContains(detail_resp, 'id="btn-save-now"')
        self.assertContains(detail_resp, 'id="autosave-restore-banner"')

        print_resp = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=all')
        self.assertEqual(print_resp.status_code, 200)
        self.assertContains(print_resp, '<span>TAX INVOICE</span>', html=True)
        self.assertNotContains(print_resp, 'RUNNING ACCOUNT BILL')
        self.assertNotContains(print_resp, 'AUTHORIZED SIGNATORY')
        self.assertContains(print_resp, '22FRBPM1596N1ZE')
        self.assertContains(print_resp, 'Billed To / Project Details')
        self.assertContains(print_resp, '<div class="gst-company-tagline">Contractor</div>', html=True)

    def test_database_backup_and_restore_workflow(self):
        import datetime
        from django.core.files.uploadedfile import SimpleUploadedFile

        # Non-staff user is blocked (403)
        User = get_user_model()
        clerk = User.objects.create_user(username='backup_clerk', password='StrongPassword123!', is_staff=False)
        self.client.force_login(clerk)
        self.assertEqual(self.client.get(reverse('billing:database_backup')).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:database_backup_bundle')).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:database_backup_sql')).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:database_backup_json')).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:database_backup_sqlite')).status_code, 403)

        # Staff user can access Backup Center and download backups
        self.user.is_staff = True
        self.user.save()
        self.client.force_login(self.user)

        site = WorkSite.objects.create(name='Backup Site', site_code='BKP-01', client_name='Backup Client')
        bill = Bill.objects.create(
            work_site=site,
            client_name='Backup Client',
            building_name='Backup Site',
            bill_number='BKP-01/2026/RA-01',
            bill_date=datetime.date(2026, 11, 28),
        )
        sec = MeasurementSection.objects.create(bill=bill, serial_no=1, title='Slab', order=1)
        MeasurementRow.objects.create(section=sec, particulars='Main', nos_1=Decimal('2'), nos_2=Decimal('3'), order=1)

        center_resp = self.client.get(reverse('billing:database_backup'))
        self.assertEqual(center_resp.status_code, 200)
        self.assertContains(center_resp, 'Download Full Backup (.json)')

        json_resp = self.client.get(reverse('billing:database_backup_json'))
        self.assertEqual(json_resp.status_code, 200)
        self.assertIn('attachment; filename="mallick_backup_', json_resp['Content-Disposition'])
        backup_payload = json.loads(json_resp.content.decode('utf-8'))
        self.assertTrue(any(obj['model'] == 'billing.bill' for obj in backup_payload))

        sqlite_resp = self.client.get(reverse('billing:database_backup_sqlite'))
        self.assertEqual(sqlite_resp.status_code, 200)
        self.assertIn('attachment; filename="mallick_db_', sqlite_resp['Content-Disposition'])
        self.assertTrue(sqlite_resp.content.startswith(b'SQLite format 3'))

        # Delete the bill, then restore from the downloaded JSON backup
        bill.delete()
        self.assertEqual(Bill.objects.count(), 0)
        upload = SimpleUploadedFile('backup.json', json_resp.content, content_type='application/json')
        restore_resp = self.client.post(reverse('billing:database_backup_restore'), {'backup_file': upload})
        self.assertRedirects(restore_resp, reverse('billing:database_backup'))
        restored_bill = Bill.objects.get(bill_number='BKP-01/2026/RA-01')
        self.assertEqual(restored_bill.measurement_sections.first().total_quantity, Decimal('6'))

        # Dashboard displays one-click Backup DB button for staff users
        dash_resp = self.client.get(reverse('billing:dashboard'))
        self.assertContains(dash_resp, reverse('billing:database_backup_bundle'))

        # Create an IndividualPayment, verify .sql dump and .zip bundle, and restore from .zip
        import zipfile

        IndividualPayment.objects.create(
            person_name='Backup Worker',
            payment_date=datetime.date(2026, 11, 29),
            amount=Decimal('2500.00'),
            reason='Backup test wage',
            work_site=site,
        )

        sql_resp = self.client.get(reverse('billing:database_backup_sql'))
        self.assertEqual(sql_resp.status_code, 200)
        self.assertIn('attachment; filename="mallick_backup_', sql_resp['Content-Disposition'])
        sql_text = sql_resp.content.decode('utf-8')
        self.assertIn('BEGIN;', sql_text)
        self.assertIn('INSERT INTO "billing_individualpayment"', sql_text)
        self.assertIn('Backup test wage', sql_text)
        self.assertIn('COMMIT;', sql_text)

        bundle_resp = self.client.get(reverse('billing:database_backup_bundle'))
        self.assertEqual(bundle_resp.status_code, 200)
        self.assertIn('attachment; filename="mallick_backup_bundle_', bundle_resp['Content-Disposition'])
        with zipfile.ZipFile(io.BytesIO(bundle_resp.content), 'r') as zf:
            names = set(zf.namelist())
            self.assertEqual(names, {'mallick_backup.json', 'mallick_database.sql', 'backup_manifest.json', 'README.txt'})
            manifest = json.loads(zf.read('backup_manifest.json').decode('utf-8'))
            self.assertEqual(manifest['counts']['individual_payments'], 1)
            self.assertEqual(manifest['counts']['bills'], 1)

        # Delete records and restore directly from the downloaded .zip bundle
        IndividualPayment.objects.all().delete()
        Bill.objects.all().delete()
        zip_upload = SimpleUploadedFile('mallick_backup_bundle.zip', bundle_resp.content, content_type='application/zip')
        zip_restore_resp = self.client.post(reverse('billing:database_backup_restore'), {'backup_file': zip_upload})
        self.assertRedirects(zip_restore_resp, reverse('billing:database_backup'))
        self.assertEqual(Bill.objects.count(), 1)
        self.assertEqual(IndividualPayment.objects.filter(person_name='Backup Worker').count(), 1)

    def test_individual_payments_add_filter_edit_delete_and_export(self):
        import datetime

        site = WorkSite.objects.create(name='Raipur Warehouse', site_code='RW-01', client_name='Apex Logistics')

        # Navbar includes link to Individual Payments
        dash_resp = self.client.get(reverse('billing:dashboard'))
        self.assertContains(dash_resp, reverse('billing:individual_payments'))

        # Validation rejects zero or negative amounts
        bad_resp = self.client.post(
            reverse('billing:individual_payments'),
            {
                'person_name': 'Ramesh Kumar',
                'payment_date': '2026-11-15',
                'amount': '0',
                'payment_mode': IndividualPayment.MODE_CASH,
                'reason': 'Advance',
            },
        )
        self.assertEqual(bad_resp.status_code, 200)
        self.assertEqual(IndividualPayment.objects.count(), 0)

        # Create multiple payments across months, people, modes, and sites
        resp1 = self.client.post(
            reverse('billing:individual_payments'),
            {
                'person_name': 'Ramesh Kumar',
                'payment_date': '2026-11-10',
                'amount': '5500.00',
                'payment_mode': IndividualPayment.MODE_UPI,
                'work_site': site.id,
                'reference_no': 'UTR12345',
                'reason': 'Mason weekly labour advance',
            },
        )
        self.assertRedirects(resp1, reverse('billing:individual_payments'))

        self.client.post(
            reverse('billing:individual_payments'),
            {
                'person_name': 'Suresh Yadav',
                'payment_date': '2026-11-22',
                'amount': '3200.50',
                'payment_mode': IndividualPayment.MODE_CASH,
                'reason': 'Site diesel and transport reimbursement',
            },
        )
        self.client.post(
            reverse('billing:individual_payments'),
            {
                'person_name': 'Ramesh Kumar',
                'payment_date': '2026-10-18',
                'amount': '4000.00',
                'payment_mode': IndividualPayment.MODE_BANK,
                'work_site': site.id,
                'reason': 'October slab centering advance',
            },
        )
        self.assertEqual(IndividualPayment.objects.count(), 3)

        # Unfiltered list shows all 3 entries and total 12,700.50
        all_resp = self.client.get(reverse('billing:individual_payments'))
        self.assertEqual(all_resp.status_code, 200)
        self.assertEqual(all_resp.context['payments_count'], 3)
        self.assertEqual(all_resp.context['total_amount'], Decimal('12700.50'))
        self.assertContains(all_resp, 'Mason weekly labour advance')
        self.assertContains(all_resp, 'October slab centering advance')

        # Filter by month (2026-11)
        nov_resp = self.client.get(reverse('billing:individual_payments'), {'month': '2026-11'})
        self.assertEqual(nov_resp.context['payments_count'], 2)
        self.assertEqual(nov_resp.context['total_amount'], Decimal('8700.50'))
        self.assertContains(nov_resp, 'Ramesh Kumar')
        self.assertContains(nov_resp, 'Suresh Yadav')
        self.assertNotContains(nov_resp, 'October slab centering advance')

        # Filter by person name
        ramesh_resp = self.client.get(reverse('billing:individual_payments'), {'person': 'Ramesh Kumar'})
        self.assertEqual(ramesh_resp.context['payments_count'], 2)
        self.assertEqual(ramesh_resp.context['total_amount'], Decimal('9500.00'))
        self.assertEqual(
            [p.person_name for p in ramesh_resp.context['payments']],
            ['Ramesh Kumar', 'Ramesh Kumar'],
        )
        self.assertNotContains(ramesh_resp, 'Site diesel and transport reimbursement')

        # Combined filter: month + person + mode
        combo_resp = self.client.get(
            reverse('billing:individual_payments'),
            {'month': '2026-11', 'person': 'Ramesh Kumar', 'mode': IndividualPayment.MODE_UPI},
        )
        self.assertEqual(combo_resp.context['payments_count'], 1)
        self.assertEqual(combo_resp.context['total_amount'], Decimal('5500.00'))

        # Filter by search query (reason) and date range
        q_resp = self.client.get(reverse('billing:individual_payments'), {'q': 'diesel'})
        self.assertEqual(q_resp.context['payments_count'], 1)
        self.assertContains(q_resp, 'Suresh Yadav')

        range_resp = self.client.get(
            reverse('billing:individual_payments'),
            {'date_from': '2026-11-15', 'date_to': '2026-11-30'},
        )
        self.assertEqual(range_resp.context['payments_count'], 1)
        self.assertEqual(range_resp.context['total_amount'], Decimal('3200.50'))

        # Filter by Work Site ('none' vs specific site)
        site_resp = self.client.get(reverse('billing:individual_payments'), {'site': str(site.id)})
        self.assertEqual(site_resp.context['payments_count'], 2)
        general_resp = self.client.get(reverse('billing:individual_payments'), {'site': 'none'})
        self.assertEqual(general_resp.context['payments_count'], 1)

        # Edit payment
        p_edit = IndividualPayment.objects.get(payment_date=datetime.date(2026, 10, 18))
        edit_resp = self.client.post(
            reverse('billing:individual_payment_edit', args=[p_edit.id]),
            {
                'person_name': 'Ramesh Kumar',
                'payment_date': '2026-10-19',
                'amount': '4500.00',
                'payment_mode': IndividualPayment.MODE_BANK,
                'work_site': site.id,
                'reference_no': 'NEFT99',
                'reason': 'Updated October slab centering advance',
            },
        )
        self.assertRedirects(edit_resp, reverse('billing:individual_payments'))
        p_edit.refresh_from_db()
        self.assertEqual(p_edit.amount, Decimal('4500.00'))
        self.assertEqual(p_edit.reason, 'Updated October slab centering advance')

        # Excel export respects active filters
        xls_resp = self.client.get(
            reverse('billing:individual_payments_export_excel'),
            {'month': '2026-11'},
        )
        self.assertEqual(xls_resp.status_code, 200)
        self.assertIn('individual_payments_', xls_resp['Content-Disposition'])
        wb = openpyxl.load_workbook(io.BytesIO(xls_resp.content))
        ws = wb['INDIVIDUAL PAYMENTS']
        self.assertEqual(ws['C5'].value, 'Suresh Yadav')
        self.assertEqual(ws['C6'].value, 'Ramesh Kumar')
        self.assertEqual(ws['D7'].value, '=SUM(D5:D6)')

        # Delete payment
        del_resp = self.client.post(reverse('billing:individual_payment_delete', args=[p_edit.id]))
        self.assertRedirects(del_resp, reverse('billing:individual_payments'))
        self.assertEqual(IndividualPayment.objects.count(), 2)

    def test_insert_row_below_ordering_and_templates(self):
        bill = Bill.objects.create(client_name='Row Client', building_name='Block B')

        # 1. Abstract: create 2 items (with duplicate order to verify normalization), insert after 1st
        a1 = AbstractItem.objects.create(bill=bill, serial_no='1', description='Excavation', order=1)
        a2 = AbstractItem.objects.create(bill=bill, serial_no='2', description='PCC', order=1)

        abs_resp = self.client.post(
            reverse('billing:abstract_item_add', args=[bill.id]),
            data=json.dumps({'after_id': a1.id, 'description': ''}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(abs_resp.status_code, 200)
        abs_data = abs_resp.json()
        self.assertTrue(abs_data['ok'])
        self.assertEqual(abs_data['item']['description'], '')
        self.assertTrue(abs_data['item']['update_url'].endswith('/update/'))
        self.assertTrue(abs_data['item']['delete_url'].endswith('/delete/'))
        a_mid_id = abs_data['item']['id']
        self.assertEqual(
            list(bill.abstract_items.values_list('id', flat=True)),
            [a1.id, a_mid_id, a2.id],
        )

        # 2. Measurement: create 2 rows, insert after 1st
        msec = MeasurementSection.objects.create(bill=bill, serial_no=1, title='Slab', order=1)
        m1 = MeasurementRow.objects.create(section=msec, serial_no='1', particulars='Main', order=1)
        m2 = MeasurementRow.objects.create(section=msec, serial_no='2', particulars='Edge', order=2)

        meas_resp = self.client.post(
            reverse('billing:measurement_row_add', args=[msec.id]),
            data=json.dumps({'after_id': m1.id, 'nos_1': '1', 'nos_2': '1'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(meas_resp.status_code, 200)
        m_mid_id = meas_resp.json()['row']['id']
        self.assertEqual(
            list(msec.rows.values_list('id', flat=True)),
            [m1.id, m_mid_id, m2.id],
        )

        # 3. Sariya: create 2 rows, insert after 1st, check full JSON fields
        ssec = SteelSection.objects.create(bill=bill, serial_no=1, title='Steel 1', order=1)
        s1 = SteelRow.objects.create(
            section=ssec, serial_no='1', description='Main Bar', diameter=12,
            no_of_bars=Decimal('10'), cutting_length=Decimal('3'), order=1,
        )
        s2 = SteelRow.objects.create(
            section=ssec, serial_no='2', description='Dist Bar', diameter=10,
            no_of_bars=Decimal('8'), cutting_length=Decimal('2'), order=2,
        )

        steel_resp = self.client.post(
            reverse('billing:steel_row_add', args=[ssec.id]),
            data=json.dumps({'after_id': s1.id, 'diameter': '12'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(steel_resp.status_code, 200)
        steel_data = steel_resp.json()
        self.assertEqual(steel_data['row']['diameter'], 12)
        self.assertTrue(steel_data['row']['update_url'].endswith('/update/'))
        self.assertTrue(steel_data['row']['delete_url'].endswith('/delete/'))
        s_mid_id = steel_data['row']['id']
        self.assertEqual(
            list(ssec.rows.values_list('id', flat=True)),
            [s1.id, s_mid_id, s2.id],
        )

        # 4. Verify rendered tabs contain hover '+' buttons, row ids, and add-row URLs
        for tab in ('abstract', 'measurement', 'sariya'):
            page = self.client.get(reverse('billing:bill_detail', args=[bill.id]) + f'?tab={tab}')
            self.assertEqual(page.status_code, 200)
            self.assertContains(page, 'js-row-add-below')
            self.assertContains(page, 'data-add-row-url=')
            self.assertContains(page, 'data-row-id=')

        # 5. Verify Sariya section rename form & endpoint
        sariya_page = self.client.get(reverse('billing:bill_detail', args=[bill.id]) + '?tab=sariya')
        self.assertContains(sariya_page, reverse('billing:steel_section_update', args=[ssec.id]))
        rename_resp = self.client.post(
            reverse('billing:steel_section_update', args=[ssec.id]),
            {'title': 'Steel 7.2 Renamed'},
        )
        self.assertRedirects(rename_resp, reverse('billing:bill_detail', args=[bill.id]) + '?tab=sariya')
        ssec.refresh_from_db()
        self.assertEqual(ssec.title, 'Steel 7.2 Renamed')

    def test_sariya_initial_empty_row_and_optional_header_rows(self):
        bill = Bill.objects.create(client_name='Header Client', building_name='Tower H')

        # Adding a Sariya section creates an initial empty row
        self.client.post(reverse('billing:steel_section_add', args=[bill.id]), {'title': 'Columns'})
        ssec = bill.steel_sections.get(title='Columns')
        self.assertEqual(ssec.rows.count(), 1)
        init_row = ssec.rows.first()
        self.assertEqual(init_row.description, '')
        self.assertEqual(init_row.weight, Decimal('0'))

        # Toggle initial Sariya row to header via AJAX, even if bars/len exist -> 0 weight
        upd_s = self.client.post(
            reverse('billing:steel_row_update', args=[init_row.id]),
            data=json.dumps({
                'description': 'C1 to C4',
                'no_of_bars': '10',
                'cutting_length': '4',
                'is_header': True,
            }),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(upd_s.status_code, 200)
        self.assertTrue(upd_s.json()['row']['is_header'])
        self.assertEqual(upd_s.json()['row']['total_cutting_length'], '0.00')
        self.assertEqual(upd_s.json()['section_total'], '0.00')

        # Add a normal Sariya item row under the header
        add_s = self.client.post(
            reverse('billing:steel_row_add', args=[ssec.id]),
            data=json.dumps({
                'description': 'Main Bar',
                'diameter': '12',
                'no_of_bars': '10',
                'cutting_length': '2',
            }),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(add_s.status_code, 200)
        self.assertFalse(add_s.json()['row']['is_header'])
        self.assertEqual(add_s.json()['section_total'], '17.80')

        # Measurement: add section (has initial row), mark it header, add item under it
        self.client.post(reverse('billing:measurement_section_add', args=[bill.id]), {'title': 'Slab'})
        msec = bill.measurement_sections.get(title='Slab')
        m_hdr = msec.rows.first()
        upd_m = self.client.post(
            reverse('billing:measurement_row_update', args=[m_hdr.id]),
            data=json.dumps({'particulars': 'Ground Floor', 'is_header': True}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(upd_m.status_code, 200)
        self.assertTrue(upd_m.json()['row']['is_header'])
        self.assertEqual(upd_m.json()['row']['quantity'], '0.00')
        self.assertEqual(upd_m.json()['section_total'], '0.00')

        add_m = self.client.post(
            reverse('billing:measurement_row_add', args=[msec.id]),
            data=json.dumps({'particulars': 'Bay 1', 'nos_1': '2', 'nos_2': '1', 'length': '10', 'breadth': '5'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(add_m.status_code, 200)
        self.assertEqual(add_m.json()['section_total'], '100.00')

        # Toggle header row back to normal -> previous values still intact
        upd_m_off = self.client.post(
            reverse('billing:measurement_row_update', args=[m_hdr.id]),
            data=json.dumps({'is_header': False}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertFalse(upd_m_off.json()['row']['is_header'])
        self.assertEqual(upd_m_off.json()['section_total'], '101.00')
        # Turn header back on for Print & Excel checks
        self.client.post(
            reverse('billing:measurement_row_update', args=[m_hdr.id]),
            data=json.dumps({'is_header': True}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )

        # Detail & Print views render header rows properly
        for tab in ('measurement', 'sariya'):
            resp = self.client.get(reverse('billing:bill_detail', args=[bill.id]) + f'?tab={tab}')
            self.assertContains(resp, 'js-row-toggle-header')
            self.assertContains(resp, 'is-header-row')
        print_resp = self.client.get(reverse('billing:bill_print', args=[bill.id]) + '?sheets=all')
        self.assertContains(print_resp, 'subhead-bg')
        self.assertContains(print_resp, 'Ground Floor')
        self.assertContains(print_resp, 'C1 to C4')

        # Excel export keeps section heading (serial_no + title) AND omits formulas on header rows while keeping item formulas
        wb = export_bill_to_workbook(bill)
        ws_meas = wb['MEASUREMENT']
        self.assertEqual(ws_meas['A11'].value, 1)
        self.assertEqual(ws_meas['B11'].value, 'Slab')
        self.assertEqual(ws_meas['B12'].value, 'Ground Floor')
        self.assertIsNone(ws_meas['H12'].value)
        self.assertEqual(ws_meas['H13'].value, '=PRODUCT(C13:G13)')
        ws_sar = wb['SARIYA']
        self.assertEqual(ws_sar['B7'].value, 'C1 to C4')
        self.assertIsNone(ws_sar['H7'].value)
        self.assertEqual(ws_sar['H8'].value, '=F8*G8')

        # Re-importing the exported workbook preserves the Measurement section name, serial_no, and header row
        buf_hdr = io.BytesIO()
        wb.save(buf_hdr)
        buf_hdr.seek(0)
        reimp = import_bill_from_workbook(buf_hdr)
        reimp_sec = reimp.measurement_sections.first()
        self.assertEqual((reimp_sec.serial_no, reimp_sec.title), (1, 'Slab'))
        reimp_rows = list(reimp_sec.rows.all())
        self.assertTrue(reimp_rows[0].is_header)
        self.assertEqual(reimp_rows[0].particulars, 'Ground Floor')
        self.assertFalse(reimp_rows[1].is_header)
        self.assertEqual(reimp_rows[1].quantity, Decimal('100'))

        # Copy/Paste measurement section & Duplicate bill preserve is_header
        self.client.post(reverse('billing:measurement_section_copy', args=[msec.id]))
        self.client.post(reverse('billing:measurement_section_paste', args=[bill.id]))
        pasted_sec = bill.measurement_sections.order_by('-id').first()
        self.assertTrue(pasted_sec.rows.order_by('order', 'id').first().is_header)

        self.client.post(reverse('billing:bill_duplicate', args=[bill.id]))
        dup = Bill.objects.filter(client_name='Header Client').exclude(id__in=[bill.id, reimp.id]).get()
        self.assertTrue(dup.steel_sections.first().rows.order_by('order', 'id').first().is_header)

    def test_supply_bill_workflow_import_export_and_rates(self):
        import datetime

        site = WorkSite.objects.create(
            name='ETP Plant Phase 1',
            site_code='ETP-01',
            client_name='Aquaplast',
            default_sgst_rate=Decimal('9.00'),
            default_cgst_rate=Decimal('9.00'),
        )
        self.assertEqual(site.suggest_next_supply_bill_number(datetime.date(2026, 10, 2)), 'ETP-01/2026/SUP-01')

        # 1. Import supply_ref.xlsx directly onto the WorkSite
        ref_supply_path = Path(settings.BASE_DIR) / 'supply_ref.xlsx'
        with ref_supply_path.open('rb') as f:
            imp_resp = self.client.post(
                reverse('billing:supply_bill_import_excel'),
                {'work_site': site.id, 'excel_file': f},
            )
        self.assertEqual(imp_resp.status_code, 302)
        sb = SupplyBill.objects.get(work_site=site)
        self.assertIn('/SUP-01', sb.bill_number)
        self.assertEqual(sb.items.count(), 1)
        row1 = sb.items.first()
        self.assertEqual(row1.description, 'Pre Areation Tank')
        self.assertEqual(row1.work_date, datetime.date(2026, 10, 2))
        self.assertEqual(row1.carpenter, Decimal('0'))
        self.assertEqual(row1.mistri, Decimal('1'))
        self.assertEqual(row1.labour, Decimal('1'))
        self.assertEqual(row1.supervisor, Decimal('1'))
        self.assertEqual(row1.work_details, 'Breaking')
        self.assertEqual(row1.machines_used, 'Breaking Machine NOS 1')
        self.assertEqual(row1.time_in, datetime.time(8, 0))
        self.assertEqual(row1.time_out, datetime.time(5, 0))

        # 2. Update manpower shift rates + TDS via AJAX
        rate_resp = self.client.post(
            reverse('billing:supply_bill_update_rates', args=[sb.id]),
            data=json.dumps({
                'carpenter_rate': '900',
                'mistri_rate': '800',
                'labour_rate': '600',
                'supervisor_rate': '1000',
                'include_gst': True,
                'apply_tds': True,
            }),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(rate_resp.status_code, 200)
        rdata = rate_resp.json()
        # 1*800 + 1*600 + 1*1000 = 2400.00; GST 18% = 432.00; Grand = 2832.00; TDS 1% = 24.00; Net = 2808.00
        self.assertEqual(rdata['summary']['subtotal_amount'], '2400.00')
        self.assertEqual(rdata['summary']['grand_total'], '2832.00')
        self.assertEqual(rdata['summary']['tds_amount'], '24.00')
        self.assertEqual(rdata['summary']['net_payable'], '2808.00')
        self.assertEqual(rdata['item_amounts'][str(row1.id)], '2400.00')

        # 3. Add a 2nd row, then insert a row below row1 using after_id
        add2 = self.client.post(
            reverse('billing:supply_bill_item_add', args=[sb.id]),
            data=json.dumps({'description': 'Curing', 'labour': '2'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        row2_id = add2.json()['item']['id']

        add_mid = self.client.post(
            reverse('billing:supply_bill_item_add', args=[sb.id]),
            data=json.dumps({'after_id': row1.id, 'description': 'Shuttering', 'carpenter': '2'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        mid_id = add_mid.json()['item']['id']
        self.assertEqual(list(sb.items.values_list('id', flat=True)), [row1.id, mid_id, row2_id])

        # 4. Site page, list page, detail page, print, and Excel export/re-import
        self.assertContains(self.client.get(reverse('billing:work_site_detail', args=[site.id])), sb.bill_number)
        self.assertContains(self.client.get(reverse('billing:supply_bill_list')), sb.bill_number)
        detail_resp = self.client.get(reverse('billing:supply_bill_detail', args=[sb.id]))
        self.assertContains(detail_resp, 'Pre Areation Tank')
        self.assertContains(detail_resp, 'SUPPLY ABSTRACT')
        self.assertContains(detail_resp, 'sup-abs-carpenter-qty')
        self.assertNotContains(detail_resp, 'Machine ₹')

        print_resp = self.client.get(reverse('billing:supply_bill_print', args=[sb.id]))
        self.assertEqual(print_resp.status_code, 200)
        self.assertContains(print_resp, 'ABSTRACT SHEET — LABOUR &amp; MACHINE SUPPLY')
        self.assertContains(print_resp, 'Carpenter')
        self.assertContains(print_resp, 'Mistri')
        self.assertContains(print_resp, 'Labour')
        self.assertContains(print_resp, 'Supervisor')
        self.assertContains(print_resp, '1,800.00')  # 2 carpenters * 900
        self.assertNotContains(print_resp, 'Machine ₹')

        xlsx_resp = self.client.get(reverse('billing:supply_bill_export_excel', args=[sb.id]))
        self.assertEqual(xlsx_resp.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_resp.content))
        self.assertEqual(wb.sheetnames, ['ABSTRACT', 'SUPPLY BILL'])
        ws_abs = wb['ABSTRACT']
        self.assertEqual(ws_abs['B8'].value, 'Carpenter')
        self.assertEqual(ws_abs['F8'].value, '=D8*E8')
        ws = wb['SUPPLY BILL']
        self.assertEqual(ws['B8'].value, 'Pre Areation Tank')
        self.assertIn('=SUM(', str(ws['L11'].value))

        # 5. Create new Supply Bill via site view -> automatically adds 1 empty row & SUP-02
        create_resp = self.client.post(
            reverse('billing:site_supply_bill_create', args=[site.id]),
            {
                'work_site': site.id,
                'client_name': site.client_name,
                'building_name': site.name,
                'bill_date': '2026-10-05',
                'include_carpenter': 'on',
                'include_mistri': 'on',
                'include_labour': 'on',
                'include_supervisor': 'on',
                'carpenter_rate': '0.00',
                'mistri_rate': '0.00',
                'labour_rate': '0.00',
                'supervisor_rate': '0.00',
                'sgst_rate': '9.00',
                'cgst_rate': '9.00',
                'contractor_name': 'MALLICK CONSTRUCTION',
                'contractor_tagline': 'Contractor',
                'contractor_address': 'Raipur',
                'contractor_phone': '8085407804',
                'contractor_email': 'test@example.com',
            },
        )
        self.assertEqual(create_resp.status_code, 302)
        sb2 = site.supply_bills.exclude(id=sb.id).get()
        self.assertIn('/SUP-02', sb2.bill_number)
        self.assertEqual(sb2.items.count(), 1)

        # 6. Duplicate Supply Bill -> SUP-03 with copied items
        self.client.post(reverse('billing:supply_bill_duplicate', args=[sb.id]))
        self.assertEqual(site.supply_bills.count(), 3)

    def test_supply_bill_category_checkboxes(self):
        import datetime

        site = WorkSite.objects.create(name='Cat Filter Site', site_code='CF-1', client_name='Filter Corp')
        sb = SupplyBill.objects.create(
            work_site=site,
            client_name='Filter Corp',
            building_name='Cat Filter Site',
            bill_date=datetime.date(2026, 12, 5),
            carpenter_rate=Decimal('900'),
            mistri_rate=Decimal('800'),
            labour_rate=Decimal('600'),
            supervisor_rate=Decimal('1000'),
            include_gst=False,
        )
        row = SupplyBillItem.objects.create(
            supply_bill=sb,
            description='Slab Work',
            carpenter=Decimal('2'),
            mistri=Decimal('3'),
            labour=Decimal('4'),
            supervisor=Decimal('1'),
            order=1,
        )
        # All 4 enabled initially: 2*900 + 3*800 + 4*600 + 1*1000 = 1800+2400+2400+1000 = 7600
        self.assertEqual(sb.total_manpower, Decimal('10'))
        self.assertEqual(sb.subtotal_amount, Decimal('7600.00'))
        self.assertEqual(row.amount, Decimal('7600.00'))

        # Untick Carpenter & Supervisor via AJAX
        resp = self.client.post(
            reverse('billing:supply_bill_update_rates', args=[sb.id]),
            data=json.dumps({'include_carpenter': False, 'include_supervisor': False}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp.status_code, 200)
        data = resp.json()
        # Mistri (3*800=2400) + Labour (4*600=2400) = 4800.00; shifts = 3 + 4 = 7
        self.assertFalse(data['summary']['include_carpenter'])
        self.assertTrue(data['summary']['include_mistri'])
        self.assertTrue(data['summary']['include_labour'])
        self.assertFalse(data['summary']['include_supervisor'])
        self.assertEqual(data['summary']['total_manpower'], '7.00')
        self.assertEqual(data['summary']['subtotal_amount'], '4800.00')
        self.assertEqual(data['item_amounts'][str(row.id)], '4800.00')

        # Detail page renders checkboxes, hides deselected columns, and keeps Abstract numbered 1, 2
        detail = self.client.get(reverse('billing:supply_bill_detail', args=[sb.id]))
        self.assertContains(detail, 'data-rate-field="include_carpenter"')
        self.assertContains(detail, 'data-rate-field="include_mistri"')
        self.assertContains(detail, 'data-rate-field="include_labour"')
        self.assertContains(detail, 'data-rate-field="include_supervisor"')
        self.assertContains(detail, 'Mistri: 3')
        self.assertNotContains(detail, 'Carpenter: 2')

        # Print omits deselected categories in both Abstract and Supply Log
        print_abs = self.client.get(reverse('billing:supply_bill_print', args=[sb.id]) + '?sheets=abstract')
        self.assertContains(print_abs, 'Mistri')
        self.assertContains(print_abs, 'Labour')
        self.assertNotContains(print_abs, '<td class="bold">Carpenter</td>', html=True)
        self.assertNotContains(print_abs, '<td class="bold">Supervisor</td>', html=True)

        print_log = self.client.get(reverse('billing:supply_bill_print', args=[sb.id]) + '?sheets=log')
        self.assertContains(print_log, '<th style="width: 56px;">Mistri</th>', html=True)
        self.assertContains(print_log, '<th style="width: 56px;">Labour</th>', html=True)
        self.assertNotContains(print_log, '>Carpenter</th>')
        self.assertNotContains(print_log, '>Supervisor</th>')

        # Excel omits deselected categories on both sheets and keeps formulas valid
        xlsx_resp = self.client.get(reverse('billing:supply_bill_export_excel', args=[sb.id]))
        self.assertEqual(xlsx_resp.status_code, 200)
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_resp.content))
        ws_abs = wb['ABSTRACT']
        self.assertEqual([ws_abs['B8'].value, ws_abs['B9'].value], ['Mistri', 'Labour'])
        self.assertEqual(ws_abs['B10'].value, None)
        ws_log = wb['SUPPLY BILL']
        log_headers = [ws_log.cell(7, c).value for c in range(1, 11)]
        self.assertEqual(
            log_headers,
            ['S.No', 'Description', 'Date', 'Mistri', 'Labour', 'Work Details', 'Machines Used', 'Time in', 'Time out', 'Amount (₹)'],
        )
        self.assertEqual(ws_log['J8'].value, '=D8*800.0+E8*600.0')

        # Duplicate preserves checkbox selections
        self.client.post(reverse('billing:supply_bill_duplicate', args=[sb.id]))
        dup = site.supply_bills.exclude(id=sb.id).get()
        self.assertFalse(dup.include_carpenter)
        self.assertTrue(dup.include_mistri)
        self.assertTrue(dup.include_labour)
        self.assertFalse(dup.include_supervisor)

        # Re-ticking Carpenter restores it cleanly
        resp2 = self.client.post(
            reverse('billing:supply_bill_update_rates', args=[sb.id]),
            data=json.dumps({'include_carpenter': True}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(resp2.json()['summary']['subtotal_amount'], '6600.00')

    def test_engineer_user_role_assigned_sites_only_and_bill_editing(self):
        User = get_user_model()
        admin = User.objects.create_user(username='boss_admin', password='MallickSecurePassword#2026', is_staff=True)
        site1 = WorkSite.objects.create(name='Assigned Site Alpha', site_code='AL-1', client_name='Alpha Corp')
        site2 = WorkSite.objects.create(name='Restricted Site Beta', site_code='BT-1', client_name='Beta Corp')

        b1 = Bill.objects.create(work_site=site1, client_name='Alpha Corp', building_name='Alpha Tower')
        abs1 = AbstractItem.objects.create(bill=b1, serial_no='1', description='PCC', manual_quantity=Decimal('10'), rate=Decimal('100'))
        sb1 = SupplyBill.objects.create(work_site=site1, client_name='Alpha Corp', building_name='Alpha Tower')

        b2 = Bill.objects.create(work_site=site2, client_name='Beta Corp', building_name='Beta Tower')
        abs2 = AbstractItem.objects.create(bill=b2, serial_no='1', description='RCC', manual_quantity=Decimal('5'), rate=Decimal('200'))
        sb2 = SupplyBill.objects.create(work_site=site2, client_name='Beta Corp', building_name='Beta Tower')

        # 1. Admin creates an Engineer assigned ONLY to site1
        self.client.force_login(admin)
        create_resp = self.client.post(reverse('billing:user_list'), {
            'username': 'eng_rahul',
            'password1': 'EngineerSecurePass#2026',
            'password2': 'EngineerSecurePass#2026',
            'role': UserAccessProfile.ROLE_ENGINEER,
            'assigned_sites': [str(site1.id)],
        })
        self.assertRedirects(create_resp, reverse('billing:user_list'))
        eng = User.objects.get(username='eng_rahul')
        self.assertFalse(eng.is_staff)
        self.assertEqual(eng.access_profile.role, UserAccessProfile.ROLE_ENGINEER)
        self.assertEqual(list(eng.access_profile.assigned_sites.values_list('id', flat=True)), [site1.id])

        # 2. Engineer signs in via login form
        self.client.logout()
        login_resp = self.client.post(reverse('login'), {'username': 'eng_rahul', 'password': 'EngineerSecurePass#2026'})
        self.assertRedirects(login_resp, reverse('billing:dashboard'))

        # Dashboard & lists show site1 ONLY
        dash = self.client.get(reverse('billing:dashboard'))
        self.assertEqual(dash.status_code, 200)
        self.assertContains(dash, 'Assigned Site Alpha')
        self.assertNotContains(dash, 'Restricted Site Beta')

        bills_page = self.client.get(reverse('billing:all_bills'))
        self.assertContains(bills_page, b1.bill_number)
        self.assertNotContains(bills_page, b2.bill_number)

        sup_page = self.client.get(reverse('billing:supply_bill_list'))
        self.assertContains(sup_page, sb1.bill_number)
        self.assertNotContains(sup_page, sb2.bill_number)

        # 3. Engineer CAN access & edit bills on assigned site1
        self.assertEqual(self.client.get(reverse('billing:work_site_detail', args=[site1.id])).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:bill_detail', args=[b1.id])).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:supply_bill_detail', args=[sb1.id])).status_code, 200)

        upd_abs = self.client.post(
            reverse('billing:abstract_item_update', args=[abs1.id]),
            data=json.dumps({'rate': '250'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(upd_abs.status_code, 200)
        self.assertEqual(upd_abs.json()['item']['amount'], '2500.00')

        add_abs = self.client.post(
            reverse('billing:abstract_item_add', args=[b1.id]),
            data=json.dumps({'description': 'Brickwork', 'manual_quantity': '20', 'rate': '50'}),
            content_type='application/json',
            HTTP_X_REQUESTED_WITH='XMLHttpRequest',
        )
        self.assertEqual(add_abs.status_code, 200)

        # 4. Engineer is blocked (403) from site2 & its bills/supply bills
        self.assertEqual(self.client.get(reverse('billing:work_site_detail', args=[site2.id])).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:bill_detail', args=[b2.id])).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:bill_edit', args=[b2.id])).status_code, 403)
        self.assertEqual(self.client.get(reverse('billing:supply_bill_detail', args=[sb2.id])).status_code, 403)
        self.assertEqual(
            self.client.post(
                reverse('billing:abstract_item_update', args=[abs2.id]),
                data=json.dumps({'rate': '999'}),
                content_type='application/json',
                HTTP_X_REQUESTED_WITH='XMLHttpRequest',
            ).status_code,
            403,
        )
        abs2.refresh_from_db()
        self.assertEqual(abs2.rate, Decimal('200'))

        # 5. Engineer is blocked (403) from admin / company-wide pages
        for restricted_url in [
            reverse('billing:work_site_create'),
            reverse('billing:work_site_edit', args=[site1.id]),
            reverse('billing:user_list'),
            reverse('billing:rate_list_manager'),
            reverse('billing:quotation_list'),
            reverse('billing:individual_payments'),
            reverse('billing:public_site_manager'),
            reverse('billing:company_settings'),
            reverse('billing:database_backup'),
        ]:
            self.assertEqual(self.client.get(restricted_url).status_code, 403, f'{restricted_url} was not 403 for engineer')

        # 6. Admin updates eng_rahul's assigned sites to include site2 -> now eng_rahul can access site2
        self.client.force_login(admin)
        self.client.post(reverse('billing:user_update_access', args=[eng.id]), {
            'role': UserAccessProfile.ROLE_ENGINEER,
            'assigned_sites': [str(site1.id), str(site2.id)],
        })
        self.client.force_login(eng)
        self.assertEqual(self.client.get(reverse('billing:work_site_detail', args=[site2.id])).status_code, 200)
        self.assertEqual(self.client.get(reverse('billing:bill_detail', args=[b2.id])).status_code, 200)
