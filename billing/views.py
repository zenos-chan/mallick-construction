from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from functools import wraps
import io
import json
import re
import sqlite3
import tempfile
import zipfile
from pathlib import Path

from django.conf import settings
from django.contrib import messages
from django.contrib.auth import get_user_model, login
from django.contrib.auth.decorators import login_required
from django.contrib.auth.forms import UserCreationForm
from django.contrib.auth.views import LoginView
from django.core.management import call_command
from django.db import OperationalError, ProgrammingError, connection, transaction
from django.db.models import Count, Q, Sum
from django.http import HttpResponse, HttpResponseForbidden, JsonResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.urls import reverse
from django.utils import timezone
from django.views.decorators.http import require_POST

from .backup_io import (
    build_backup_zip_bundle,
    dump_json_backup,
    dump_sql_backup,
    reset_postgresql_sequences,
)
from .excel_io import (
    export_bill_to_workbook,
    export_payments_to_workbook,
    export_quotation_to_workbook,
    import_bill_from_workbook,
    sync_rate_list_from_reference,
)
from .forms import (
    BillForm,
    ClientInquiryForm,
    ClientReviewForm,
    CompanyProfileForm,
    ExcelImportForm,
    IndividualPaymentForm,
    RateListItemForm,
    ShowcaseProjectForm,
    SiteQuotationForm,
    WorkSiteForm,
)
from .models import (
    DEFAULT_QUOTATION_TERMS,
    STEEL_DIAMETERS,
    AbstractItem,
    Bill,
    ClientInquiry,
    ClientReview,
    CompanyProfile,
    IndividualPayment,
    MeasurementRow,
    MeasurementSection,
    QuotationItem,
    RateListItem,
    ShowcaseProject,
    SiteQuotation,
    SteelRow,
    SteelSection,
    WorkSite,
    parse_calc_nos,
)


def _is_ajax(request) -> bool:
    return (
        request.headers.get('X-Requested-With') == 'XMLHttpRequest'
        or 'application/json' in request.headers.get('Accept', '')
    )


def billing_login_required(view_func):
    """Require authentication for all billing views, returning 401 JSON for AJAX calls."""

    @wraps(view_func)
    def _wrapped(request, *args, **kwargs):
        if not request.user.is_authenticated and _is_ajax(request):
            return JsonResponse(
                {'ok': False, 'error': 'Authentication required', 'login_url': settings.LOGIN_URL},
                status=401,
            )
        return login_required(view_func)(request, *args, **kwargs)

    return _wrapped


def first_time_setup(request):
    """One-time admin account creation; permanently disabled once any user exists."""
    User = get_user_model()
    if User.objects.exists():
        return redirect('login')

    if request.method == 'POST':
        form = UserCreationForm(request.POST)
        if form.is_valid():
            user = form.save(commit=False)
            user.is_staff = True
            user.is_superuser = True
            user.save()
            login(request, user)
            messages.success(request, f'Admin account "{user.username}" created. Welcome to Mallick Construction!')
            return redirect('billing:dashboard')
    else:
        form = UserCreationForm()

    return render(request, 'registration/setup.html', {'form': form})


def custom_login(request):
    """Redirect to initial setup if no users exist yet; otherwise render login."""
    User = get_user_model()
    if not User.objects.exists():
        return redirect('first_time_setup')
    if request.user.is_authenticated:
        return redirect('billing:dashboard')
    return LoginView.as_view(template_name='registration/login.html')(request)


def _payload(request) -> dict:
    if request.content_type and 'application/json' in request.content_type:
        try:
            return json.loads(request.body.decode('utf-8') or '{}')
        except json.JSONDecodeError:
            return {}
    return request.POST


def _dec(val, default=None):
    if val is None or str(val).strip() == '':
        return default
    try:
        return Decimal(str(val).strip())
    except (InvalidOperation, ValueError):
        return default


def _bill_summary_dict(bill: Bill) -> dict:
    return {
        'subtotal_amount': f'{bill.subtotal_amount:.2f}',
        'sgst_amount': f'{bill.sgst_amount:.2f}',
        'cgst_amount': f'{bill.cgst_amount:.2f}',
        'grand_total': f'{bill.grand_total:.2f}',
        'apply_tds': bill.apply_tds,
        'tds_amount': f'{bill.tds_amount:.2f}',
        'net_payable': f'{bill.net_payable:.2f}',
        'total_measurement_qty': f'{bill.total_measurement_qty:.2f}',
        'total_steel_weight_kg': f'{bill.total_steel_weight_kg:.2f}',
        'total_steel_weight_mt': f'{bill.total_steel_weight_mt:.3f}',
    }


def _extract_phones(phone_str: str) -> list[str]:
    return [p.strip() for p in re.split(r'[,/;|]+', phone_str or '') if p.strip()]


def public_landing(request):
    """Public client-facing landing page for Mallick Construction."""
    try:
        company = CompanyProfile.get_default()
        projects = list(ShowcaseProject.objects.filter(is_featured=True))
        reviews = list(ClientReview.objects.filter(is_published=True))
        active_sites_count = WorkSite.objects.filter(status=WorkSite.STATUS_ACTIVE).count()
    except (OperationalError, ProgrammingError):
        # Allow the public landing page to render cleanly before migrations run on a fresh DB.
        company = CompanyProfile()
        projects = []
        reviews = []
        active_sites_count = 0

    phones = _extract_phones(company.phone)
    avg_rating = (
        round(sum(r.rating for r in reviews) / len(reviews), 1)
        if reviews
        else 5.0
    )
    return render(
        request,
        'billing/public_landing.html',
        {
            'company': company,
            'phones': phones,
            'primary_phone': phones[0] if phones else company.phone,
            'projects': projects,
            'reviews': reviews,
            'avg_rating': avg_rating,
            'active_sites_count': active_sites_count,
            'inquiry_form': ClientInquiryForm(),
        },
    )


@require_POST
def public_inquiry_submit(request):
    """Handle public quote/contact inquiry submissions from the landing page."""
    form = ClientInquiryForm(request.POST)
    if form.is_valid():
        inquiry = form.save()
        if _is_ajax(request):
            return JsonResponse({
                'ok': True,
                'message': f'Thank you, {inquiry.name}! Our engineering team will call you back shortly.',
            })
        messages.success(
            request,
            f'Thank you, {inquiry.name}! Your inquiry has been received. We will contact you shortly on {inquiry.phone}.',
        )
        return redirect(f"{reverse('billing:public_home')}#contact")

    if _is_ajax(request):
        return JsonResponse({'ok': False, 'errors': form.errors}, status=400)
    messages.error(request, 'Please fill in your name, phone number, and project requirements.')
    return redirect(f"{reverse('billing:public_home')}#contact")


@billing_login_required
def dashboard(request):
    sites_qs = WorkSite.objects.prefetch_related(
        'bills__abstract_items',
        'bills__measurement_sections__rows',
        'bills__steel_sections__rows',
        'quotations__items',
    ).all()

    query = request.GET.get('q', '').strip()
    status_filter = request.GET.get('status', '').strip()

    if query:
        sites_qs = sites_qs.filter(
            Q(name__icontains=query)
            | Q(client_name__icontains=query)
            | Q(site_code__icontains=query)
            | Q(location__icontains=query)
        )
    if status_filter in (WorkSite.STATUS_ACTIVE, WorkSite.STATUS_COMPLETED, WorkSite.STATUS_ON_HOLD):
        sites_qs = sites_qs.filter(status=status_filter)

    sites = list(sites_qs)
    unassigned_bills = list(
        Bill.objects.filter(work_site__isnull=True).prefetch_related(
            'abstract_items', 'measurement_sections__rows', 'steel_sections__rows'
        )
    )

    all_bills_qs = Bill.objects.prefetch_related(
        'abstract_items', 'measurement_sections__rows', 'steel_sections__rows'
    ).all()
    total_billed = sum((s.total_billed for s in sites), Decimal('0.00')) + sum(
        (b.grand_total for b in unassigned_bills), Decimal('0.00')
    )
    total_steel_kg = sum((s.total_steel_weight_kg for s in sites), Decimal('0')) + sum(
        (b.total_steel_weight_kg for b in unassigned_bills), Decimal('0')
    )
    total_bills_count = sum(s.bills.count() for s in sites) + len(unassigned_bills)
    total_quotations_count = SiteQuotation.objects.count()

    return render(
        request,
        'billing/dashboard.html',
        {
            'sites': sites,
            'unassigned_bills': unassigned_bills,
            'total_bills_count': total_bills_count,
            'total_quotations_count': total_quotations_count,
            'total_all_bills': all_bills_qs.count(),
            'total_billed': total_billed,
            'total_steel_kg': total_steel_kg,
            'query': query,
            'status_filter': status_filter,
            'status_choices': WorkSite.STATUS_CHOICES,
            'import_form': ExcelImportForm(),
            'company': CompanyProfile.get_default(),
            'new_inquiries_count': ClientInquiry.objects.filter(status=ClientInquiry.STATUS_NEW).count(),
        },
    )


@billing_login_required
def all_bills(request):
    bills = Bill.objects.select_related('work_site').prefetch_related(
        'abstract_items',
        'measurement_sections__rows',
        'steel_sections__rows',
    ).all()

    query = request.GET.get('q', '').strip()
    site_id = request.GET.get('site', '').strip()
    if query:
        bills = bills.filter(
            Q(client_name__icontains=query)
            | Q(building_name__icontains=query)
            | Q(bill_number__icontains=query)
            | Q(work_site__name__icontains=query)
        )
    if site_id:
        bills = bills.filter(work_site_id=site_id)

    bills_list = list(bills)
    total_billed = sum((b.grand_total for b in bills_list), Decimal('0.00'))
    return render(
        request,
        'billing/all_bills.html',
        {
            'bills': bills_list,
            'sites': WorkSite.objects.all(),
            'selected_site_id': site_id,
            'total_billed': total_billed,
            'query': query,
            'import_form': ExcelImportForm(),
            'company': CompanyProfile.get_default(),
        },
    )


@billing_login_required
def work_site_create(request):
    if request.method == 'POST':
        form = WorkSiteForm(request.POST)
        if form.is_valid():
            site = form.save()
            messages.success(request, f'Created Work Site "{site.name}".')
            return redirect('billing:work_site_detail', site_id=site.id)
    else:
        form = WorkSiteForm()
    return render(request, 'billing/work_site_form.html', {'form': form, 'is_edit': False})


@billing_login_required
def work_site_detail(request, site_id):
    site = get_object_or_404(
        WorkSite.objects.prefetch_related(
            'bills__abstract_items',
            'bills__measurement_sections__rows',
            'bills__steel_sections__rows',
            'quotations__items',
        ),
        id=site_id,
    )
    bills = list(site.bills.all())
    quotations = list(site.quotations.all())
    import_form = ExcelImportForm(initial={'work_site': site})
    return render(
        request,
        'billing/work_site_detail.html',
        {
            'site': site,
            'bills': bills,
            'quotations': quotations,
            'import_form': import_form,
            'suggested_bill_no': site.suggest_next_bill_number(),
            'suggested_quotation_no': site.suggest_next_quotation_number(),
        },
    )


@billing_login_required
def work_site_edit(request, site_id):
    site = get_object_or_404(WorkSite, id=site_id)
    if request.method == 'POST':
        form = WorkSiteForm(request.POST, instance=site)
        if form.is_valid():
            form.save()
            messages.success(request, f'Updated Work Site "{site.name}".')
            return redirect('billing:work_site_detail', site_id=site.id)
    else:
        form = WorkSiteForm(instance=site)
    return render(request, 'billing/work_site_form.html', {'form': form, 'site': site, 'is_edit': True})


@billing_login_required
@require_POST
def work_site_delete(request, site_id):
    site = get_object_or_404(WorkSite, id=site_id)
    name = site.name
    site.delete()
    messages.success(request, f'Deleted Work Site "{name}" (its bills were preserved as unassigned).')
    return redirect('billing:dashboard')


@billing_login_required
def company_settings(request):
    profile = CompanyProfile.get_default()
    if request.method == 'POST':
        form = CompanyProfileForm(request.POST, instance=profile)
        if form.is_valid():
            form.save()
            messages.success(request, 'Company profile updated.')
            return redirect('billing:dashboard')
    else:
        form = CompanyProfileForm(instance=profile)
    return render(request, 'billing/company_settings.html', {'form': form, 'profile': profile})


@billing_login_required
def next_bill_number_api(request):
    """Return dynamic site+year RA bill number and site defaults for the bill form."""
    site_id = request.GET.get('site', '').strip()
    date_str = request.GET.get('date', '').strip()
    building = request.GET.get('building', '').strip()
    client = request.GET.get('client', '').strip()

    bill_date = timezone.localdate()
    if date_str:
        try:
            bill_date = timezone.datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            pass

    site = WorkSite.objects.filter(id=site_id).first() if site_id else None
    suggested = WorkSite.suggest_bill_number(
        work_site=site,
        building_name=building,
        client_name=client,
        bill_date=bill_date,
    )
    payload = {'bill_number': suggested}
    if site is not None:
        payload['site'] = {
            'client_name': site.client_name,
            'building_name': site.name,
            'sgst_rate': f'{site.default_sgst_rate:.2f}',
            'cgst_rate': f'{site.default_cgst_rate:.2f}',
        }
    return JsonResponse(payload)


@billing_login_required
def bill_create(request, site_id=None):
    profile = CompanyProfile.get_default()
    site = get_object_or_404(WorkSite, id=site_id) if site_id else None
    if site is None and request.GET.get('site'):
        site = WorkSite.objects.filter(id=request.GET.get('site')).first()

    today = timezone.localdate()
    initial = {
        'contractor_name': profile.name,
        'contractor_tagline': profile.tagline,
        'contractor_address': profile.address,
        'contractor_phone': profile.phone,
        'contractor_email': profile.email,
        'contractor_gstin': profile.gstin,
        'bill_date': today,
        'bill_number': WorkSite.suggest_bill_number(work_site=site, bill_date=today),
    }
    if site:
        initial.update({
            'work_site': site.id,
            'client_name': site.client_name,
            'building_name': site.name,
            'sgst_rate': site.default_sgst_rate,
            'cgst_rate': site.default_cgst_rate,
        })

    if request.method == 'POST':
        form = BillForm(request.POST)
        if form.is_valid():
            bill = form.save(commit=False)
            if bill.work_site is None:
                bill.work_site = WorkSite.get_or_create_for_names(bill.client_name, bill.building_name)
            if not (bill.bill_number or '').strip():
                bill.bill_number = bill.work_site.suggest_next_bill_number(bill_date=bill.bill_date)
            bill.save()
            messages.success(request, f'Created {bill}.')
            return redirect('billing:bill_detail', bill_id=bill.id)
    else:
        form = BillForm(initial=initial)
    return render(request, 'billing/bill_form.html', {'form': form, 'is_edit': False, 'site': site})


@billing_login_required
def bill_edit(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    if request.method == 'POST':
        form = BillForm(request.POST, instance=bill)
        if form.is_valid():
            edited = form.save(commit=False)
            if edited.work_site is None:
                edited.work_site = WorkSite.get_or_create_for_names(edited.client_name, edited.building_name)
            if not (edited.bill_number or '').strip():
                edited.bill_number = edited.work_site.suggest_next_bill_number(bill_date=edited.bill_date)
            edited.save()
            messages.success(request, 'Bill header & GST settings updated.')
            return redirect('billing:bill_detail', bill_id=bill.id)
    else:
        form = BillForm(instance=bill)
    return render(request, 'billing/bill_form.html', {'form': form, 'bill': bill, 'is_edit': True})


@billing_login_required
@require_POST
def bill_import_excel(request):
    form = ExcelImportForm(request.POST, request.FILES)
    if not form.is_valid():
        for errs in form.errors.values():
            for e in errs:
                messages.error(request, e)
        return redirect('billing:dashboard')
    try:
        target_site = form.cleaned_data.get('work_site')
        with transaction.atomic():
            bill = import_bill_from_workbook(request.FILES['excel_file'], work_site=target_site)
        messages.success(request, f'Imported Excel bill: {bill} (Site: {bill.work_site})')
        return redirect('billing:bill_detail', bill_id=bill.id)
    except Exception as exc:
        messages.error(request, f'Could not import Excel file: {exc}')
        return redirect('billing:dashboard')


@billing_login_required
@require_POST
def bill_load_reference(request):
    ref_path = Path(settings.BASE_DIR) / 'AQ_RA_2.xlsx'
    if not ref_path.exists():
        messages.error(request, 'Reference file AQ_RA_2.xlsx not found.')
        return redirect('billing:dashboard')
    with transaction.atomic():
        with ref_path.open('rb') as f:
            bill = import_bill_from_workbook(f)
    messages.success(request, f'Loaded reference bill from AQ_RA_2.xlsx as #{bill.id}.')
    return redirect('billing:bill_detail', bill_id=bill.id)


@billing_login_required
@require_POST
def bill_duplicate(request, bill_id):
    source = get_object_or_404(Bill, id=bill_id)
    today = timezone.localdate()
    if source.work_site is not None:
        next_bill_number = source.work_site.suggest_next_bill_number(bill_date=today)
    else:
        match = re.search(r'(\d+)\s*$', source.bill_number)
        if match:
            next_num = int(match.group(1)) + 1
            next_bill_number = f'{source.bill_number[:match.start()]}{next_num}'
        else:
            next_bill_number = f'{source.bill_number} (Copy)'

    with transaction.atomic():
        new_bill = Bill.objects.create(
            work_site=source.work_site,
            contractor_name=source.contractor_name,
            contractor_tagline=source.contractor_tagline,
            contractor_address=source.contractor_address,
            contractor_phone=source.contractor_phone,
            contractor_email=source.contractor_email,
            contractor_gstin=source.contractor_gstin,
            client_name=source.client_name,
            building_name=source.building_name,
            bill_number=next_bill_number,
            sgst_rate=source.sgst_rate,
            cgst_rate=source.cgst_rate,
            apply_tds=source.apply_tds,
            notes=source.notes,
        )

        m_sec_map = {}
        for sec in source.measurement_sections.prefetch_related('rows').all():
            new_sec = MeasurementSection.objects.create(
                bill=new_bill,
                serial_no=sec.serial_no,
                title=sec.title,
                order=sec.order,
            )
            m_sec_map[sec.id] = new_sec
            for row in sec.rows.all():
                MeasurementRow.objects.create(
                    section=new_sec,
                    serial_no=row.serial_no,
                    particulars=row.particulars,
                    nos_1=row.nos_1,
                    nos_2=row.nos_2,
                    length=row.length,
                    breadth=row.breadth,
                    height=row.height,
                    remark=row.remark,
                    order=row.order,
                )

        s_sec_map = {}
        for sec in source.steel_sections.prefetch_related('rows').all():
            new_sec = SteelSection.objects.create(
                bill=new_bill,
                serial_no=sec.serial_no,
                title=sec.title,
                order=sec.order,
            )
            s_sec_map[sec.id] = new_sec
            for row in sec.rows.all():
                SteelRow.objects.create(
                    section=new_sec,
                    serial_no=row.serial_no,
                    description=row.description,
                    diameter=row.diameter,
                    calc_nos=row.calc_nos,
                    shape=row.shape,
                    no_of_bars=row.no_of_bars,
                    cutting_length=row.cutting_length,
                    order=row.order,
                )

        for item in source.abstract_items.all():
            AbstractItem.objects.create(
                bill=new_bill,
                serial_no=item.serial_no,
                description=item.description,
                unit=item.unit,
                source_type=item.source_type,
                measurement_section=m_sec_map.get(item.measurement_section_id),
                steel_section=s_sec_map.get(item.steel_section_id),
                round_quantity=item.round_quantity,
                manual_quantity=item.manual_quantity,
                rate=item.rate,
                remark=item.remark,
                order=item.order,
            )

    messages.success(request, f'Duplicated bill as "{new_bill.bill_number}".')
    return redirect('billing:bill_detail', bill_id=new_bill.id)


@billing_login_required
@require_POST
def bill_delete(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    site_id = bill.work_site_id
    label = str(bill)
    bill.delete()
    messages.success(request, f'Deleted {label}.')
    if site_id and request.POST.get('next') == 'site':
        return redirect('billing:work_site_detail', site_id=site_id)
    return redirect('billing:dashboard')


@billing_login_required
def bill_detail(request, bill_id):
    bill = get_object_or_404(
        Bill.objects.prefetch_related(
            'abstract_items__measurement_section',
            'abstract_items__steel_section',
            'measurement_sections__rows',
            'steel_sections__rows',
        ),
        id=bill_id,
    )
    active_tab = request.GET.get('tab', 'abstract')
    if active_tab not in ('abstract', 'measurement', 'sariya'):
        active_tab = 'abstract'

    return render(
        request,
        'billing/bill_detail.html',
        {
            'bill': bill,
            'active_tab': active_tab,
            'steel_diameters': STEEL_DIAMETERS,
            'source_choices': AbstractItem.SOURCE_CHOICES,
            'copied_measurement_section': request.session.get('copied_measurement_section'),
        },
    )


@billing_login_required
def bill_export_excel(request, bill_id):
    bill = get_object_or_404(
        Bill.objects.prefetch_related(
            'abstract_items',
            'measurement_sections__rows',
            'steel_sections__rows',
        ),
        id=bill_id,
    )
    wb = export_bill_to_workbook(bill, paper_size=request.GET.get('paper', 'a4'))
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    safe_name = re.sub(r'[^A-Za-z0-9._-]+', '_', f'{bill.client_name}_{bill.building_name}_{bill.bill_number}').strip('_')
    response = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{safe_name}.xlsx"'
    return response


@billing_login_required
def bill_print(request, bill_id):
    bill = get_object_or_404(
        Bill.objects.prefetch_related(
            'abstract_items',
            'measurement_sections__rows',
            'steel_sections__rows',
        ),
        id=bill_id,
    )
    sheets = request.GET.get('sheets', 'all')
    if sheets not in ('all', 'abstract', 'measurement', 'sariya'):
        sheets = 'all'
    paper = request.GET.get('paper', 'a4').lower()
    if paper not in ('a4', 'letter'):
        paper = 'a4'
    letterpad = request.GET.get('letterpad', '0') == '1'
    return render(
        request,
        'billing/bill_print.html',
        {
            'bill': bill,
            'sheets': sheets,
            'paper': paper,
            'letterpad': letterpad,
            'steel_diameters': STEEL_DIAMETERS,
        },
    )


# ----------------- ABSTRACT ITEMS -----------------

@billing_login_required
@require_POST
def bill_toggle_tds(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    data = _payload(request)
    if 'apply_tds' in data:
        val = data.get('apply_tds')
        if isinstance(val, bool):
            bill.apply_tds = val
        else:
            bill.apply_tds = str(val).strip().lower() in ('1', 'true', 'yes', 'on')
    else:
        bill.apply_tds = not bill.apply_tds
    bill.save(update_fields=['apply_tds', 'updated_at'])

    if _is_ajax(request):
        return JsonResponse({'ok': True, 'summary': _bill_summary_dict(bill)})
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


@billing_login_required
@require_POST
def abstract_item_add(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    data = _payload(request)
    next_order = (bill.abstract_items.count() or 0) + 1
    source_type = data.get('source_type') or AbstractItem.SOURCE_MANUAL

    m_sec = None
    if data.get('measurement_section'):
        m_sec = MeasurementSection.objects.filter(id=data.get('measurement_section'), bill=bill).first()
    s_sec = None
    if data.get('steel_section'):
        s_sec = SteelSection.objects.filter(id=data.get('steel_section'), bill=bill).first()

    item = AbstractItem.objects.create(
        bill=bill,
        serial_no=(data.get('serial_no') or '').strip(),
        description=(data.get('description') or 'New Work Item').strip(),
        unit=(data.get('unit') or '').strip(),
        source_type=source_type,
        measurement_section=m_sec,
        steel_section=s_sec,
        round_quantity=str(data.get('round_quantity', 'true')).lower() in ('1', 'true', 'yes', 'on'),
        manual_quantity=_dec(data.get('manual_quantity'), Decimal('0')),
        rate=_dec(data.get('rate'), Decimal('0')),
        remark=(data.get('remark') or '').strip(),
        order=next_order,
    )
    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'item': {
                'id': item.id,
                'quantity': f'{item.quantity:.2f}',
                'amount': f'{item.amount:.2f}',
            },
            'summary': _bill_summary_dict(bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


@billing_login_required
@require_POST
def abstract_item_update(request, item_id):
    item = get_object_or_404(AbstractItem, id=item_id)
    data = _payload(request)

    if 'serial_no' in data:
        item.serial_no = str(data.get('serial_no') or '').strip()
    if 'description' in data:
        item.description = str(data.get('description') or '').strip() or item.description
    if 'unit' in data:
        item.unit = str(data.get('unit') or '').strip()
    if 'source_type' in data:
        item.source_type = data.get('source_type') or AbstractItem.SOURCE_MANUAL
    if 'measurement_section' in data:
        ms_id = data.get('measurement_section')
        item.measurement_section = (
            MeasurementSection.objects.filter(id=ms_id, bill=item.bill).first() if ms_id else None
        )
    if 'steel_section' in data:
        ss_id = data.get('steel_section')
        item.steel_section = (
            SteelSection.objects.filter(id=ss_id, bill=item.bill).first() if ss_id else None
        )
    if 'round_quantity' in data:
        item.round_quantity = str(data.get('round_quantity')).lower() in ('1', 'true', 'yes', 'on')
    if 'manual_quantity' in data:
        item.manual_quantity = _dec(data.get('manual_quantity'), Decimal('0'))
    if 'rate' in data:
        item.rate = _dec(data.get('rate'), Decimal('0'))
    if 'remark' in data:
        item.remark = str(data.get('remark') or '').strip()
    item.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'item': {
                'id': item.id,
                'quantity': f'{item.quantity:.2f}',
                'amount': f'{item.amount:.2f}',
            },
            'summary': _bill_summary_dict(item.bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[item.bill_id])}?tab=abstract")


@billing_login_required
@require_POST
def abstract_item_delete(request, item_id):
    item = get_object_or_404(AbstractItem, id=item_id)
    bill = item.bill
    item.delete()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'summary': _bill_summary_dict(bill)})
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


# ----------------- MEASUREMENT SECTIONS & ROWS -----------------

@billing_login_required
@require_POST
def measurement_section_add(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    data = _payload(request)
    next_num = (bill.measurement_sections.count() or 0) + 1
    title = (data.get('title') or f'Section {next_num}').strip()
    sec = MeasurementSection.objects.create(
        bill=bill,
        serial_no=int(data.get('serial_no') or next_num),
        title=title,
        order=next_num,
    )
    MeasurementRow.objects.create(
        section=sec,
        particulars=title,
        nos_1=Decimal('1'),
        nos_2=Decimal('1'),
        order=1,
    )
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_section_update(request, section_id):
    sec = get_object_or_404(MeasurementSection, id=section_id)
    data = _payload(request)
    if 'title' in data and str(data.get('title')).strip():
        sec.title = str(data.get('title')).strip()
    if 'serial_no' in data and str(data.get('serial_no')).strip():
        try:
            sec.serial_no = int(data.get('serial_no'))
        except ValueError:
            pass
    sec.save()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'title': sec.title})
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_section_copy(request, section_id):
    sec = get_object_or_404(MeasurementSection.objects.prefetch_related('rows'), id=section_id)
    rows_data = [
        {
            'serial_no': row.serial_no,
            'particulars': row.particulars,
            'nos_1': str(row.nos_1) if row.nos_1 is not None else None,
            'nos_2': str(row.nos_2) if row.nos_2 is not None else None,
            'length': str(row.length) if row.length is not None else None,
            'breadth': str(row.breadth) if row.breadth is not None else None,
            'height': str(row.height) if row.height is not None else None,
            'remark': row.remark,
            'order': row.order,
        }
        for row in sec.rows.all()
    ]
    request.session['copied_measurement_section'] = {
        'title': sec.title,
        'rows': rows_data,
    }
    messages.success(
        request,
        f'Copied "{sec.title}" ({len(rows_data)} row{"s" if len(rows_data) != 1 else ""}). Click "Paste Section" to insert a copy here or in another bill.',
    )
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_section_paste(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    copied = request.session.get('copied_measurement_section')
    if not copied:
        messages.warning(request, 'No measurement section copied yet. Click "Copy Section" on any section first.')
        return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=measurement")

    base_title = (copied.get('title') or 'Copied Section').strip()
    existing_titles = set(bill.measurement_sections.values_list('title', flat=True))
    title = base_title
    if title in existing_titles:
        title = f'{base_title} (Copy)'
        idx = 2
        while title in existing_titles:
            title = f'{base_title} (Copy {idx})'
            idx += 1

    last_sec = bill.measurement_sections.order_by('-order', '-serial_no', '-id').first()
    next_serial = (last_sec.serial_no + 1) if last_sec else 1
    next_order = (last_sec.order + 1) if last_sec else 1

    rows_data = copied.get('rows', [])
    with transaction.atomic():
        new_sec = MeasurementSection.objects.create(
            bill=bill,
            serial_no=next_serial,
            title=title,
            order=next_order,
        )
        for idx, rdata in enumerate(rows_data, start=1):
            MeasurementRow.objects.create(
                section=new_sec,
                serial_no=rdata.get('serial_no', ''),
                particulars=rdata.get('particulars', ''),
                nos_1=_dec(rdata.get('nos_1'), None),
                nos_2=_dec(rdata.get('nos_2'), None),
                length=_dec(rdata.get('length'), None),
                breadth=_dec(rdata.get('breadth'), None),
                height=_dec(rdata.get('height'), None),
                remark=rdata.get('remark', ''),
                order=rdata.get('order') or idx,
            )

    messages.success(
        request,
        f'Pasted "{new_sec.title}" ({len(rows_data)} row{"s" if len(rows_data) != 1 else ""}).',
    )
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_section_delete(request, section_id):
    sec = get_object_or_404(MeasurementSection, id=section_id)
    bill_id = sec.bill_id
    sec.delete()
    return redirect(f"{reverse('billing:bill_detail', args=[bill_id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_section_send_to_abstract(request, section_id):
    sec = get_object_or_404(MeasurementSection, id=section_id)
    bill = sec.bill
    existing = bill.abstract_items.filter(measurement_section=sec).first()
    if existing:
        existing.source_type = AbstractItem.SOURCE_MEASUREMENT
        existing.save()
        messages.info(request, f'Abstract item "{existing.description}" is already linked to "{sec.title}".')
    else:
        next_order = (bill.abstract_items.count() or 0) + 1
        AbstractItem.objects.create(
            bill=bill,
            serial_no=str(next_order),
            description=sec.title,
            unit='Sq.ft',
            source_type=AbstractItem.SOURCE_MEASUREMENT,
            measurement_section=sec,
            round_quantity=True,
            rate=Decimal('0'),
            order=next_order,
        )
        messages.success(request, f'Added "{sec.title}" to Abstract Sheet (linked live).')
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


@billing_login_required
@require_POST
def measurement_row_add(request, section_id):
    sec = get_object_or_404(MeasurementSection, id=section_id)
    data = _payload(request)
    next_order = (sec.rows.count() or 0) + 1
    row = MeasurementRow.objects.create(
        section=sec,
        serial_no=(data.get('serial_no') or '').strip(),
        particulars=(data.get('particulars') or '').strip(),
        nos_1=_dec(data.get('nos_1'), Decimal('1')),
        nos_2=_dec(data.get('nos_2'), Decimal('1')),
        length=_dec(data.get('length'), None),
        breadth=_dec(data.get('breadth'), None),
        height=_dec(data.get('height'), None),
        remark=(data.get('remark') or '').strip(),
        order=next_order,
    )
    if _is_ajax(request):
        from .templatetags.billing_extras import clean_num

        return JsonResponse({
            'ok': True,
            'row': {
                'id': row.id,
                'serial_no': row.serial_no,
                'particulars': row.particulars,
                'nos_1': clean_num(row.nos_1),
                'nos_2': clean_num(row.nos_2),
                'length': clean_num(row.length),
                'breadth': clean_num(row.breadth),
                'height': clean_num(row.height),
                'quantity': f'{row.quantity:.2f}',
                'remark': row.remark,
                'update_url': reverse('billing:measurement_row_update', args=[row.id]),
                'delete_url': reverse('billing:measurement_row_delete', args=[row.id]),
            },
            'section_total': f'{sec.total_quantity:.2f}',
            'summary': _bill_summary_dict(sec.bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_row_update(request, row_id):
    row = get_object_or_404(MeasurementRow, id=row_id)
    data = _payload(request)

    if 'serial_no' in data:
        row.serial_no = str(data.get('serial_no') or '').strip()
    if 'particulars' in data:
        row.particulars = str(data.get('particulars') or '').strip()
    if 'nos_1' in data:
        row.nos_1 = _dec(data.get('nos_1'), None)
    if 'nos_2' in data:
        row.nos_2 = _dec(data.get('nos_2'), None)
    if 'length' in data:
        row.length = _dec(data.get('length'), None)
    if 'breadth' in data:
        row.breadth = _dec(data.get('breadth'), None)
    if 'height' in data:
        row.height = _dec(data.get('height'), None)
    if 'remark' in data:
        row.remark = str(data.get('remark') or '').strip()
    row.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'row': {'id': row.id, 'quantity': f'{row.quantity:.2f}'},
            'section_total': f'{row.section.total_quantity:.2f}',
            'summary': _bill_summary_dict(row.section.bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[row.section.bill_id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_row_delete(request, row_id):
    row = get_object_or_404(MeasurementRow, id=row_id)
    sec = row.section
    bill = sec.bill
    row.delete()
    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'section_total': f'{sec.total_quantity:.2f}',
            'summary': _bill_summary_dict(bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=measurement")


# ----------------- SARIYA (STEEL) SECTIONS & ROWS -----------------

@billing_login_required
@require_POST
def steel_section_add(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    data = _payload(request)
    next_num = (bill.steel_sections.count() or 0) + 1
    title = (data.get('title') or f'Steel Section {next_num}').strip()
    SteelSection.objects.create(
        bill=bill,
        serial_no=int(data.get('serial_no') or next_num),
        title=title,
        order=next_num,
    )
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_update(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    data = _payload(request)
    if 'title' in data and str(data.get('title')).strip():
        sec.title = str(data.get('title')).strip()
    if 'serial_no' in data and str(data.get('serial_no')).strip():
        try:
            sec.serial_no = int(data.get('serial_no'))
        except ValueError:
            pass
    sec.save()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'title': sec.title})
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_delete(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    bill_id = sec.bill_id
    sec.delete()
    return redirect(f"{reverse('billing:bill_detail', args=[bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_send_to_abstract(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    bill = sec.bill
    unit = (request.POST.get('unit') or 'Kg').strip()
    source_type = AbstractItem.SOURCE_SARIYA_MT if unit.upper() == 'MT' else AbstractItem.SOURCE_SARIYA_KG
    next_order = (bill.abstract_items.count() or 0) + 1
    AbstractItem.objects.create(
        bill=bill,
        serial_no=str(next_order),
        description=f'Steel Work — {sec.title}',
        unit=unit,
        source_type=source_type,
        steel_section=sec,
        round_quantity=True,
        rate=Decimal('0'),
        order=next_order,
    )
    messages.success(request, f'Added "Steel Work — {sec.title}" ({unit}) to Abstract Sheet.')
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


@billing_login_required
@require_POST
def steel_row_add(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    data = _payload(request)
    next_order = (sec.rows.count() or 0) + 1
    calc_nos = str(data.get('calc_nos') or '').strip()
    no_of_bars = _dec(data.get('no_of_bars'), None)
    if no_of_bars is None and calc_nos:
        no_of_bars = parse_calc_nos(calc_nos) or Decimal('0')
    if no_of_bars is None:
        no_of_bars = Decimal('0')

    dia = int(data.get('diameter') or 10)
    if dia not in STEEL_DIAMETERS:
        dia = 10

    row = SteelRow.objects.create(
        section=sec,
        serial_no=(data.get('serial_no') or '').strip(),
        description=(data.get('description') or '').strip(),
        diameter=dia,
        calc_nos=calc_nos,
        shape=(data.get('shape') or '').strip(),
        no_of_bars=no_of_bars,
        cutting_length=_dec(data.get('cutting_length'), Decimal('0')),
        order=next_order,
    )
    if _is_ajax(request):
        return JsonResponse(_steel_row_json(row))
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_row_update(request, row_id):
    row = get_object_or_404(SteelRow, id=row_id)
    data = _payload(request)

    if 'serial_no' in data:
        row.serial_no = str(data.get('serial_no') or '').strip()
    if 'description' in data:
        row.description = str(data.get('description') or '').strip()
    if 'diameter' in data:
        try:
            d = int(data.get('diameter'))
            if d in STEEL_DIAMETERS:
                row.diameter = d
        except (ValueError, TypeError):
            pass
    if 'calc_nos' in data:
        row.calc_nos = str(data.get('calc_nos') or '').strip()
        if 'no_of_bars' not in data:
            parsed = parse_calc_nos(row.calc_nos)
            if parsed is not None:
                row.no_of_bars = parsed
    if 'no_of_bars' in data:
        row.no_of_bars = _dec(data.get('no_of_bars'), Decimal('0'))
    if 'shape' in data:
        row.shape = str(data.get('shape') or '').strip()
    if 'cutting_length' in data:
        row.cutting_length = _dec(data.get('cutting_length'), Decimal('0'))
    row.save()

    if _is_ajax(request):
        return JsonResponse(_steel_row_json(row))
    return redirect(f"{reverse('billing:bill_detail', args=[row.section.bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_row_delete(request, row_id):
    row = get_object_or_404(SteelRow, id=row_id)
    sec = row.section
    bill = sec.bill
    row.delete()
    if _is_ajax(request):
        sec_weights = sec.weights_by_dia
        return JsonResponse({
            'ok': True,
            'section_weights': {str(d): f'{sec_weights[d]:.2f}' for d in STEEL_DIAMETERS},
            'section_total': f'{sec.total_weight:.2f}',
            'bill_weights': {str(d): f'{bill.steel_weights_by_dia[d]:.2f}' for d in STEEL_DIAMETERS},
            'summary': _bill_summary_dict(bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=sariya")


def _steel_row_json(row: SteelRow) -> dict:
    sec = row.section
    bill = sec.bill
    row_weights = row.weights_by_dia
    sec_weights = sec.weights_by_dia
    bill_weights = bill.steel_weights_by_dia
    return {
        'ok': True,
        'row': {
            'id': row.id,
            'no_of_bars': f'{row.no_of_bars:g}',
            'total_cutting_length': f'{row.total_cutting_length:.2f}',
            'weights': {str(d): f'{row_weights[d]:.2f}' if row_weights[d] else '' for d in STEEL_DIAMETERS},
        },
        'section_weights': {str(d): f'{sec_weights[d]:.2f}' for d in STEEL_DIAMETERS},
        'section_total': f'{sec.total_weight:.2f}',
        'bill_weights': {str(d): f'{bill_weights[d]:.2f}' for d in STEEL_DIAMETERS},
        'summary': _bill_summary_dict(bill),
    }


@billing_login_required
def user_list(request):
    if not request.user.is_staff:
        return HttpResponseForbidden('Staff access required to manage users.')

    User = get_user_model()
    if request.method == 'POST':
        form = UserCreationForm(request.POST)
        if form.is_valid():
            new_user = form.save(commit=False)
            new_user.is_staff = request.POST.get('is_staff') == 'on'
            new_user.save()
            messages.success(request, f'Created user "{new_user.username}".')
            return redirect('billing:user_list')
    else:
        form = UserCreationForm()

    users = User.objects.all().order_by('-is_staff', 'username')
    return render(request, 'billing/user_list.html', {'users': users, 'form': form})


@billing_login_required
@require_POST
def user_toggle_active(request, user_id):
    if not request.user.is_staff:
        return HttpResponseForbidden('Staff access required to manage users.')

    User = get_user_model()
    target = get_object_or_404(User, id=user_id)
    if target.id == request.user.id:
        messages.error(request, 'You cannot deactivate your own active account.')
        return redirect('billing:user_list')

    target.is_active = not target.is_active
    target.save(update_fields=['is_active'])
    state = 'activated' if target.is_active else 'deactivated'
    messages.success(request, f'User "{target.username}" {state}.')
    return redirect('billing:user_list')


@billing_login_required
def public_site_manager(request):
    """Manage client inquiries, featured portfolio projects, and customer reviews."""
    inquiries = ClientInquiry.objects.all()
    projects = ShowcaseProject.objects.all()
    reviews = ClientReview.objects.all()
    return render(
        request,
        'billing/public_site_manager.html',
        {
            'inquiries': inquiries,
            'new_inquiries_count': inquiries.filter(status=ClientInquiry.STATUS_NEW).count(),
            'status_choices': ClientInquiry.STATUS_CHOICES,
            'projects': projects,
            'reviews': reviews,
            'project_form': ShowcaseProjectForm(),
            'review_form': ClientReviewForm(),
            'company': CompanyProfile.get_default(),
        },
    )


@billing_login_required
@require_POST
def inquiry_update_status(request, inquiry_id):
    inquiry = get_object_or_404(ClientInquiry, id=inquiry_id)
    status = request.POST.get('status', '')
    valid_statuses = {choice[0] for choice in ClientInquiry.STATUS_CHOICES}
    if status in valid_statuses:
        inquiry.status = status
        inquiry.save(update_fields=['status'])
        messages.success(request, f'Updated inquiry from "{inquiry.name}" to {inquiry.get_status_display()}.')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def inquiry_delete(request, inquiry_id):
    inquiry = get_object_or_404(ClientInquiry, id=inquiry_id)
    name = inquiry.name
    inquiry.delete()
    messages.success(request, f'Deleted inquiry from "{name}".')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def showcase_project_add(request):
    form = ShowcaseProjectForm(request.POST)
    if form.is_valid():
        project = form.save()
        messages.success(request, f'Added featured project "{project.title}".')
    else:
        messages.error(request, 'Could not add project. Please check required fields.')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def showcase_project_delete(request, project_id):
    project = get_object_or_404(ShowcaseProject, id=project_id)
    title = project.title
    project.delete()
    messages.success(request, f'Removed project "{title}".')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def client_review_add(request):
    form = ClientReviewForm(request.POST)
    if form.is_valid():
        review = form.save()
        messages.success(request, f'Added review from "{review.client_name}".')
    else:
        messages.error(request, 'Could not add review. Please check required fields.')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def client_review_delete(request, review_id):
    review = get_object_or_404(ClientReview, id=review_id)
    name = review.client_name
    review.delete()
    messages.success(request, f'Removed review from "{name}".')
    return redirect('billing:public_site_manager')


# ----------------- RATE LIST MASTER & SITE QUOTATIONS -----------------

def _quotation_summary_dict(quotation: SiteQuotation) -> dict:
    return {
        'subtotal_amount': f'{quotation.subtotal_amount:.2f}',
        'sgst_amount': f'{quotation.sgst_amount:.2f}',
        'cgst_amount': f'{quotation.cgst_amount:.2f}',
        'grand_total': f'{quotation.grand_total:.2f}',
        'include_gst_in_total': quotation.include_gst_in_total,
        'quotation_mode': quotation.quotation_mode,
        'status': quotation.status,
    }


def _populate_quotation_from_rate_list(quotation: SiteQuotation, only_missing: bool = False) -> int:
    """Append active RateListItem entries into a SiteQuotation."""
    existing_ids = set()
    if only_missing:
        existing_ids = set(
            quotation.items.filter(rate_list_item__isnull=False).values_list('rate_list_item_id', flat=True)
        )

    next_order = (quotation.items.count() or 0) + 1
    added = 0
    for r_item in RateListItem.objects.filter(is_active=True):
        if only_missing and r_item.id in existing_ids:
            continue
        QuotationItem.objects.create(
            quotation=quotation,
            rate_list_item=r_item,
            serial_no=r_item.serial_no or str(next_order),
            description=r_item.description,
            unit=r_item.unit,
            base_rate=r_item.rate,
            extra_height_slabs=0,
            rate=r_item.rate,
            quantity=None,
            remark='',
            order=next_order,
        )
        next_order += 1
        added += 1
    return added


@billing_login_required
def rate_list_manager(request):
    """View and manage the 2026 Reference Rate List (RATE_LIST_2026.xlsm)."""
    if request.method == 'POST':
        form = RateListItemForm(request.POST)
        if form.is_valid():
            item = form.save(commit=False)
            if not item.order:
                item.order = (RateListItem.objects.count() or 0) + 1
            if not item.serial_no:
                item.serial_no = str(item.order)
            item.save()
            messages.success(request, f'Added rate item "{item.description}".')
            return redirect('billing:rate_list_manager')
        messages.error(request, 'Please check the rate item fields.')
    else:
        form = RateListItemForm(initial={
            'serial_no': str((RateListItem.objects.count() or 0) + 1),
            'supports_height_escalation': True,
            'is_active': True,
            'order': (RateListItem.objects.count() or 0) + 1,
        })

    items = list(RateListItem.objects.all())
    ref_exists = (Path(settings.BASE_DIR) / 'RATE_LIST_2026.xlsm').exists()
    return render(
        request,
        'billing/rate_list.html',
        {
            'items': items,
            'form': form,
            'ref_exists': ref_exists,
            'default_terms': DEFAULT_QUOTATION_TERMS,
        },
    )


@billing_login_required
@require_POST
def rate_list_sync(request):
    ref_path = Path(settings.BASE_DIR) / 'RATE_LIST_2026.xlsm'
    count = sync_rate_list_from_reference(ref_path)
    src_label = 'RATE_LIST_2026.xlsm' if ref_path.exists() else 'default 2026 rate table'
    messages.success(request, f'Synced {count} standard rate items from {src_label}.')
    return redirect('billing:rate_list_manager')


@billing_login_required
@require_POST
def rate_list_item_update(request, item_id):
    item = get_object_or_404(RateListItem, id=item_id)
    data = _payload(request)
    if 'serial_no' in data:
        item.serial_no = str(data.get('serial_no') or '').strip()
    if 'description' in data and str(data.get('description') or '').strip():
        item.description = str(data.get('description')).strip()
    if 'unit' in data:
        item.unit = str(data.get('unit') or '').strip()
    if 'rate' in data:
        item.rate = _dec(data.get('rate'), Decimal('0'))
    if 'supports_height_escalation' in data:
        val = data.get('supports_height_escalation')
        item.supports_height_escalation = val if isinstance(val, bool) else str(val).lower() in ('1', 'true', 'yes', 'on')
    if 'is_active' in data:
        val = data.get('is_active')
        item.is_active = val if isinstance(val, bool) else str(val).lower() in ('1', 'true', 'yes', 'on')
    item.save()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'rate': f'{item.rate:.2f}'})
    return redirect('billing:rate_list_manager')


@billing_login_required
@require_POST
def rate_list_item_delete(request, item_id):
    item = get_object_or_404(RateListItem, id=item_id)
    desc = item.description
    item.delete()
    messages.success(request, f'Removed "{desc}" from master rate list.')
    return redirect('billing:rate_list_manager')


@billing_login_required
def next_quotation_number_api(request):
    """Return dynamic site+year Quotation number and site defaults for the quotation form."""
    site_id = request.GET.get('site', '').strip()
    date_str = request.GET.get('date', '').strip()
    site_name = request.GET.get('site_name', '').strip()
    client = request.GET.get('client', '').strip()

    q_date = timezone.localdate()
    if date_str:
        try:
            q_date = timezone.datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            pass

    site = WorkSite.objects.filter(id=site_id).first() if site_id else None
    suggested = WorkSite.suggest_quotation_number(
        work_site=site,
        site_name=site_name,
        client_name=client,
        quotation_date=q_date,
    )
    payload = {'quotation_number': suggested}
    if site is not None:
        payload['site'] = {
            'client_name': site.client_name,
            'site_name': site.name,
            'site_location': site.location,
            'sgst_rate': f'{site.default_sgst_rate:.2f}',
            'cgst_rate': f'{site.default_cgst_rate:.2f}',
        }
    return JsonResponse(payload)


@billing_login_required
def quotation_list(request):
    quotations = SiteQuotation.objects.select_related('work_site', 'converted_bill').prefetch_related('items').all()

    query = request.GET.get('q', '').strip()
    site_id = request.GET.get('site', '').strip()
    status_filter = request.GET.get('status', '').strip()

    if query:
        quotations = quotations.filter(
            Q(client_name__icontains=query)
            | Q(site_name__icontains=query)
            | Q(quotation_number__icontains=query)
            | Q(subject__icontains=query)
            | Q(work_site__name__icontains=query)
        )
    if site_id:
        quotations = quotations.filter(work_site_id=site_id)
    if status_filter in {c[0] for c in SiteQuotation.STATUS_CHOICES}:
        quotations = quotations.filter(status=status_filter)

    q_list = list(quotations)
    return render(
        request,
        'billing/quotation_list.html',
        {
            'quotations': q_list,
            'sites': WorkSite.objects.all(),
            'selected_site_id': site_id,
            'status_filter': status_filter,
            'status_choices': SiteQuotation.STATUS_CHOICES,
            'query': query,
            'rate_items_count': RateListItem.objects.filter(is_active=True).count(),
        },
    )


@billing_login_required
def quotation_create(request, site_id=None):
    profile = CompanyProfile.get_default()
    site = get_object_or_404(WorkSite, id=site_id) if site_id else None
    if site is None and request.GET.get('site'):
        site = WorkSite.objects.filter(id=request.GET.get('site')).first()

    today = timezone.localdate()
    initial = {
        'contractor_name': profile.name,
        'contractor_tagline': profile.tagline,
        'contractor_address': profile.address,
        'contractor_phone': profile.phone,
        'contractor_email': profile.email,
        'contractor_gstin': profile.gstin or '22FRBPM1596N1ZE',
        'quotation_date': today,
        'valid_until': today + timedelta(days=30),
        'quotation_number': WorkSite.suggest_quotation_number(work_site=site, quotation_date=today),
        'terms_and_conditions': DEFAULT_QUOTATION_TERMS,
        'load_rate_list': True,
    }
    if site:
        initial.update({
            'work_site': site.id,
            'client_name': site.client_name,
            'site_name': site.name,
            'site_location': site.location,
            'sgst_rate': site.default_sgst_rate,
            'cgst_rate': site.default_cgst_rate,
        })

    if request.method == 'POST':
        form = SiteQuotationForm(request.POST, is_edit=False)
        if form.is_valid():
            with transaction.atomic():
                quotation = form.save(commit=False)
                quotation.quotation_mode = SiteQuotation.MODE_RATE_LIST
                if quotation.work_site is None:
                    quotation.work_site = WorkSite.get_or_create_for_names(
                        quotation.client_name, quotation.site_name
                    )
                    if quotation.site_location and not quotation.work_site.location:
                        quotation.work_site.location = quotation.site_location
                        quotation.work_site.save(update_fields=['location'])
                if site is not None:
                    quotation.sgst_rate = site.default_sgst_rate
                    quotation.cgst_rate = site.default_cgst_rate
                elif quotation.work_site is not None:
                    quotation.sgst_rate = quotation.work_site.default_sgst_rate
                    quotation.cgst_rate = quotation.work_site.default_cgst_rate
                if not (quotation.quotation_number or '').strip():
                    quotation.quotation_number = quotation.work_site.suggest_next_quotation_number(
                        quotation_date=quotation.quotation_date
                    )
                quotation.save()
                added = 0
                if form.cleaned_data.get('load_rate_list'):
                    added = _populate_quotation_from_rate_list(quotation)
            msg = f'Created Site Quotation {quotation.quotation_number}'
            if added:
                msg += f' with {added} items from 2026 Reference Rate List.'
            messages.success(request, msg)
            return redirect('billing:quotation_detail', quotation_id=quotation.id)
    else:
        form = SiteQuotationForm(initial=initial, is_edit=False)

    return render(
        request,
        'billing/quotation_form.html',
        {
            'form': form,
            'is_edit': False,
            'site': site,
            'rate_items_count': RateListItem.objects.filter(is_active=True).count(),
        },
    )


@billing_login_required
def quotation_edit(request, quotation_id):
    quotation = get_object_or_404(SiteQuotation, id=quotation_id)
    if request.method == 'POST':
        form = SiteQuotationForm(request.POST, instance=quotation, is_edit=True)
        if form.is_valid():
            edited = form.save(commit=False)
            if edited.work_site is None:
                edited.work_site = WorkSite.get_or_create_for_names(edited.client_name, edited.site_name)
            if not (edited.quotation_number or '').strip():
                edited.quotation_number = edited.work_site.suggest_next_quotation_number(
                    quotation_date=edited.quotation_date
                )
            edited.save()
            messages.success(request, 'Quotation header & GST settings updated.')
            return redirect('billing:quotation_detail', quotation_id=quotation.id)
    else:
        form = SiteQuotationForm(instance=quotation, is_edit=True)
    return render(
        request,
        'billing/quotation_form.html',
        {'form': form, 'quotation': quotation, 'is_edit': True},
    )


@billing_login_required
@require_POST
def quotation_delete(request, quotation_id):
    quotation = get_object_or_404(SiteQuotation, id=quotation_id)
    site_id = quotation.work_site_id
    label = str(quotation)
    quotation.delete()
    messages.success(request, f'Deleted quotation {label}.')
    if site_id and request.POST.get('next') == 'site':
        return redirect('billing:work_site_detail', site_id=site_id)
    return redirect('billing:quotation_list')


@billing_login_required
@require_POST
def quotation_duplicate(request, quotation_id):
    source = get_object_or_404(SiteQuotation, id=quotation_id)
    today = timezone.localdate()
    next_qno = (
        source.work_site.suggest_next_quotation_number(quotation_date=today)
        if source.work_site is not None
        else f'{source.quotation_number} (Copy)'
    )
    with transaction.atomic():
        dup = SiteQuotation.objects.create(
            work_site=source.work_site,
            contractor_name=source.contractor_name,
            contractor_tagline=source.contractor_tagline,
            contractor_address=source.contractor_address,
            contractor_phone=source.contractor_phone,
            contractor_email=source.contractor_email,
            contractor_gstin=source.contractor_gstin,
            client_name=source.client_name,
            site_name=source.site_name,
            site_location=source.site_location,
            quotation_number=next_qno,
            quotation_date=today,
            valid_until=today + timedelta(days=30),
            subject=source.subject,
            status=SiteQuotation.STATUS_DRAFT,
            quotation_mode=source.quotation_mode,
            sgst_rate=source.sgst_rate,
            cgst_rate=source.cgst_rate,
            include_gst_in_total=source.include_gst_in_total,
            terms_and_conditions=source.terms_and_conditions,
            notes=source.notes,
        )
        for item in source.items.all():
            QuotationItem.objects.create(
                quotation=dup,
                rate_list_item=item.rate_list_item,
                serial_no=item.serial_no,
                description=item.description,
                unit=item.unit,
                base_rate=item.base_rate,
                extra_height_slabs=item.extra_height_slabs,
                rate=item.rate,
                quantity=item.quantity,
                remark=item.remark,
                order=item.order,
            )
    messages.success(request, f'Duplicated quotation as "{dup.quotation_number}".')
    return redirect('billing:quotation_detail', quotation_id=dup.id)


@billing_login_required
def quotation_detail(request, quotation_id):
    quotation = get_object_or_404(
        SiteQuotation.objects.select_related('work_site', 'converted_bill').prefetch_related(
            'items__rate_list_item',
        ),
        id=quotation_id,
    )
    rate_list_items = list(RateListItem.objects.filter(is_active=True))
    return render(
        request,
        'billing/quotation_detail.html',
        {
            'quotation': quotation,
            'rate_list_items': rate_list_items,
            'status_choices': SiteQuotation.STATUS_CHOICES,
            'mode_choices': SiteQuotation.MODE_CHOICES,
            'height_choices': [
                (0, '± 3.00 m (Base Rate)'),
                (1, '± 6.00 m (+10%)'),
                (2, '± 9.00 m (+20%)'),
                (3, '± 12.00 m (+30%)'),
                (4, '± 15.00 m (+40%)'),
            ],
        },
    )


@billing_login_required
def quotation_print(request, quotation_id):
    quotation = get_object_or_404(
        SiteQuotation.objects.select_related('work_site').prefetch_related('items'),
        id=quotation_id,
    )
    paper = request.GET.get('paper', 'a4').lower()
    if paper not in ('a4', 'letter'):
        paper = 'a4'
    letterpad = request.GET.get('letterpad', '0') == '1'
    return render(
        request,
        'billing/quotation_print.html',
        {
            'quotation': quotation,
            'paper': paper,
            'letterpad': letterpad,
        },
    )


@billing_login_required
def quotation_export_excel(request, quotation_id):
    quotation = get_object_or_404(
        SiteQuotation.objects.prefetch_related('items'),
        id=quotation_id,
    )
    wb = export_quotation_to_workbook(quotation, paper_size=request.GET.get('paper', 'a4'))
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    safe_name = re.sub(
        r'[^A-Za-z0-9._-]+',
        '_',
        f'{quotation.client_name}_{quotation.site_name}_{quotation.quotation_number}',
    ).strip('_')
    response = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = f'attachment; filename="{safe_name}.xlsx"'
    return response


@billing_login_required
@require_POST
def quotation_create_bill(request, quotation_id):
    quotation = get_object_or_404(
        SiteQuotation.objects.select_related('work_site').prefetch_related('items'),
        id=quotation_id,
    )
    today = timezone.localdate()
    site = quotation.work_site or WorkSite.get_or_create_for_names(quotation.client_name, quotation.site_name)

    with transaction.atomic():
        bill = Bill.objects.create(
            work_site=site,
            contractor_name=quotation.contractor_name,
            contractor_tagline=quotation.contractor_tagline,
            contractor_address=quotation.contractor_address,
            contractor_phone=quotation.contractor_phone,
            contractor_email=quotation.contractor_email,
            contractor_gstin=quotation.contractor_gstin,
            client_name=quotation.client_name,
            building_name=quotation.site_name,
            bill_number=site.suggest_next_bill_number(bill_date=today),
            bill_date=today,
            sgst_rate=quotation.sgst_rate,
            cgst_rate=quotation.cgst_rate,
            notes=f'Generated from Quotation {quotation.quotation_number}',
        )
        for idx, qitem in enumerate(quotation.items.all(), start=1):
            AbstractItem.objects.create(
                bill=bill,
                serial_no=qitem.serial_no or str(idx),
                description=qitem.description,
                unit=qitem.unit,
                source_type=AbstractItem.SOURCE_MANUAL,
                manual_quantity=qitem.quantity if qitem.quantity is not None else Decimal('0'),
                rate=qitem.rate,
                remark=qitem.remark or qitem.height_label,
                order=idx,
            )
        quotation.converted_bill = bill
        if quotation.status in (SiteQuotation.STATUS_DRAFT, SiteQuotation.STATUS_SENT):
            quotation.status = SiteQuotation.STATUS_APPROVED
        quotation.save(update_fields=['converted_bill', 'status', 'updated_at'])

    messages.success(request, f'Created R.A. Bill {bill.bill_number} from Quotation {quotation.quotation_number}.')
    return redirect('billing:bill_detail', bill_id=bill.id)


@billing_login_required
@require_POST
def quotation_update_meta(request, quotation_id):
    quotation = get_object_or_404(SiteQuotation, id=quotation_id)
    data = _payload(request)
    if 'status' in data and data['status'] in {c[0] for c in SiteQuotation.STATUS_CHOICES}:
        quotation.status = data['status']
    if 'quotation_mode' in data and data['quotation_mode'] in {c[0] for c in SiteQuotation.MODE_CHOICES}:
        quotation.quotation_mode = data['quotation_mode']
    if 'include_gst_in_total' in data:
        val = data['include_gst_in_total']
        quotation.include_gst_in_total = (
            val if isinstance(val, bool) else str(val).strip().lower() in ('1', 'true', 'yes', 'on')
        )
    quotation.save()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'summary': _quotation_summary_dict(quotation)})
    return redirect('billing:quotation_detail', quotation_id=quotation.id)


@billing_login_required
@require_POST
def quotation_apply_height(request, quotation_id):
    quotation = get_object_or_404(SiteQuotation, id=quotation_id)
    data = _payload(request)
    try:
        slabs = max(0, int(data.get('extra_height_slabs') or 0))
    except (ValueError, TypeError):
        slabs = 0

    updated = 0
    for item in quotation.items.select_related('rate_list_item').all():
        if item.rate_list_item and not item.rate_list_item.supports_height_escalation:
            continue
        item.extra_height_slabs = slabs
        item.rate = item.calculated_rate
        item.save(update_fields=['extra_height_slabs', 'rate'])
        updated += 1

    messages.success(
        request,
        f'Updated height level to ± {(slabs + 1) * 3}.00 m (+{slabs * 10}%) on {updated} applicable items.',
    )
    return redirect('billing:quotation_detail', quotation_id=quotation.id)


@billing_login_required
@require_POST
def quotation_item_add(request, quotation_id):
    quotation = get_object_or_404(SiteQuotation, id=quotation_id)
    data = _payload(request)

    if data.get('action') == 'add_all_reference':
        added = _populate_quotation_from_rate_list(quotation, only_missing=True)
        if added:
            messages.success(request, f'Added {added} missing items from 2026 Reference Rate List.')
        else:
            messages.info(request, 'All active 2026 Reference Rate List items are already in this quotation.')
        return redirect('billing:quotation_detail', quotation_id=quotation.id)

    rate_item = None
    if data.get('rate_list_item'):
        rate_item = RateListItem.objects.filter(id=data.get('rate_list_item')).first()

    next_order = (quotation.items.count() or 0) + 1
    try:
        slabs = max(0, int(data.get('extra_height_slabs') or 0))
    except (ValueError, TypeError):
        slabs = 0

    if rate_item is not None:
        desc = (data.get('description') or '').strip() or rate_item.description
        unit = (data.get('unit') or '').strip() or rate_item.unit
        base_rate = _dec(data.get('base_rate'), None)
        if base_rate is None:
            base_rate = rate_item.rate
        serial_no = (data.get('serial_no') or '').strip() or str(next_order)
    else:
        desc = (data.get('description') or 'Custom Work Item').strip()
        unit = (data.get('unit') or '').strip()
        base_rate = _dec(data.get('base_rate'), None)
        if base_rate is None:
            base_rate = _dec(data.get('rate'), Decimal('0'))
        serial_no = (data.get('serial_no') or '').strip() or str(next_order)

    explicit_rate = _dec(data.get('rate'), None)
    qty = _dec(data.get('quantity'), None)

    item = QuotationItem(
        quotation=quotation,
        rate_list_item=rate_item,
        serial_no=serial_no,
        description=desc,
        unit=unit,
        base_rate=base_rate,
        extra_height_slabs=slabs,
        quantity=qty,
        remark=(data.get('remark') or '').strip(),
        order=next_order,
    )
    item.rate = explicit_rate if explicit_rate is not None else item.calculated_rate
    item.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'item': {
                'id': item.id,
                'rate': f'{item.rate:.2f}',
                'amount': f'{item.amount:.2f}',
            },
            'summary': _quotation_summary_dict(quotation),
        })
    messages.success(request, f'Added "{item.description}" to quotation.')
    return redirect('billing:quotation_detail', quotation_id=quotation.id)


@billing_login_required
@require_POST
def quotation_item_update(request, item_id):
    item = get_object_or_404(QuotationItem, id=item_id)
    data = _payload(request)

    prev_base = item.base_rate
    prev_slabs = item.extra_height_slabs
    prev_rate = item.rate

    if 'serial_no' in data:
        item.serial_no = str(data.get('serial_no') or '').strip()
    if 'description' in data:
        item.description = str(data.get('description') or '').strip() or item.description
    if 'unit' in data:
        item.unit = str(data.get('unit') or '').strip()
    if 'base_rate' in data:
        item.base_rate = _dec(data.get('base_rate'), Decimal('0'))
    if 'extra_height_slabs' in data:
        try:
            item.extra_height_slabs = max(0, int(data.get('extra_height_slabs') or 0))
        except (ValueError, TypeError):
            pass
    if 'quantity' in data:
        item.quantity = _dec(data.get('quantity'), None)
    if 'remark' in data:
        item.remark = str(data.get('remark') or '').strip()

    rate_submitted = _dec(data.get('rate'), None) if 'rate' in data else None
    if rate_submitted is not None and rate_submitted != prev_rate:
        item.rate = rate_submitted
    elif item.base_rate != prev_base or item.extra_height_slabs != prev_slabs:
        item.rate = item.calculated_rate

    item.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'item': {
                'id': item.id,
                'base_rate': f'{item.base_rate:.2f}',
                'rate': f'{item.rate:.2f}',
                'amount': f'{item.amount:.2f}',
                'height_label': item.height_label,
            },
            'summary': _quotation_summary_dict(item.quotation),
        })
    return redirect('billing:quotation_detail', quotation_id=item.quotation_id)


@billing_login_required
@require_POST
def quotation_item_delete(request, item_id):
    item = get_object_or_404(QuotationItem, id=item_id)
    quotation = item.quotation
    item.delete()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'summary': _quotation_summary_dict(quotation)})
    return redirect('billing:quotation_detail', quotation_id=quotation.id)


# ----------------- DATABASE BACKUP & RESTORE -----------------

def _require_staff_or_forbidden(request):
    if not request.user.is_staff:
        return HttpResponseForbidden('Staff access required to manage database backups.')
    return None


@billing_login_required
def database_backup_center(request):
    denied = _require_staff_or_forbidden(request)
    if denied:
        return denied

    User = get_user_model()
    is_sqlite = connection.vendor == 'sqlite'
    db_name = str(settings.DATABASES['default'].get('NAME', ''))
    db_path = Path(db_name) if db_name and db_name != ':memory:' else None
    sqlite_size_kb = round(db_path.stat().st_size / 1024, 1) if (is_sqlite and db_path and db_path.exists()) else None

    stats = [
        ('Work Sites', WorkSite.objects.count()),
        ('R.A. Bills', Bill.objects.count()),
        ('Abstract Items', AbstractItem.objects.count()),
        ('Measurement Sections', MeasurementSection.objects.count()),
        ('Measurement Rows', MeasurementRow.objects.count()),
        ('Steel Sections', SteelSection.objects.count()),
        ('Steel Rows', SteelRow.objects.count()),
        ('Site Quotations', SiteQuotation.objects.count()),
        ('Quotation Items', QuotationItem.objects.count()),
        ('Rate List Items', RateListItem.objects.count()),
        ('Individual Payments', IndividualPayment.objects.count()),
        ('Showcase Projects', ShowcaseProject.objects.count()),
        ('Client Reviews', ClientReview.objects.count()),
        ('Client Inquiries', ClientInquiry.objects.count()),
        ('Users', User.objects.count()),
    ]
    db_engine = 'SQLite' if is_sqlite else ('Neon / PostgreSQL' if connection.vendor == 'postgresql' else connection.vendor.title())
    return render(
        request,
        'billing/database_backup.html',
        {
            'is_sqlite': is_sqlite,
            'is_postgres': connection.vendor == 'postgresql',
            'is_vercel': settings.IS_VERCEL,
            'db_engine': db_engine,
            'sqlite_size_kb': sqlite_size_kb,
            'stats': stats,
            'total_records': sum(c for _, c in stats),
        },
    )


def _attach_backup_headers(resp: HttpResponse, filename: str) -> HttpResponse:
    resp['Content-Disposition'] = f'attachment; filename="{filename}"'
    resp['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    return resp


@billing_login_required
def database_backup_download_bundle(request):
    """One-click .zip backup bundle containing JSON backup, SQL dump, and manifest."""
    denied = _require_staff_or_forbidden(request)
    if denied:
        return denied

    zip_bytes, _ = build_backup_zip_bundle()
    stamp = timezone.localtime().strftime('%Y%m%d_%H%M%S')
    resp = HttpResponse(zip_bytes, content_type='application/zip')
    return _attach_backup_headers(resp, f'mallick_backup_bundle_{stamp}.zip')


@billing_login_required
def database_backup_download_sql(request):
    """One-click pure-Python SQL dump compatible with Neon PostgreSQL and SQLite."""
    denied = _require_staff_or_forbidden(request)
    if denied:
        return denied

    sql_text = dump_sql_backup()
    stamp = timezone.localtime().strftime('%Y%m%d_%H%M%S')
    resp = HttpResponse(sql_text, content_type='application/sql; charset=utf-8')
    return _attach_backup_headers(resp, f'mallick_backup_{stamp}.sql')


@billing_login_required
def database_backup_download_json(request):
    denied = _require_staff_or_forbidden(request)
    if denied:
        return denied

    json_text = dump_json_backup()
    stamp = timezone.localtime().strftime('%Y%m%d_%H%M%S')
    resp = HttpResponse(json_text, content_type='application/json; charset=utf-8')
    return _attach_backup_headers(resp, f'mallick_backup_{stamp}.json')


@billing_login_required
def database_backup_download_sqlite(request):
    denied = _require_staff_or_forbidden(request)
    if denied:
        return denied

    if connection.vendor != 'sqlite':
        messages.warning(
            request,
            'Raw SQLite file download is only available in local SQLite mode. Use JSON Backup for PostgreSQL.',
        )
        return redirect('billing:database_backup')

    connection.ensure_connection()
    db_name = str(settings.DATABASES['default'].get('NAME', ''))
    db_path = Path(db_name) if db_name and db_name != ':memory:' and not db_name.startswith('file:') else None

    with tempfile.NamedTemporaryFile(suffix='.sqlite3') as tmp:
        dst = sqlite3.connect(tmp.name)
        try:
            if db_path and db_path.exists():
                src = sqlite3.connect(str(db_path))
                try:
                    src.backup(dst)
                finally:
                    src.close()
            else:
                # Fallback for in-memory test databases where sqlite3.backup() can block on open transactions
                dump_sql = '\n'.join(connection.connection.iterdump())
                dst.executescript(dump_sql)
        finally:
            dst.close()
        tmp.seek(0)
        data = tmp.read()

    stamp = timezone.localtime().strftime('%Y%m%d_%H%M%S')
    resp = HttpResponse(data, content_type='application/x-sqlite3')
    return _attach_backup_headers(resp, f'mallick_db_{stamp}.sqlite3')


@billing_login_required
@require_POST
def database_backup_restore_json(request):
    denied = _require_staff_or_forbidden(request)
    if denied:
        return denied

    uploaded = request.FILES.get('backup_file')
    if not uploaded:
        messages.error(request, 'Please select a .json or .zip backup file to restore.')
        return redirect('billing:database_backup')

    lower_name = uploaded.name.lower()
    if not (lower_name.endswith('.json') or lower_name.endswith('.zip')):
        messages.error(request, 'Invalid file format. Please upload a .json or .zip backup file.')
        return redirect('billing:database_backup')

    try:
        raw_upload = uploaded.read()
        if lower_name.endswith('.zip'):
            with zipfile.ZipFile(io.BytesIO(raw_upload), 'r') as zf:
                json_members = [
                    name for name in zf.namelist()
                    if name.lower().endswith('.json') and not name.lower().endswith('backup_manifest.json')
                ]
                preferred = 'mallick_backup.json' if 'mallick_backup.json' in json_members else (json_members[0] if json_members else None)
                if not preferred:
                    raise ValueError('No JSON backup found inside the .zip archive.')
                raw_bytes = zf.read(preferred)
        else:
            raw_bytes = raw_upload
        parsed = json.loads(raw_bytes.decode('utf-8'))
    except Exception:
        messages.error(request, 'Could not parse backup file. Make sure it is a valid .json or backup .zip archive.')
        return redirect('billing:database_backup')

    if not isinstance(parsed, list) or not parsed:
        messages.error(request, 'Backup file is empty or invalid.')
        return redirect('billing:database_backup')

    allowed_prefixes = ('billing.', 'auth.user', 'auth.group')
    for entry in parsed:
        model_label = entry.get('model') if isinstance(entry, dict) else None
        if not isinstance(model_label, str) or not model_label.startswith(allowed_prefixes):
            messages.error(request, f'Unsupported record model "{model_label}" in backup file.')
            return redirect('billing:database_backup')

    with tempfile.NamedTemporaryFile(mode='wb', suffix='.json', delete=True) as tmp:
        tmp.write(raw_bytes)
        tmp.flush()
        try:
            with transaction.atomic():
                # Clear billing tables in reverse dependency order before restoring snapshot
                for model_cls in (
                    AbstractItem,
                    MeasurementRow,
                    MeasurementSection,
                    SteelRow,
                    SteelSection,
                    QuotationItem,
                    SiteQuotation,
                    Bill,
                    IndividualPayment,
                    WorkSite,
                    RateListItem,
                    CompanyProfile,
                    ShowcaseProject,
                    ClientReview,
                    ClientInquiry,
                ):
                    model_cls.objects.all().delete()
                call_command('loaddata', tmp.name, verbosity=0)
                reset_postgresql_sequences()
        except Exception as exc:
            messages.error(request, f'Restore failed (no changes applied): {exc}')
            return redirect('billing:database_backup')

    messages.success(request, f'Database restored successfully from "{uploaded.name}" ({len(parsed)} records).')
    return redirect('billing:database_backup')


# ----------------- INDIVIDUAL PAYMENTS -----------------

def _parse_iso_date(val: str):
    if not val:
        return None
    try:
        return date.fromisoformat(val)
    except ValueError:
        return None


def _filter_individual_payments(request):
    """Apply query filters (month, person, mode, site, date range, search) to IndividualPayment queryset."""
    qs = IndividualPayment.objects.select_related('work_site').all()

    query = request.GET.get('q', '').strip()
    person_filter = request.GET.get('person', '').strip()
    month_filter = request.GET.get('month', '').strip()
    mode_filter = request.GET.get('mode', '').strip()
    site_filter = request.GET.get('site', '').strip()
    date_from = request.GET.get('date_from', '').strip()
    date_to = request.GET.get('date_to', '').strip()

    if query:
        qs = qs.filter(
            Q(person_name__icontains=query)
            | Q(reason__icontains=query)
            | Q(reference_no__icontains=query)
            | Q(work_site__name__icontains=query)
        )
    if person_filter:
        qs = qs.filter(person_name__iexact=person_filter)

    if re.fullmatch(r'\d{4}-\d{2}', month_filter):
        year_num, month_num = map(int, month_filter.split('-'))
        if 1 <= month_num <= 12:
            qs = qs.filter(payment_date__year=year_num, payment_date__month=month_num)
        else:
            month_filter = ''
    else:
        month_filter = ''

    valid_modes = {code for code, _ in IndividualPayment.MODE_CHOICES}
    if mode_filter in valid_modes:
        qs = qs.filter(payment_mode=mode_filter)
    else:
        mode_filter = ''

    if site_filter == 'none':
        qs = qs.filter(work_site__isnull=True)
    elif site_filter.isdigit():
        qs = qs.filter(work_site_id=int(site_filter))
    else:
        site_filter = ''

    parsed_from = _parse_iso_date(date_from)
    if parsed_from:
        qs = qs.filter(payment_date__gte=parsed_from)
    else:
        date_from = ''

    parsed_to = _parse_iso_date(date_to)
    if parsed_to:
        qs = qs.filter(payment_date__lte=parsed_to)
    else:
        date_to = ''

    filters = {
        'query': query,
        'person_filter': person_filter,
        'month_filter': month_filter,
        'mode_filter': mode_filter,
        'site_filter': site_filter,
        'date_from': date_from,
        'date_to': date_to,
        'has_filters': any([query, person_filter, month_filter, mode_filter, site_filter, date_from, date_to]),
    }
    return qs, filters


def _build_month_choices(selected_month: str = '') -> list[tuple[str, str]]:
    """Return distinct payment months (plus current month and selected month) sorted newest first."""
    month_dates = set(IndividualPayment.objects.dates('payment_date', 'month', order='DESC'))
    today = timezone.localdate()
    month_dates.add(date(today.year, today.month, 1))
    if selected_month and re.fullmatch(r'\d{4}-\d{2}', selected_month):
        y, m = map(int, selected_month.split('-'))
        if 1 <= m <= 12:
            month_dates.add(date(y, m, 1))
    return [(d.strftime('%Y-%m'), d.strftime('%B %Y')) for d in sorted(month_dates, reverse=True)]


@billing_login_required
def individual_payments_list(request):
    if request.method == 'POST':
        form = IndividualPaymentForm(request.POST)
        if form.is_valid():
            payment = form.save()
            messages.success(
                request,
                f'Recorded payment of ₹ {payment.amount:,.2f} to {payment.person_name} ({payment.payment_date.strftime("%d-%m-%Y")}).',
            )
            return redirect('billing:individual_payments')
    else:
        form = IndividualPaymentForm(initial={'payment_date': timezone.localdate()})

    qs, filters = _filter_individual_payments(request)
    payments = list(qs)
    total_amount = sum((p.amount for p in payments), Decimal('0.00'))

    today = timezone.localdate()
    current_month_total = (
        IndividualPayment.objects.filter(payment_date__year=today.year, payment_date__month=today.month).aggregate(
            total=Sum('amount')
        )['total']
        or Decimal('0.00')
    )

    person_summary_map = {}
    for p in payments:
        key = p.person_name.strip().lower()
        if key not in person_summary_map:
            person_summary_map[key] = {'name': p.person_name.strip(), 'count': 0, 'total': Decimal('0.00')}
        person_summary_map[key]['count'] += 1
        person_summary_map[key]['total'] += p.amount
    person_totals = sorted(person_summary_map.values(), key=lambda x: (-x['total'], x['name'].lower()))

    distinct_persons = sorted(
        {name.strip() for name in IndividualPayment.objects.values_list('person_name', flat=True) if name and name.strip()},
        key=str.lower,
    )

    return render(
        request,
        'billing/payments_list.html',
        {
            'form': form,
            'payments': payments,
            'total_amount': total_amount,
            'payments_count': len(payments),
            'distinct_people_count': len(person_totals),
            'current_month_total': current_month_total,
            'current_month_label': today.strftime('%B %Y'),
            'person_totals': person_totals,
            'person_choices': distinct_persons,
            'month_choices': _build_month_choices(filters['month_filter']),
            'mode_choices': IndividualPayment.MODE_CHOICES,
            'sites': WorkSite.objects.all(),
            **filters,
        },
    )


@billing_login_required
def individual_payment_edit(request, payment_id):
    payment = get_object_or_404(IndividualPayment, id=payment_id)
    if request.method == 'POST':
        form = IndividualPaymentForm(request.POST, instance=payment)
        if form.is_valid():
            updated = form.save()
            messages.success(request, f'Updated payment to {updated.person_name}.')
            return redirect('billing:individual_payments')
    else:
        form = IndividualPaymentForm(instance=payment)

    distinct_persons = sorted(
        {name.strip() for name in IndividualPayment.objects.values_list('person_name', flat=True) if name and name.strip()},
        key=str.lower,
    )
    return render(
        request,
        'billing/payment_form.html',
        {
            'form': form,
            'payment': payment,
            'person_choices': distinct_persons,
        },
    )


@billing_login_required
@require_POST
def individual_payment_delete(request, payment_id):
    payment = get_object_or_404(IndividualPayment, id=payment_id)
    label = f'{payment.person_name} (₹ {payment.amount:,.2f})'
    payment.delete()
    messages.success(request, f'Deleted payment record for {label}.')
    return redirect('billing:individual_payments')


@billing_login_required
def individual_payments_export_excel(request):
    qs, filters = _filter_individual_payments(request)
    payments = list(qs)
    company = CompanyProfile.get_default()

    parts = []
    if filters['month_filter']:
        y, m = map(int, filters['month_filter'].split('-'))
        parts.append(f'Month: {date(y, m, 1).strftime("%B %Y")}')
    if filters['person_filter']:
        parts.append(f'Person: {filters["person_filter"]}')
    if filters['mode_filter']:
        parts.append(f'Mode: {dict(IndividualPayment.MODE_CHOICES).get(filters["mode_filter"], filters["mode_filter"])}')
    if filters['query']:
        parts.append(f'Search: "{filters["query"]}"')
    if filters['date_from'] or filters['date_to']:
        parts.append(f'Dates: {filters["date_from"] or "..."} to {filters["date_to"] or "..."}')
    filter_summary = ' | '.join(parts) if parts else 'All Recorded Payments'

    wb = export_payments_to_workbook(payments, company, filter_summary=filter_summary)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    stamp = timezone.localtime().strftime('%Y%m%d')
    resp = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="individual_payments_{stamp}.xlsx"'
    return resp


