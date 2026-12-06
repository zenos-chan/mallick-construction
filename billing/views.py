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
from django.db.models import Count, Max, Q, Sum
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
    export_supply_bill_to_workbook,
    import_bill_from_workbook,
    import_supply_bill_from_workbook,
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
    SupplyBillForm,
    SupplyExcelImportForm,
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
    SupplyBill,
    SupplyBillItem,
    UserAccessProfile,
    WorkSite,
    parse_calc_nos,
)


def _is_ajax(request) -> bool:
    return (
        request.headers.get('X-Requested-With') == 'XMLHttpRequest'
        or 'application/json' in request.headers.get('Accept', '')
    )


def _is_engineer_user(user) -> bool:
    if not user or not getattr(user, 'is_authenticated', False) or getattr(user, 'is_staff', False):
        return False
    profile = getattr(user, 'access_profile', None)
    return bool(profile and profile.role == UserAccessProfile.ROLE_ENGINEER)


def _allowed_sites_queryset(user):
    if _is_engineer_user(user):
        return user.access_profile.assigned_sites.all()
    return WorkSite.objects.all()


def _require_non_engineer_or_forbidden(request):
    if _is_engineer_user(request.user):
        if _is_ajax(request):
            return JsonResponse({'ok': False, 'error': 'Access restricted to Admin / Billing users.'}, status=403)
        return HttpResponseForbidden('Access restricted for Engineer accounts.')
    return None


def _require_site_access(request, work_site):
    if not _is_engineer_user(request.user):
        return None
    if work_site is not None and request.user.access_profile.assigned_sites.filter(id=work_site.id).exists():
        return None
    if _is_ajax(request):
        return JsonResponse({'ok': False, 'error': 'You do not have access to this Work Site.'}, status=403)
    return HttpResponseForbidden('You do not have access to this Work Site.')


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


def _as_bool(val) -> bool:
    if isinstance(val, bool):
        return val
    return str(val or '').strip().lower() in ('1', 'true', 'yes', 'on')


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
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    sites_qs = allowed_sites.prefetch_related(
        'bills__abstract_items',
        'bills__measurement_sections__rows',
        'bills__steel_sections__rows',
        'quotations__items',
    )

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
    unassigned_bills = (
        []
        if is_eng
        else list(
            Bill.objects.filter(work_site__isnull=True).prefetch_related(
                'abstract_items', 'measurement_sections__rows', 'steel_sections__rows'
            )
        )
    )

    all_bills_qs = (
        Bill.objects.filter(work_site__in=allowed_sites)
        if is_eng
        else Bill.objects.all()
    ).prefetch_related('abstract_items', 'measurement_sections__rows', 'steel_sections__rows')
    total_billed = sum((s.total_billed for s in sites), Decimal('0.00')) + sum(
        (b.grand_total for b in unassigned_bills), Decimal('0.00')
    )
    total_steel_kg = sum((s.total_steel_weight_kg for s in sites), Decimal('0')) + sum(
        (b.total_steel_weight_kg for b in unassigned_bills), Decimal('0')
    )
    total_bills_count = sum(s.bills.count() for s in sites) + len(unassigned_bills)
    total_quotations_count = 0 if is_eng else SiteQuotation.objects.count()
    import_form = ExcelImportForm()
    if is_eng:
        import_form.fields['work_site'].queryset = allowed_sites
        import_form.fields['work_site'].empty_label = '-- Select Assigned Work Site --'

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
            'import_form': import_form,
            'company': CompanyProfile.get_default(),
            'new_inquiries_count': 0 if is_eng else ClientInquiry.objects.filter(status=ClientInquiry.STATUS_NEW).count(),
        },
    )


@billing_login_required
def all_bills(request):
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    bills = Bill.objects.select_related('work_site').prefetch_related(
        'abstract_items',
        'measurement_sections__rows',
        'steel_sections__rows',
    )
    if is_eng:
        bills = bills.filter(work_site__in=allowed_sites)
    else:
        bills = bills.all()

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
    import_form = ExcelImportForm()
    if is_eng:
        import_form.fields['work_site'].queryset = allowed_sites
        import_form.fields['work_site'].empty_label = '-- Select Assigned Work Site --'
    return render(
        request,
        'billing/all_bills.html',
        {
            'bills': bills_list,
            'sites': allowed_sites,
            'selected_site_id': site_id,
            'total_billed': total_billed,
            'query': query,
            'import_form': import_form,
            'company': CompanyProfile.get_default(),
        },
    )


@billing_login_required
def work_site_create(request):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
            'supply_bills__items',
        ),
        id=site_id,
    )
    blocked = _require_site_access(request, site)
    if blocked:
        return blocked
    bills = list(site.bills.all())
    quotations = list(site.quotations.all())
    supply_bills = list(site.supply_bills.all())
    import_form = ExcelImportForm(initial={'work_site': site})
    supply_import_form = SupplyExcelImportForm(initial={'work_site': site})
    return render(
        request,
        'billing/work_site_detail.html',
        {
            'site': site,
            'bills': bills,
            'quotations': quotations,
            'supply_bills': supply_bills,
            'import_form': import_form,
            'supply_import_form': supply_import_form,
            'suggested_bill_no': site.suggest_next_bill_number(),
            'suggested_quotation_no': site.suggest_next_quotation_number(),
            'suggested_supply_bill_no': site.suggest_next_supply_bill_number(),
        },
    )


@billing_login_required
def work_site_edit(request, site_id):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    site = get_object_or_404(WorkSite, id=site_id)
    name = site.name
    site.delete()
    messages.success(request, f'Deleted Work Site "{name}" (its bills were preserved as unassigned).')
    return redirect('billing:dashboard')


@billing_login_required
def company_settings(request):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    if _is_engineer_user(request.user):
        blocked = _require_site_access(request, site)
        if blocked:
            return blocked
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
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    site = get_object_or_404(WorkSite, id=site_id) if site_id else None
    if site is None and request.GET.get('site'):
        site = WorkSite.objects.filter(id=request.GET.get('site')).first()
    if site is not None:
        blocked = _require_site_access(request, site)
        if blocked:
            return blocked
    elif is_eng and not allowed_sites.exists():
        return HttpResponseForbidden('No Work Sites have been assigned to your Engineer account yet.')
    elif is_eng and site is None and allowed_sites.count() == 1:
        site = allowed_sites.first()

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
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
        if form.is_valid():
            bill = form.save(commit=False)
            if is_eng:
                blocked = _require_site_access(request, bill.work_site)
                if blocked:
                    return blocked
            elif bill.work_site is None:
                bill.work_site = WorkSite.get_or_create_for_names(bill.client_name, bill.building_name)
            if not (bill.bill_number or '').strip():
                bill.bill_number = bill.work_site.suggest_next_bill_number(bill_date=bill.bill_date)
            bill.save()
            messages.success(request, f'Created {bill}.')
            return redirect('billing:bill_detail', bill_id=bill.id)
    else:
        form = BillForm(initial=initial)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
            form.fields['work_site'].empty_label = '-- Select Assigned Work Site --'
    return render(request, 'billing/bill_form.html', {'form': form, 'is_edit': False, 'site': site})


@billing_login_required
def bill_edit(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    if request.method == 'POST':
        form = BillForm(request.POST, instance=bill)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
        if form.is_valid():
            edited = form.save(commit=False)
            if is_eng:
                blocked = _require_site_access(request, edited.work_site)
                if blocked:
                    return blocked
            elif edited.work_site is None:
                edited.work_site = WorkSite.get_or_create_for_names(edited.client_name, edited.building_name)
            if not (edited.bill_number or '').strip():
                edited.bill_number = edited.work_site.suggest_next_bill_number(bill_date=edited.bill_date)
            edited.save()
            messages.success(request, 'Bill header & GST settings updated.')
            return redirect('billing:bill_detail', bill_id=bill.id)
    else:
        form = BillForm(instance=bill)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
    return render(request, 'billing/bill_form.html', {'form': form, 'bill': bill, 'is_edit': True})


@billing_login_required
@require_POST
def bill_import_excel(request):
    is_eng = _is_engineer_user(request.user)
    form = ExcelImportForm(request.POST, request.FILES)
    if is_eng:
        form.fields['work_site'].queryset = _allowed_sites_queryset(request.user)
        form.fields['work_site'].required = True
    if not form.is_valid():
        for errs in form.errors.values():
            for e in errs:
                messages.error(request, e)
        return redirect('billing:dashboard')
    target_site = form.cleaned_data.get('work_site')
    if is_eng:
        blocked = _require_site_access(request, target_site)
        if blocked:
            return blocked
    try:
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_site_access(request, source.work_site)
    if blocked:
        return blocked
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
                    is_header=row.is_header,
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
                    is_header=row.is_header,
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    _renumber_sections(bill.measurement_sections, use_prefetched=True)
    _renumber_sections(bill.steel_sections, use_prefetched=True)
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
            'copied_steel_section': request.session.get('copied_steel_section'),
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    _renumber_sections(bill.measurement_sections, use_prefetched=True)
    _renumber_sections(bill.steel_sections, use_prefetched=True)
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    _renumber_sections(bill.measurement_sections, use_prefetched=True)
    _renumber_sections(bill.steel_sections, use_prefetched=True)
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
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


def _next_order_for_insert(queryset, after_id=None) -> int:
    """Return the `order` value for a new row, shifting subsequent rows if `after_id` is given."""
    if after_id is not None and str(after_id).strip() != '':
        try:
            target_id = int(after_id)
        except (TypeError, ValueError):
            target_id = None
        if target_id is not None:
            existing = list(queryset.order_by('order', 'id'))
            idx = next((i for i, obj in enumerate(existing) if obj.id == target_id), None)
            if idx is not None:
                to_update = []
                for i, obj in enumerate(existing):
                    desired = (i + 1) if i <= idx else (i + 2)
                    if obj.order != desired:
                        obj.order = desired
                        to_update.append(obj)
                if to_update:
                    queryset.model.objects.bulk_update(to_update, ['order'])
                return idx + 2
    max_order = queryset.aggregate(m=Max('order'))['m'] or 0
    return max_order + 1


@billing_login_required
@require_POST
def abstract_item_add(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    source_type = data.get('source_type') or AbstractItem.SOURCE_MANUAL

    m_sec = None
    if data.get('measurement_section'):
        m_sec = MeasurementSection.objects.filter(id=data.get('measurement_section'), bill=bill).first()
    s_sec = None
    if data.get('steel_section'):
        s_sec = SteelSection.objects.filter(id=data.get('steel_section'), bill=bill).first()

    if 'description' in data and data.get('description') is not None:
        description = str(data.get('description')).strip()
    else:
        description = 'New Work Item'

    with transaction.atomic():
        next_order = _next_order_for_insert(bill.abstract_items, data.get('after_id'))
        item = AbstractItem.objects.create(
            bill=bill,
            serial_no=(data.get('serial_no') or '').strip(),
            description=description,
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
        from .templatetags.billing_extras import clean_num

        return JsonResponse({
            'ok': True,
            'item': {
                'id': item.id,
                'serial_no': item.serial_no,
                'description': item.description,
                'unit': item.unit,
                'source_type': item.source_type,
                'measurement_section_id': item.measurement_section_id or '',
                'steel_section_id': item.steel_section_id or '',
                'manual_quantity': clean_num(item.manual_quantity),
                'quantity': f'{item.quantity:.2f}',
                'rate': clean_num(item.rate),
                'amount': f'{item.amount:.2f}',
                'remark': item.remark,
                'update_url': reverse('billing:abstract_item_update', args=[item.id]),
                'delete_url': reverse('billing:abstract_item_delete', args=[item.id]),
            },
            'summary': _bill_summary_dict(bill),
        })
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


@billing_login_required
@require_POST
def abstract_item_update(request, item_id):
    item = get_object_or_404(AbstractItem, id=item_id)
    blocked = _require_site_access(request, item.bill.work_site)
    if blocked:
        return blocked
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    item.delete()
    if _is_ajax(request):
        return JsonResponse({'ok': True, 'summary': _bill_summary_dict(bill)})
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=abstract")


# ----------------- MEASUREMENT SECTIONS & ROWS -----------------

@billing_login_required
@require_POST
def measurement_section_add(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    next_serial, next_order = _next_section_position(bill.measurement_sections)
    title = (data.get('title') or f'Section {next_serial}').strip()
    sec = MeasurementSection.objects.create(
        bill=bill,
        serial_no=int(data.get('serial_no') or next_serial),
        title=title,
        order=next_order,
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
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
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


def _unique_section_title(existing_titles: set[str], base_title: str) -> str:
    """Return a unique section title by appending (Copy) / (Copy N) if needed."""
    title = (base_title or 'Copied Section').strip()
    if title not in existing_titles:
        return title
    candidate = f'{title} (Copy)'
    idx = 2
    while candidate in existing_titles:
        candidate = f'{title} (Copy {idx})'
        idx += 1
    return candidate


def _next_section_position(sections_qs) -> tuple[int, int]:
    """Return the next (serial_no, order) tuple for appending a section."""
    last_sec = sections_qs.order_by('-order', '-serial_no', '-id').first()
    if not last_sec:
        return 1, 1
    return last_sec.serial_no + 1, last_sec.order + 1


def _renumber_sections(sections_qs, *, use_prefetched: bool = False) -> None:
    """Ensure sections have contiguous 1-based serial_no and order."""
    sections = list(sections_qs.all()) if use_prefetched else list(sections_qs.order_by('order', 'serial_no', 'id'))
    changed = []
    for idx, sec in enumerate(sections, start=1):
        if sec.serial_no != idx or sec.order != idx:
            sec.serial_no = idx
            sec.order = idx
            changed.append(sec)
    if changed:
        sections_qs.model.objects.bulk_update(changed, ['serial_no', 'order'])


@billing_login_required
@require_POST
def measurement_section_copy(request, section_id):
    sec = get_object_or_404(MeasurementSection.objects.prefetch_related('rows'), id=section_id)
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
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
            'is_header': row.is_header,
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    copied = request.session.get('copied_measurement_section')
    if not copied:
        messages.warning(request, 'No measurement section copied yet. Click "Copy Section" on any section first.')
        return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=measurement")

    existing_titles = set(bill.measurement_sections.values_list('title', flat=True))
    title = _unique_section_title(existing_titles, copied.get('title') or 'Copied Section')
    next_serial, next_order = _next_section_position(bill.measurement_sections)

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
                is_header=bool(rdata.get('is_header', False)),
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
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
    bill = sec.bill
    bill_id = bill.id
    with transaction.atomic():
        sec.delete()
        _renumber_sections(bill.measurement_sections)
    return redirect(f"{reverse('billing:bill_detail', args=[bill_id])}?tab=measurement")


@billing_login_required
@require_POST
def measurement_section_send_to_abstract(request, section_id):
    sec = get_object_or_404(MeasurementSection, id=section_id)
    bill = sec.bill
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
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
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    with transaction.atomic():
        next_order = _next_order_for_insert(sec.rows, data.get('after_id'))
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
            is_header=_as_bool(data.get('is_header')),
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
                'is_header': row.is_header,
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
    blocked = _require_site_access(request, row.section.bill.work_site)
    if blocked:
        return blocked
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
    if 'is_header' in data:
        row.is_header = _as_bool(data.get('is_header'))
    row.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'row': {'id': row.id, 'quantity': f'{row.quantity:.2f}', 'is_header': row.is_header},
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    next_serial, next_order = _next_section_position(bill.steel_sections)
    title = (data.get('title') or f'Steel Section {next_serial}').strip()
    sec = SteelSection.objects.create(
        bill=bill,
        serial_no=int(data.get('serial_no') or next_serial),
        title=title,
        order=next_order,
    )
    SteelRow.objects.create(
        section=sec,
        description='',
        diameter=10,
        no_of_bars=Decimal('0'),
        cutting_length=Decimal('0'),
        order=1,
    )
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_update(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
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
def steel_section_copy(request, section_id):
    sec = get_object_or_404(SteelSection.objects.prefetch_related('rows'), id=section_id)
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
    rows_data = [
        {
            'serial_no': row.serial_no,
            'description': row.description,
            'diameter': row.diameter,
            'calc_nos': row.calc_nos,
            'shape': row.shape,
            'no_of_bars': str(row.no_of_bars) if row.no_of_bars is not None else '0',
            'cutting_length': str(row.cutting_length) if row.cutting_length is not None else '0',
            'is_header': row.is_header,
            'order': row.order,
        }
        for row in sec.rows.all()
    ]
    request.session['copied_steel_section'] = {
        'title': sec.title,
        'rows': rows_data,
    }
    messages.success(
        request,
        f'Copied "{sec.title}" ({len(rows_data)} row{"s" if len(rows_data) != 1 else ""}). Click "Paste Section" to insert a copy here or in another bill.',
    )
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_paste(request, bill_id):
    bill = get_object_or_404(Bill, id=bill_id)
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
    copied = request.session.get('copied_steel_section')
    if not copied:
        messages.warning(request, 'No steel section copied yet. Click "Copy Section" on any section first.')
        return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=sariya")

    existing_titles = set(bill.steel_sections.values_list('title', flat=True))
    title = _unique_section_title(existing_titles, copied.get('title') or 'Copied Steel Section')
    next_serial, next_order = _next_section_position(bill.steel_sections)

    rows_data = copied.get('rows', [])
    with transaction.atomic():
        new_sec = SteelSection.objects.create(
            bill=bill,
            serial_no=next_serial,
            title=title,
            order=next_order,
        )
        for idx, rdata in enumerate(rows_data, start=1):
            try:
                dia = int(rdata.get('diameter') or 10)
            except (TypeError, ValueError):
                dia = 10
            SteelRow.objects.create(
                section=new_sec,
                serial_no=rdata.get('serial_no', ''),
                description=rdata.get('description', ''),
                diameter=dia,
                calc_nos=rdata.get('calc_nos', ''),
                shape=rdata.get('shape', ''),
                no_of_bars=_dec(rdata.get('no_of_bars'), Decimal('0')),
                cutting_length=_dec(rdata.get('cutting_length'), Decimal('0')),
                is_header=bool(rdata.get('is_header', False)),
                order=rdata.get('order') or idx,
            )

    messages.success(
        request,
        f'Pasted "{new_sec.title}" ({len(rows_data)} row{"s" if len(rows_data) != 1 else ""}).',
    )
    return redirect(f"{reverse('billing:bill_detail', args=[bill.id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_delete(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
    bill = sec.bill
    bill_id = bill.id
    with transaction.atomic():
        sec.delete()
        _renumber_sections(bill.steel_sections)
    return redirect(f"{reverse('billing:bill_detail', args=[bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_section_send_to_abstract(request, section_id):
    sec = get_object_or_404(SteelSection, id=section_id)
    bill = sec.bill
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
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
    blocked = _require_site_access(request, sec.bill.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    calc_nos = str(data.get('calc_nos') or '').strip()
    no_of_bars = _dec(data.get('no_of_bars'), None)
    if no_of_bars is None and calc_nos:
        no_of_bars = parse_calc_nos(calc_nos) or Decimal('0')
    if no_of_bars is None:
        no_of_bars = Decimal('0')

    try:
        dia = int(data.get('diameter') or 10)
    except (ValueError, TypeError):
        dia = 10
    if dia not in STEEL_DIAMETERS:
        dia = 10

    with transaction.atomic():
        next_order = _next_order_for_insert(sec.rows, data.get('after_id'))
        row = SteelRow.objects.create(
            section=sec,
            serial_no=(data.get('serial_no') or '').strip(),
            description=(data.get('description') or '').strip(),
            diameter=dia,
            calc_nos=calc_nos,
            shape=(data.get('shape') or '').strip(),
            no_of_bars=no_of_bars,
            cutting_length=_dec(data.get('cutting_length'), Decimal('0')),
            is_header=_as_bool(data.get('is_header')),
            order=next_order,
        )
    if _is_ajax(request):
        return JsonResponse(_steel_row_json(row))
    return redirect(f"{reverse('billing:bill_detail', args=[sec.bill_id])}?tab=sariya")


@billing_login_required
@require_POST
def steel_row_update(request, row_id):
    row = get_object_or_404(SteelRow, id=row_id)
    blocked = _require_site_access(request, row.section.bill.work_site)
    if blocked:
        return blocked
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
    if 'is_header' in data:
        row.is_header = _as_bool(data.get('is_header'))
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
    blocked = _require_site_access(request, bill.work_site)
    if blocked:
        return blocked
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
    from .templatetags.billing_extras import clean_num

    sec = row.section
    bill = sec.bill
    row_weights = row.weights_by_dia
    sec_weights = sec.weights_by_dia
    bill_weights = bill.steel_weights_by_dia
    return {
        'ok': True,
        'row': {
            'id': row.id,
            'serial_no': row.serial_no,
            'description': row.description,
            'diameter': row.diameter,
            'calc_nos': row.calc_nos,
            'shape': row.shape,
            'no_of_bars': clean_num(row.no_of_bars),
            'cutting_length': clean_num(row.cutting_length),
            'total_cutting_length': f'{row.total_cutting_length:.2f}',
            'weights': {str(d): f'{row_weights[d]:.2f}' if row_weights[d] else '' for d in STEEL_DIAMETERS},
            'is_header': row.is_header,
            'update_url': reverse('billing:steel_row_update', args=[row.id]),
            'delete_url': reverse('billing:steel_row_delete', args=[row.id]),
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
    sites = list(WorkSite.objects.all())
    if request.method == 'POST':
        form = UserCreationForm(request.POST)
        if form.is_valid():
            new_user = form.save(commit=False)
            role_choice = (request.POST.get('role') or '').strip().upper()
            is_admin = role_choice == 'ADMIN' or request.POST.get('is_staff') == 'on'
            new_user.is_staff = is_admin
            new_user.save()

            if not is_admin:
                profile_role = (
                    UserAccessProfile.ROLE_ENGINEER
                    if role_choice == UserAccessProfile.ROLE_ENGINEER
                    else UserAccessProfile.ROLE_BILLING
                )
                profile = UserAccessProfile.objects.create(user=new_user, role=profile_role)
                if profile_role == UserAccessProfile.ROLE_ENGINEER:
                    site_ids = [sid for sid in request.POST.getlist('assigned_sites') if str(sid).isdigit()]
                    if site_ids:
                        profile.assigned_sites.set(WorkSite.objects.filter(id__in=site_ids))
            messages.success(request, f'Created user "{new_user.username}".')
            return redirect('billing:user_list')
    else:
        form = UserCreationForm()

    users = list(
        User.objects.select_related('access_profile')
        .prefetch_related('access_profile__assigned_sites')
        .order_by('-is_staff', 'username')
    )
    for u in users:
        profile = getattr(u, 'access_profile', None)
        u.assigned_site_ids = set(profile.assigned_sites.values_list('id', flat=True)) if profile else set()
    return render(request, 'billing/user_list.html', {'users': users, 'form': form, 'sites': sites})


@billing_login_required
@require_POST
def user_update_access(request, user_id):
    if not request.user.is_staff:
        return HttpResponseForbidden('Staff access required to manage users.')

    User = get_user_model()
    target = get_object_or_404(User, id=user_id)
    role_choice = (request.POST.get('role') or '').strip().upper()

    if target.id == request.user.id and role_choice != 'ADMIN':
        messages.error(request, 'You cannot remove Admin access from your own active account.')
        return redirect('billing:user_list')

    if role_choice == 'ADMIN':
        target.is_staff = True
        target.save(update_fields=['is_staff'])
        UserAccessProfile.objects.filter(user=target).delete()
    else:
        target.is_staff = False
        target.save(update_fields=['is_staff'])
        profile_role = (
            UserAccessProfile.ROLE_ENGINEER
            if role_choice == UserAccessProfile.ROLE_ENGINEER
            else UserAccessProfile.ROLE_BILLING
        )
        profile, _ = UserAccessProfile.objects.update_or_create(
            user=target,
            defaults={'role': profile_role},
        )
        if profile_role == UserAccessProfile.ROLE_ENGINEER:
            site_ids = [sid for sid in request.POST.getlist('assigned_sites') if str(sid).isdigit()]
            profile.assigned_sites.set(WorkSite.objects.filter(id__in=site_ids))
        else:
            profile.assigned_sites.clear()

    messages.success(request, f'Updated access permissions for "{target.username}".')
    return redirect('billing:user_list')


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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    inquiry = get_object_or_404(ClientInquiry, id=inquiry_id)
    name = inquiry.name
    inquiry.delete()
    messages.success(request, f'Deleted inquiry from "{name}".')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def showcase_project_add(request):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    project = get_object_or_404(ShowcaseProject, id=project_id)
    title = project.title
    project.delete()
    messages.success(request, f'Removed project "{title}".')
    return redirect('billing:public_site_manager')


@billing_login_required
@require_POST
def client_review_add(request):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    ref_path = Path(settings.BASE_DIR) / 'RATE_LIST_2026.xlsm'
    count = sync_rate_list_from_reference(ref_path)
    src_label = 'RATE_LIST_2026.xlsm' if ref_path.exists() else 'default 2026 rate table'
    messages.success(request, f'Synced {count} standard rate items from {src_label}.')
    return redirect('billing:rate_list_manager')


@billing_login_required
@require_POST
def rate_list_item_update(request, item_id):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    item = get_object_or_404(RateListItem, id=item_id)
    desc = item.description
    item.delete()
    messages.success(request, f'Removed "{desc}" from master rate list.')
    return redirect('billing:rate_list_manager')


@billing_login_required
def next_quotation_number_api(request):
    """Return dynamic site+year Quotation number and site defaults for the quotation form."""
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
        'quotation_number': WorkSite.suggest_quotation_number(work_site=site, quotation_date=today),
        'terms_and_conditions': DEFAULT_QUOTATION_TERMS,
        'load_rate_list': True,
    }

    if request.method == 'POST':
        form = SiteQuotationForm(request.POST, is_edit=False)
        if form.is_valid():
            with transaction.atomic():
                quotation = form.save(commit=False)
                quotation.quotation_mode = SiteQuotation.MODE_RATE_LIST
                quotation.valid_until = None
                if site is not None:
                    quotation.work_site = site
                    quotation.client_name = site.client_name
                    quotation.site_name = site.name
                    quotation.site_location = site.location
                    quotation.sgst_rate = site.default_sgst_rate
                    quotation.cgst_rate = site.default_cgst_rate
                if not (quotation.quotation_number or '').strip():
                    quotation.quotation_number = WorkSite.suggest_quotation_number(
                        work_site=quotation.work_site,
                        site_name=quotation.site_name,
                        client_name=quotation.client_name,
                        quotation_date=quotation.quotation_date,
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    quotation = get_object_or_404(SiteQuotation, id=quotation_id)
    if request.method == 'POST':
        form = SiteQuotationForm(request.POST, instance=quotation, is_edit=True)
        if form.is_valid():
            edited = form.save(commit=False)
            if not (edited.quotation_number or '').strip():
                edited.quotation_number = WorkSite.suggest_quotation_number(
                    work_site=edited.work_site,
                    site_name=edited.site_name,
                    client_name=edited.client_name,
                    quotation_date=edited.quotation_date,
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
            valid_until=None,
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
    payment = get_object_or_404(IndividualPayment, id=payment_id)
    label = f'{payment.person_name} (₹ {payment.amount:,.2f})'
    payment.delete()
    messages.success(request, f'Deleted payment record for {label}.')
    return redirect('billing:individual_payments')


@billing_login_required
def individual_payments_export_excel(request):
    blocked = _require_non_engineer_or_forbidden(request)
    if blocked:
        return blocked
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


# ----------------- LABOUR & MACHINE SUPPLY BILLS -----------------


def _parse_date_input(val):
    if not val:
        return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y'):
        try:
            return timezone.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _parse_time_input(val):
    if not val:
        return None
    s = str(val).strip()
    if not s:
        return None
    for fmt in ('%H:%M', '%H:%M:%S', '%I:%M %p', '%I:%M%p'):
        try:
            return timezone.datetime.strptime(s, fmt).time()
        except ValueError:
            pass
    return None


def _supply_bill_summary_dict(sb: SupplyBill) -> dict:
    return {
        'total_carpenter': f'{sb.total_carpenter:g}',
        'total_mistri': f'{sb.total_mistri:g}',
        'total_labour': f'{sb.total_labour:g}',
        'total_supervisor': f'{sb.total_supervisor:g}',
        'total_manpower': f'{sb.total_manpower:g}',
        'carpenter_rate': f'{sb.carpenter_rate:.2f}',
        'mistri_rate': f'{sb.mistri_rate:.2f}',
        'labour_rate': f'{sb.labour_rate:.2f}',
        'supervisor_rate': f'{sb.supervisor_rate:.2f}',
        'carpenter_amount': f'{sb.carpenter_amount:.2f}',
        'mistri_amount': f'{sb.mistri_amount:.2f}',
        'labour_amount': f'{sb.labour_amount:.2f}',
        'supervisor_amount': f'{sb.supervisor_amount:.2f}',
        'subtotal_amount': f'{sb.subtotal_amount:.2f}',
        'sgst_amount': f'{sb.sgst_amount:.2f}',
        'cgst_amount': f'{sb.cgst_amount:.2f}',
        'grand_total': f'{sb.grand_total:.2f}',
        'include_carpenter': sb.include_carpenter,
        'include_mistri': sb.include_mistri,
        'include_labour': sb.include_labour,
        'include_supervisor': sb.include_supervisor,
        'active_category_count': sb.active_category_count,
        'include_gst': sb.include_gst,
        'apply_tds': sb.apply_tds,
        'tds_amount': f'{sb.tds_amount:.2f}',
        'net_payable': f'{sb.net_payable:.2f}',
    }


def _supply_item_dict(item: SupplyBillItem) -> dict:
    from .templatetags.billing_extras import clean_num

    return {
        'id': item.id,
        'description': item.description,
        'work_date': item.work_date.strftime('%Y-%m-%d') if item.work_date else '',
        'carpenter': clean_num(item.carpenter),
        'mistri': clean_num(item.mistri),
        'labour': clean_num(item.labour),
        'supervisor': clean_num(item.supervisor),
        'work_details': item.work_details,
        'machines_used': item.machines_used,
        'time_in': item.time_in.strftime('%H:%M') if item.time_in else '',
        'time_out': item.time_out.strftime('%H:%M') if item.time_out else '',
        'amount': f'{item.amount:.2f}',
        'update_url': reverse('billing:supply_bill_item_update', args=[item.id]),
        'delete_url': reverse('billing:supply_bill_item_delete', args=[item.id]),
    }


@billing_login_required
def supply_bill_list(request):
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    site_filter = request.GET.get('site', '').strip()
    query = request.GET.get('q', '').strip()

    qs = SupplyBill.objects.select_related('work_site').prefetch_related('items')
    if is_eng:
        qs = qs.filter(work_site__in=allowed_sites)
    if site_filter:
        qs = qs.filter(work_site_id=site_filter)
    if query:
        qs = qs.filter(
            Q(bill_number__icontains=query)
            | Q(client_name__icontains=query)
            | Q(building_name__icontains=query)
        )

    supply_bills = list(qs)
    sites = list(allowed_sites)
    import_form = SupplyExcelImportForm()
    if is_eng:
        import_form.fields['work_site'].queryset = allowed_sites
        import_form.fields['work_site'].empty_label = '-- Select Assigned Work Site --'
    return render(
        request,
        'billing/supply_bill_list.html',
        {
            'supply_bills': supply_bills,
            'sites': sites,
            'site_filter': site_filter,
            'query': query,
            'import_form': import_form,
        },
    )


@billing_login_required
def next_supply_bill_number_api(request):
    site_id = request.GET.get('site', '').strip()
    date_str = request.GET.get('date', '').strip()
    building = request.GET.get('building', '').strip()
    client = request.GET.get('client', '').strip()

    bill_date = _parse_date_input(date_str) or timezone.localdate()
    site = WorkSite.objects.filter(id=site_id).first() if site_id else None
    if _is_engineer_user(request.user):
        blocked = _require_site_access(request, site)
        if blocked:
            return blocked
    suggested = WorkSite.suggest_supply_bill_number(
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
def supply_bill_create(request, site_id=None):
    profile = CompanyProfile.get_default()
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    site = get_object_or_404(WorkSite, id=site_id) if site_id else None
    if site is None and request.GET.get('site'):
        site = WorkSite.objects.filter(id=request.GET.get('site')).first()
    if site is not None:
        blocked = _require_site_access(request, site)
        if blocked:
            return blocked
    elif is_eng and not allowed_sites.exists():
        return HttpResponseForbidden('No Work Sites have been assigned to your Engineer account yet.')
    elif is_eng and site is None and allowed_sites.count() == 1:
        site = allowed_sites.first()

    today = timezone.localdate()
    initial = {
        'contractor_name': profile.name,
        'contractor_tagline': profile.tagline,
        'contractor_address': profile.address,
        'contractor_phone': profile.phone,
        'contractor_email': profile.email,
        'contractor_gstin': profile.gstin,
        'bill_date': today,
        'bill_number': WorkSite.suggest_supply_bill_number(work_site=site, bill_date=today),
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
        form = SupplyBillForm(request.POST)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
        if form.is_valid():
            sb = form.save(commit=False)
            if is_eng:
                blocked = _require_site_access(request, sb.work_site)
                if blocked:
                    return blocked
            elif sb.work_site is None:
                sb.work_site = WorkSite.get_or_create_for_names(sb.client_name, sb.building_name)
            if not (sb.bill_number or '').strip():
                sb.bill_number = sb.work_site.suggest_next_supply_bill_number(bill_date=sb.bill_date)
            sb.save()
            SupplyBillItem.objects.create(
                supply_bill=sb,
                work_date=sb.bill_date,
                order=1,
            )
            messages.success(request, f'Created Supply Bill {sb.bill_number}.')
            return redirect('billing:supply_bill_detail', bill_id=sb.id)
    else:
        form = SupplyBillForm(initial=initial)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
            form.fields['work_site'].empty_label = '-- Select Assigned Work Site --'
    return render(request, 'billing/supply_bill_form.html', {'form': form, 'is_edit': False, 'site': site})


@billing_login_required
def supply_bill_edit(request, bill_id):
    sb = get_object_or_404(SupplyBill, id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    is_eng = _is_engineer_user(request.user)
    allowed_sites = _allowed_sites_queryset(request.user)
    if request.method == 'POST':
        form = SupplyBillForm(request.POST, instance=sb)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
        if form.is_valid():
            edited = form.save(commit=False)
            if is_eng:
                blocked = _require_site_access(request, edited.work_site)
                if blocked:
                    return blocked
            elif edited.work_site is None:
                edited.work_site = WorkSite.get_or_create_for_names(edited.client_name, edited.building_name)
            if not (edited.bill_number or '').strip():
                edited.bill_number = edited.work_site.suggest_next_supply_bill_number(bill_date=edited.bill_date)
            edited.save()
            messages.success(request, f'Updated Supply Bill {edited.bill_number}.')
            return redirect('billing:supply_bill_detail', bill_id=edited.id)
    else:
        form = SupplyBillForm(instance=sb)
        if is_eng:
            form.fields['work_site'].queryset = allowed_sites
            form.fields['work_site'].required = True
    return render(request, 'billing/supply_bill_form.html', {'form': form, 'is_edit': True, 'supply_bill': sb, 'site': sb.work_site})


@billing_login_required
@require_POST
def supply_bill_duplicate(request, bill_id):
    source = get_object_or_404(SupplyBill.objects.prefetch_related('items'), id=bill_id)
    blocked = _require_site_access(request, source.work_site)
    if blocked:
        return blocked
    target_date = timezone.localdate()
    next_no = WorkSite.suggest_supply_bill_number(
        work_site=source.work_site,
        building_name=source.building_name,
        client_name=source.client_name,
        bill_date=target_date,
    )
    with transaction.atomic():
        new_sb = SupplyBill.objects.create(
            work_site=source.work_site,
            contractor_name=source.contractor_name,
            contractor_tagline=source.contractor_tagline,
            contractor_address=source.contractor_address,
            contractor_phone=source.contractor_phone,
            contractor_email=source.contractor_email,
            contractor_gstin=source.contractor_gstin,
            client_name=source.client_name,
            building_name=source.building_name,
            bill_number=next_no,
            bill_date=target_date,
            carpenter_rate=source.carpenter_rate,
            mistri_rate=source.mistri_rate,
            labour_rate=source.labour_rate,
            supervisor_rate=source.supervisor_rate,
            include_carpenter=source.include_carpenter,
            include_mistri=source.include_mistri,
            include_labour=source.include_labour,
            include_supervisor=source.include_supervisor,
            sgst_rate=source.sgst_rate,
            cgst_rate=source.cgst_rate,
            include_gst=source.include_gst,
            apply_tds=source.apply_tds,
            notes=source.notes,
        )
        for item in source.items.all():
            SupplyBillItem.objects.create(
                supply_bill=new_sb,
                description=item.description,
                work_date=item.work_date,
                carpenter=item.carpenter,
                mistri=item.mistri,
                labour=item.labour,
                supervisor=item.supervisor,
                work_details=item.work_details,
                machines_used=item.machines_used,
                time_in=item.time_in,
                time_out=item.time_out,
                order=item.order,
            )
    messages.success(request, f'Duplicated Supply Bill as "{new_sb.bill_number}".')
    return redirect('billing:supply_bill_detail', bill_id=new_sb.id)


@billing_login_required
@require_POST
def supply_bill_delete(request, bill_id):
    sb = get_object_or_404(SupplyBill, id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    site_id = sb.work_site_id
    label = sb.bill_number
    sb.delete()
    messages.success(request, f'Deleted Supply Bill "{label}".')
    if site_id and request.POST.get('next') == 'site':
        return redirect('billing:work_site_detail', site_id=site_id)
    return redirect('billing:supply_bill_list')


@billing_login_required
def supply_bill_detail(request, bill_id):
    sb = get_object_or_404(SupplyBill.objects.prefetch_related('items'), id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    return render(
        request,
        'billing/supply_bill_detail.html',
        {
            'supply_bill': sb,
            'today_str': timezone.localdate().strftime('%Y-%m-%d'),
        },
    )


@billing_login_required
def supply_bill_print(request, bill_id):
    sb = get_object_or_404(SupplyBill.objects.prefetch_related('items'), id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    sheets = request.GET.get('sheets', 'all')
    if sheets not in ('all', 'abstract', 'log'):
        sheets = 'all'
    paper = request.GET.get('paper', 'a4').lower()
    if paper not in ('a4', 'letter'):
        paper = 'a4'
    letterpad = request.GET.get('letterpad', '0') == '1'
    return render(
        request,
        'billing/supply_bill_print.html',
        {
            'supply_bill': sb,
            'sheets': sheets,
            'paper': paper,
            'letterpad': letterpad,
        },
    )


@billing_login_required
def supply_bill_export_excel(request, bill_id):
    sb = get_object_or_404(SupplyBill.objects.prefetch_related('items'), id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    wb = export_supply_bill_to_workbook(sb, paper_size=request.GET.get('paper', 'a4'))
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    safe_name = re.sub(r'[^A-Za-z0-9._-]+', '_', f'{sb.client_name}_{sb.building_name}_{sb.bill_number}_Supply').strip('_')
    resp = HttpResponse(
        buf.getvalue(),
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    resp['Content-Disposition'] = f'attachment; filename="{safe_name}.xlsx"'
    return resp


@billing_login_required
@require_POST
def supply_bill_import_excel(request):
    is_eng = _is_engineer_user(request.user)
    form = SupplyExcelImportForm(request.POST, request.FILES)
    if is_eng:
        form.fields['work_site'].queryset = _allowed_sites_queryset(request.user)
        form.fields['work_site'].required = True
    if form.is_valid():
        work_site = form.cleaned_data.get('work_site')
        if is_eng:
            blocked = _require_site_access(request, work_site)
            if blocked:
                return blocked
        try:
            sb = import_supply_bill_from_workbook(request.FILES['excel_file'], work_site=work_site)
            messages.success(
                request,
                f'Imported Supply Bill "{sb.bill_number}" with {sb.items.count()} entries.',
            )
            return redirect('billing:supply_bill_detail', bill_id=sb.id)
        except Exception as exc:
            messages.error(request, f'Could not parse Supply Excel file: {exc}')
    else:
        messages.error(request, 'Please select a valid .xlsx file.')
    next_site = request.POST.get('work_site')
    if next_site:
        return redirect('billing:work_site_detail', site_id=next_site)
    return redirect('billing:supply_bill_list')


@billing_login_required
@require_POST
def supply_bill_update_rates(request, bill_id):
    sb = get_object_or_404(SupplyBill.objects.prefetch_related('items'), id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    for _, _, inc_field, rate_field in SupplyBill.MANPOWER_CATEGORIES:
        if rate_field in data:
            setattr(sb, rate_field, _dec(data.get(rate_field), Decimal('0.00')))
        if inc_field in data:
            setattr(sb, inc_field, _as_bool(data.get(inc_field)))
    if 'include_gst' in data:
        sb.include_gst = _as_bool(data.get('include_gst'))
    if 'apply_tds' in data:
        sb.apply_tds = _as_bool(data.get('apply_tds'))
    sb.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'summary': _supply_bill_summary_dict(sb),
            'item_amounts': {str(item.id): f'{item.amount:.2f}' for item in sb.items.all()},
        })
    return redirect('billing:supply_bill_detail', bill_id=sb.id)


@billing_login_required
@require_POST
def supply_bill_item_add(request, bill_id):
    sb = get_object_or_404(SupplyBill, id=bill_id)
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    data = _payload(request)
    with transaction.atomic():
        next_order = _next_order_for_insert(sb.items, data.get('after_id'))
        item = SupplyBillItem.objects.create(
            supply_bill=sb,
            description=(data.get('description') or '').strip(),
            work_date=_parse_date_input(data.get('work_date')),
            carpenter=_dec(data.get('carpenter'), Decimal('0')),
            mistri=_dec(data.get('mistri'), Decimal('0')),
            labour=_dec(data.get('labour'), Decimal('0')),
            supervisor=_dec(data.get('supervisor'), Decimal('0')),
            work_details=(data.get('work_details') or '').strip(),
            machines_used=(data.get('machines_used') or '').strip(),
            time_in=_parse_time_input(data.get('time_in')),
            time_out=_parse_time_input(data.get('time_out')),
            order=next_order,
        )
    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'item': _supply_item_dict(item),
            'summary': _supply_bill_summary_dict(sb),
        })
    return redirect('billing:supply_bill_detail', bill_id=sb.id)


@billing_login_required
@require_POST
def supply_bill_item_update(request, item_id):
    item = get_object_or_404(SupplyBillItem, id=item_id)
    blocked = _require_site_access(request, item.supply_bill.work_site)
    if blocked:
        return blocked
    data = _payload(request)

    if 'description' in data:
        item.description = str(data.get('description') or '').strip()
    if 'work_date' in data:
        item.work_date = _parse_date_input(data.get('work_date'))
    if 'carpenter' in data:
        item.carpenter = _dec(data.get('carpenter'), Decimal('0'))
    if 'mistri' in data:
        item.mistri = _dec(data.get('mistri'), Decimal('0'))
    if 'labour' in data:
        item.labour = _dec(data.get('labour'), Decimal('0'))
    if 'supervisor' in data:
        item.supervisor = _dec(data.get('supervisor'), Decimal('0'))
    if 'work_details' in data:
        item.work_details = str(data.get('work_details') or '').strip()
    if 'machines_used' in data:
        item.machines_used = str(data.get('machines_used') or '').strip()
    if 'time_in' in data:
        item.time_in = _parse_time_input(data.get('time_in'))
    if 'time_out' in data:
        item.time_out = _parse_time_input(data.get('time_out'))
    item.save()

    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'item': _supply_item_dict(item),
            'summary': _supply_bill_summary_dict(item.supply_bill),
        })
    return redirect('billing:supply_bill_detail', bill_id=item.supply_bill_id)


@billing_login_required
@require_POST
def supply_bill_item_delete(request, item_id):
    item = get_object_or_404(SupplyBillItem, id=item_id)
    sb = item.supply_bill
    blocked = _require_site_access(request, sb.work_site)
    if blocked:
        return blocked
    item.delete()
    if _is_ajax(request):
        return JsonResponse({
            'ok': True,
            'summary': _supply_bill_summary_dict(sb),
        })
    return redirect('billing:supply_bill_detail', bill_id=sb.id)


