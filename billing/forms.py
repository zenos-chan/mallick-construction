from django import forms

from .models import (
    Bill,
    ClientInquiry,
    ClientReview,
    CompanyProfile,
    IndividualPayment,
    RateListItem,
    ShowcaseProject,
    SiteQuotation,
    SupplyBill,
    WorkSite,
)


class CompanyProfileForm(forms.ModelForm):
    class Meta:
        model = CompanyProfile
        fields = [
            'name',
            'tagline',
            'address',
            'phone',
            'email',
            'gstin',
            'years_experience',
            'projects_completed',
            'service_area',
            'about_summary',
        ]
        widgets = {
            'address': forms.Textarea(attrs={'rows': 2}),
            'about_summary': forms.Textarea(attrs={'rows': 3}),
        }


class WorkSiteForm(forms.ModelForm):
    class Meta:
        model = WorkSite
        fields = [
            'name',
            'site_code',
            'client_name',
            'location',
            'status',
            'default_sgst_rate',
            'default_cgst_rate',
            'notes',
        ]
        widgets = {
            'notes': forms.Textarea(attrs={'rows': 2}),
        }


class BillForm(forms.ModelForm):
    class Meta:
        model = Bill
        fields = [
            'work_site',
            'client_name',
            'building_name',
            'bill_number',
            'bill_date',
            'sgst_rate',
            'cgst_rate',
            'apply_tds',
            'contractor_name',
            'contractor_tagline',
            'contractor_address',
            'contractor_phone',
            'contractor_email',
            'contractor_gstin',
            'notes',
        ]
        widgets = {
            'bill_date': forms.DateInput(attrs={'type': 'date'}),
            'contractor_address': forms.Textarea(attrs={'rows': 2}),
            'notes': forms.Textarea(attrs={'rows': 2}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['bill_number'].required = False
        self.fields['bill_number'].help_text = (
            'Auto-generated from Work Site & Year; edit freely or leave blank to auto-generate.'
        )
        self.fields['apply_tds'].help_text = 'Optional 1% TDS cut calculated on Abstract Subtotal (before GST).'


class ExcelImportForm(forms.Form):
    excel_file = forms.FileField(
        label='Select Excel Bill (.xlsx)',
        help_text='Upload a workbook matching the AQ_RA_2.xlsx format (ABSTRACT, MEASUREMENT, SARIYA sheets).',
    )
    work_site = forms.ModelChoiceField(
        queryset=WorkSite.objects.all(),
        required=False,
        empty_label='Auto-match or create Work Site from Excel',
    )

    def clean_excel_file(self):
        f = self.cleaned_data['excel_file']
        if not f.name.lower().endswith('.xlsx'):
            raise forms.ValidationError('Please upload a valid .xlsx Excel file.')
        return f


class ClientInquiryForm(forms.ModelForm):
    PROJECT_TYPE_CHOICES = [
        ('Commercial Building / RCC', 'Commercial Building / RCC'),
        ('Industrial Shed / Warehouse', 'Industrial Shed / Warehouse'),
        ('Residential Home / Apartment', 'Residential Home / Apartment'),
        ('Steel / Bar Bending Work', 'Steel / Bar Bending Work'),
        ('Renovation / Civil Contracting', 'Renovation / Civil Contracting'),
    ]

    project_type = forms.ChoiceField(
        choices=[('', 'Select Project Type (Optional)')] + PROJECT_TYPE_CHOICES,
        required=False,
    )

    class Meta:
        model = ClientInquiry
        fields = [
            'name',
            'company_name',
            'phone',
            'email',
            'project_type',
            'location',
            'estimated_area',
            'message',
        ]
        widgets = {
            'name': forms.TextInput(attrs={'placeholder': 'Your Full Name *'}),
            'company_name': forms.TextInput(attrs={'placeholder': 'Company / Organization (Optional)'}),
            'phone': forms.TextInput(attrs={'placeholder': 'Phone / WhatsApp Number *'}),
            'email': forms.EmailInput(attrs={'placeholder': 'Email Address (Optional)'}),
            'location': forms.TextInput(attrs={'placeholder': 'Site Location (e.g. Raipur, Kumhari)'}),
            'estimated_area': forms.TextInput(attrs={'placeholder': 'Approx. Area (e.g. 5,000 Sq.ft)'}),
            'message': forms.Textarea(attrs={'rows': 4, 'placeholder': 'Tell us about your construction requirements, timeline, or BOQ...'}),
        }


class ShowcaseProjectForm(forms.ModelForm):
    IMAGE_CHOICES = [
        ('billing/images/project-commercial.jpg', 'Commercial RCC Building'),
        ('billing/images/project-industrial.jpg', 'Industrial Warehouse & Shed'),
        ('billing/images/hero-construction.jpg', 'Active RCC & Steel Site'),
    ]

    image_filename = forms.ChoiceField(choices=IMAGE_CHOICES, required=False, label='Cover Photo')

    class Meta:
        model = ShowcaseProject
        fields = [
            'title',
            'client_name',
            'location',
            'category',
            'completion_year',
            'area_or_scope',
            'summary',
            'image_filename',
            'is_featured',
            'display_order',
        ]
        widgets = {
            'summary': forms.Textarea(attrs={'rows': 2}),
        }


class ClientReviewForm(forms.ModelForm):
    RATING_CHOICES = [(5, '5 Stars'), (4, '4 Stars'), (3, '3 Stars')]
    rating = forms.TypedChoiceField(choices=RATING_CHOICES, coerce=int, initial=5)

    class Meta:
        model = ClientReview
        fields = ['client_name', 'company_or_role', 'project_name', 'rating', 'quote', 'is_published', 'display_order']
        widgets = {
            'quote': forms.Textarea(attrs={'rows': 3}),
        }


class SiteQuotationForm(forms.ModelForm):
    load_rate_list = forms.BooleanField(
        required=False,
        initial=True,
        label='Pre-load 2026 Reference Rate List items (RATE_LIST_2026.xlsm)',
        help_text='Automatically populate the quotation with the 12 standard items and rates from RATE_LIST_2026.xlsm.',
    )

    class Meta:
        model = SiteQuotation
        fields = [
            'quotation_number',
            'quotation_date',
            'subject',
            'status',
            'contractor_name',
            'contractor_tagline',
            'contractor_address',
            'contractor_phone',
            'contractor_email',
            'contractor_gstin',
            'terms_and_conditions',
            'notes',
        ]
        widgets = {
            'quotation_date': forms.DateInput(attrs={'type': 'date'}),
            'contractor_address': forms.Textarea(attrs={'rows': 2}),
            'terms_and_conditions': forms.Textarea(attrs={'rows': 4}),
            'notes': forms.Textarea(attrs={'rows': 2}),
        }

    def __init__(self, *args, is_edit: bool = False, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['quotation_number'].required = False
        self.fields['quotation_number'].help_text = (
            'Auto-generated from Work Site & Year (e.g. SITE/2026/QTN-01); edit freely or leave blank.'
        )
        if is_edit:
            self.fields.pop('load_rate_list', None)


class RateListItemForm(forms.ModelForm):
    class Meta:
        model = RateListItem
        fields = ['serial_no', 'description', 'unit', 'rate', 'supports_height_escalation', 'is_active', 'order']


class IndividualPaymentForm(forms.ModelForm):
    class Meta:
        model = IndividualPayment
        fields = [
            'person_name',
            'payment_date',
            'amount',
            'payment_mode',
            'work_site',
            'reference_no',
            'reason',
        ]
        widgets = {
            'person_name': forms.TextInput(
                attrs={
                    'placeholder': 'e.g. Ramesh Kumar',
                    'list': 'payment-person-suggestions',
                    'autocomplete': 'off',
                }
            ),
            'payment_date': forms.DateInput(attrs={'type': 'date'}),
            'amount': forms.NumberInput(attrs={'step': '0.01', 'min': '0.01', 'placeholder': '0.00'}),
            'reference_no': forms.TextInput(attrs={'placeholder': 'Optional UTR / Voucher / Cheque No.'}),
            'reason': forms.TextInput(
                attrs={'placeholder': 'e.g. Weekly labour advance, Site supervisor payment, Material transport...'}
            ),
        }

    def clean_person_name(self):
        val = (self.cleaned_data.get('person_name') or '').strip()
        if not val:
            raise forms.ValidationError('Please enter the person name.')
        return val

    def clean_reason(self):
        val = (self.cleaned_data.get('reason') or '').strip()
        if not val:
            raise forms.ValidationError('Please provide a reason for the payment.')
        return val

    def clean_amount(self):
        val = self.cleaned_data.get('amount')
        if val is None or val <= 0:
            raise forms.ValidationError('Payment amount must be greater than zero.')
        return val


class SupplyBillForm(forms.ModelForm):
    class Meta:
        model = SupplyBill
        fields = [
            'work_site',
            'client_name',
            'building_name',
            'bill_number',
            'bill_date',
            'period_from',
            'period_to',
            'include_carpenter',
            'include_mistri',
            'include_labour',
            'include_supervisor',
            'carpenter_rate',
            'mistri_rate',
            'labour_rate',
            'supervisor_rate',
            'sgst_rate',
            'cgst_rate',
            'include_gst',
            'apply_tds',
            'contractor_name',
            'contractor_tagline',
            'contractor_address',
            'contractor_phone',
            'contractor_email',
            'contractor_gstin',
            'notes',
        ]
        widgets = {
            'bill_date': forms.DateInput(attrs={'type': 'date'}),
            'period_from': forms.DateInput(attrs={'type': 'date'}),
            'period_to': forms.DateInput(attrs={'type': 'date'}),
            'contractor_address': forms.Textarea(attrs={'rows': 2}),
            'notes': forms.Textarea(attrs={'rows': 2}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.fields['bill_number'].required = False
        self.fields['bill_number'].help_text = (
            'Auto-generated from Work Site & Year (e.g. SITE/2026/SUP-01); edit freely or leave blank.'
        )
        self.fields['apply_tds'].help_text = 'Optional 1% TDS cut calculated on Supply Subtotal (before GST).'


class SupplyExcelImportForm(forms.Form):
    excel_file = forms.FileField(
        label='Select Supply Sheet (.xlsx)',
        help_text='Upload a workbook matching supply_ref.xlsx (Description, Date, Carpenter, Mistri, Labour, Supervisor, Work Details, Machines Used, Time in, Time out).',
    )
    work_site = forms.ModelChoiceField(
        queryset=WorkSite.objects.all(),
        required=False,
        empty_label='Auto-match or create Work Site',
    )

    def clean_excel_file(self):
        f = self.cleaned_data['excel_file']
        if not f.name.lower().endswith('.xlsx'):
            raise forms.ValidationError('Please upload a valid .xlsx Excel file.')
        return f

