from django import forms

from .models import Bill, ClientInquiry, ClientReview, CompanyProfile, ShowcaseProject, WorkSite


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
