from django.contrib import admin

from .models import (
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
)


@admin.register(CompanyProfile)
class CompanyProfileAdmin(admin.ModelAdmin):
    list_display = ('name', 'phone', 'email')


class BillInline(admin.TabularInline):
    model = Bill
    fields = ('bill_number', 'bill_date', 'client_name', 'building_name')
    extra = 0


@admin.register(WorkSite)
class WorkSiteAdmin(admin.ModelAdmin):
    list_display = ('name', 'site_code', 'client_name', 'location', 'status')
    list_filter = ('status',)
    search_fields = ('name', 'site_code', 'client_name', 'location')
    inlines = [BillInline]


class AbstractItemInline(admin.TabularInline):
    model = AbstractItem
    extra = 0


class MeasurementSectionInline(admin.TabularInline):
    model = MeasurementSection
    extra = 0


class SteelSectionInline(admin.TabularInline):
    model = SteelSection
    extra = 0


@admin.register(Bill)
class BillAdmin(admin.ModelAdmin):
    list_display = ('bill_number', 'work_site', 'client_name', 'building_name', 'bill_date')
    list_filter = ('work_site',)
    search_fields = ('bill_number', 'client_name', 'building_name')
    inlines = [AbstractItemInline, MeasurementSectionInline, SteelSectionInline]


@admin.register(MeasurementSection)
class MeasurementSectionAdmin(admin.ModelAdmin):
    list_display = ('title', 'bill', 'serial_no')


@admin.register(MeasurementRow)
class MeasurementRowAdmin(admin.ModelAdmin):
    list_display = ('particulars', 'section', 'nos_1', 'nos_2', 'length', 'breadth', 'height')


@admin.register(SteelSection)
class SteelSectionAdmin(admin.ModelAdmin):
    list_display = ('title', 'bill', 'serial_no')


@admin.register(SteelRow)
class SteelRowAdmin(admin.ModelAdmin):
    list_display = ('description', 'section', 'diameter', 'no_of_bars', 'cutting_length')


@admin.register(ShowcaseProject)
class ShowcaseProjectAdmin(admin.ModelAdmin):
    list_display = ('title', 'client_name', 'category', 'location', 'is_featured', 'display_order')
    list_filter = ('category', 'is_featured')


@admin.register(ClientReview)
class ClientReviewAdmin(admin.ModelAdmin):
    list_display = ('client_name', 'company_or_role', 'rating', 'is_published', 'display_order')
    list_filter = ('is_published', 'rating')


@admin.register(ClientInquiry)
class ClientInquiryAdmin(admin.ModelAdmin):
    list_display = ('name', 'company_name', 'phone', 'project_type', 'status', 'created_at')
    list_filter = ('status',)


@admin.register(RateListItem)
class RateListItemAdmin(admin.ModelAdmin):
    list_display = ('serial_no', 'description', 'unit', 'rate', 'supports_height_escalation', 'is_active', 'order')
    list_filter = ('is_active', 'supports_height_escalation')


class QuotationItemInline(admin.TabularInline):
    model = QuotationItem
    extra = 0


@admin.register(SiteQuotation)
class SiteQuotationAdmin(admin.ModelAdmin):
    list_display = ('quotation_number', 'work_site', 'client_name', 'site_name', 'status', 'quotation_date')
    list_filter = ('status', 'quotation_mode', 'work_site')
    search_fields = ('quotation_number', 'client_name', 'site_name')
    inlines = [QuotationItemInline]


@admin.register(IndividualPayment)
class IndividualPaymentAdmin(admin.ModelAdmin):
    list_display = ('person_name', 'payment_date', 'amount', 'payment_mode', 'work_site', 'reason')
    list_filter = ('payment_mode', 'work_site', 'payment_date')
    search_fields = ('person_name', 'reason', 'reference_no')

