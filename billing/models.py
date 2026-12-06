import ast
import operator
import re
from decimal import Decimal, ROUND_HALF_UP

from django.conf import settings
from django.db import models
from django.utils import timezone


STEEL_DIAMETERS = [8, 10, 12, 16, 20, 25, 28, 32]

STEEL_UNIT_WEIGHTS = {
    8: Decimal('0.395'),
    10: Decimal('0.62'),
    12: Decimal('0.89'),
    16: Decimal('1.58'),
    20: Decimal('2.47'),
    25: Decimal('3.858'),
    28: Decimal('4.839'),
    32: Decimal('6.32'),
}

_SAFE_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: operator.truediv,
}


def parse_calc_nos(expr: str) -> Decimal | None:
    """Safely evaluate bar-count expressions like '16x10' or '10x17 + 4'."""
    if not expr or not str(expr).strip():
        return None
    cleaned = str(expr).strip().replace('×', '*').replace('x', '*').replace('X', '*')
    try:
        tree = ast.parse(cleaned, mode='eval')
    except SyntaxError:
        return None

    def _eval(node):
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return Decimal(str(node.value))
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            val = _eval(node.operand)
            return val if isinstance(node.op, ast.UAdd) else -val
        if isinstance(node, ast.BinOp) and type(node.op) in _SAFE_OPS:
            left = _eval(node.left)
            right = _eval(node.right)
            if isinstance(node.op, ast.Div) and right == 0:
                raise ValueError('Division by zero')
            return _SAFE_OPS[type(node.op)](left, right)
        raise ValueError('Unsupported expression')

    try:
        result = _eval(tree)
        return result.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP) if result % 1 else result.quantize(Decimal('1'))
    except (ValueError, ArithmeticError):
        return None


def quantize_2(val: Decimal) -> Decimal:
    return Decimal(val).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)


class CompanyProfile(models.Model):
    """Default contractor details printed at the top of every sheet."""

    name = models.CharField(max_length=200, default='MALLICK CONSTRUCTION')
    tagline = models.CharField(max_length=200, default='Contractor')
    address = models.CharField(
        max_length=350,
        default='Mana, word no. 15 Block -18, H No. 152, Mana Camp, Raipur Chhattisgarh 492005',
    )
    phone = models.CharField(max_length=100, default='8085407804, 7797775199')
    email = models.CharField(max_length=150, default='Parikshitmallicxxx@gamil.com')
    gstin = models.CharField(max_length=50, blank=True, default='')
    years_experience = models.PositiveIntegerField('Years of Experience', default=12)
    projects_completed = models.PositiveIntegerField('Projects Delivered', default=45)
    service_area = models.CharField('Service Area', max_length=200, default='Raipur & Across Chhattisgarh')
    about_summary = models.TextField(
        'Public Company Bio',
        blank=True,
        default=(
            'Mallick Construction is a Raipur-based civil engineering and contracting firm delivering '
            'industrial sheds, commercial buildings, RCC structures, and precision bar-bending steel work '
            'with transparent measurement-backed billing and on-schedule execution.'
        ),
    )

    class Meta:
        verbose_name = 'Company Profile'
        verbose_name_plural = 'Company Profile'

    def __str__(self) -> str:
        return self.name

    @classmethod
    def get_default(cls) -> 'CompanyProfile':
        profile = cls.objects.first()
        if profile is None:
            profile = cls.objects.create()
        return profile


class WorkSite(models.Model):
    """A construction work site / project grouping multiple R.A. Bills."""

    STATUS_ACTIVE = 'ACTIVE'
    STATUS_COMPLETED = 'COMPLETED'
    STATUS_ON_HOLD = 'ON_HOLD'
    STATUS_CHOICES = [
        (STATUS_ACTIVE, 'Active'),
        (STATUS_COMPLETED, 'Completed'),
        (STATUS_ON_HOLD, 'On Hold'),
    ]

    name = models.CharField('Work Site / Building Name', max_length=200)
    site_code = models.CharField('Site Code', max_length=50, blank=True, default='')
    client_name = models.CharField('Client / Company Name', max_length=200)
    location = models.CharField('Site Location / Address', max_length=300, blank=True, default='')
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=STATUS_ACTIVE)
    default_sgst_rate = models.DecimalField('Default S GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    default_cgst_rate = models.DecimalField('Default C GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    notes = models.TextField(blank=True, default='')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['status', '-updated_at', 'name']

    def __str__(self) -> str:
        if self.site_code:
            return f'[{self.site_code}] {self.client_name} — {self.name}'
        return f'{self.client_name} — {self.name}'

    @property
    def total_subtotal(self) -> Decimal:
        return sum((b.subtotal_amount for b in self.bills.all()), Decimal('0.00'))

    @property
    def total_gst(self) -> Decimal:
        return sum((b.sgst_amount + b.cgst_amount for b in self.bills.all()), Decimal('0.00'))

    @property
    def total_billed(self) -> Decimal:
        return sum((b.grand_total for b in self.bills.all()), Decimal('0.00'))

    @property
    def total_steel_weight_kg(self) -> Decimal:
        return sum((b.total_steel_weight_kg for b in self.bills.all()), Decimal('0'))

    @property
    def total_steel_weight_mt(self) -> Decimal:
        return self.total_steel_weight_kg / Decimal('1000')

    @property
    def latest_bill(self):
        return self.bills.order_by('-bill_date', '-id').first()

    @property
    def total_supply_billed(self) -> Decimal:
        return sum((sb.grand_total for sb in self.supply_bills.all()), Decimal('0.00'))

    def get_site_prefix(self) -> str:
        """Return a short uppercase site code for dynamic R.A. Bill numbering."""
        if self.site_code and self.site_code.strip():
            cleaned = re.sub(r'[^A-Za-z0-9-]+', '-', self.site_code.strip().upper()).strip('-')
            if cleaned:
                return cleaned
        tokens = re.findall(r'[A-Za-z0-9]+', (self.name or '').upper())
        if not tokens:
            return 'SITE'
        joined = '-'.join(tokens)
        if len(joined) <= 12:
            return joined
        compact = f'{tokens[0][:4]}-' + ''.join(t[0] for t in tokens[1:])
        return compact[:12].strip('-')

    def _suggest_next_doc_number(self, queryset, doc_field: str, tag: str, doc_date=None) -> str:
        """Generate dynamic site+year document number like 'RW-02/2026/RA-01' or 'RW-02/2026/QTN-01'."""
        target_date = doc_date or timezone.localdate()
        year = target_date.year

        max_seq = 0
        pattern = re.compile(rf'{re.escape(tag)}[-.\s/]*(\d+)', re.IGNORECASE)
        for dno in queryset.values_list(doc_field, flat=True):
            if not dno:
                continue
            m = pattern.search(dno)
            if not m and tag == 'RA':
                m = re.search(r'(?:No\.?\s*)(\d+)\s*$', dno, re.IGNORECASE)
            if m:
                max_seq = max(max_seq, int(m.group(1)))

        seq = max(queryset.count() + 1, max_seq + 1)
        prefix = self.get_site_prefix()
        candidate = f'{prefix}/{year}/{tag}-{seq:02d}'
        while queryset.filter(**{doc_field: candidate}).exists():
            seq += 1
            candidate = f'{prefix}/{year}/{tag}-{seq:02d}'
        return candidate

    def suggest_next_bill_number(self, bill_date=None) -> str:
        """Generate dynamic site+year RA bill number like 'RW-02/2026/RA-01'."""
        target_date = bill_date or timezone.localdate()
        return self._suggest_next_doc_number(
            self.bills.filter(bill_date__year=target_date.year),
            doc_field='bill_number',
            tag='RA',
            doc_date=target_date,
        )

    def suggest_next_quotation_number(self, quotation_date=None) -> str:
        """Generate dynamic site+year Quotation number like 'RW-02/2026/QTN-01'."""
        target_date = quotation_date or timezone.localdate()
        return self._suggest_next_doc_number(
            self.quotations.filter(quotation_date__year=target_date.year),
            doc_field='quotation_number',
            tag='QTN',
            doc_date=target_date,
        )

    def suggest_next_supply_bill_number(self, bill_date=None) -> str:
        """Generate dynamic site+year Supply Bill number like 'RW-02/2026/SUP-01'."""
        target_date = bill_date or timezone.localdate()
        return self._suggest_next_doc_number(
            self.supply_bills.filter(bill_date__year=target_date.year),
            doc_field='bill_number',
            tag='SUP',
            doc_date=target_date,
        )

    @classmethod
    def _suggest_fallback_doc_number(cls, tag: str, site_label: str = '', client_name: str = '', doc_date=None) -> str:
        year = (doc_date or timezone.localdate()).year
        tokens = re.findall(r'[A-Za-z0-9]+', (site_label or client_name or 'MC').upper())
        prefix = '-'.join(tokens)[:12].strip('-') if tokens else 'MC'
        return f'{prefix}/{year}/{tag}-01'

    @classmethod
    def suggest_bill_number(cls, work_site=None, building_name: str = '', client_name: str = '', bill_date=None) -> str:
        if work_site is not None:
            return work_site.suggest_next_bill_number(bill_date=bill_date)
        return cls._suggest_fallback_doc_number('RA', building_name, client_name, bill_date)

    @classmethod
    def suggest_quotation_number(cls, work_site=None, site_name: str = '', client_name: str = '', quotation_date=None) -> str:
        if work_site is not None:
            return work_site.suggest_next_quotation_number(quotation_date=quotation_date)
        return cls._suggest_fallback_doc_number('QTN', site_name, client_name, quotation_date)

    @classmethod
    def suggest_supply_bill_number(cls, work_site=None, building_name: str = '', client_name: str = '', bill_date=None) -> str:
        if work_site is not None:
            return work_site.suggest_next_supply_bill_number(bill_date=bill_date)
        return cls._suggest_fallback_doc_number('SUP', building_name, client_name, bill_date)

    @classmethod
    def get_or_create_for_names(cls, client_name: str, building_name: str) -> 'WorkSite':
        c_clean = (client_name or 'Client').strip()
        b_clean = (building_name or 'Work Site').strip()
        existing = cls.objects.filter(client_name__iexact=c_clean, name__iexact=b_clean).first()
        if existing:
            return existing
        return cls.objects.create(client_name=c_clean, name=b_clean)


class Bill(models.Model):
    """A construction Running Account (R.A.) Bill with Abstract, Measurement, and Sariya sheets."""

    work_site = models.ForeignKey(
        WorkSite,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='bills',
        verbose_name='Work Site',
    )
    contractor_name = models.CharField(max_length=200, default='MALLICK CONSTRUCTION')
    contractor_tagline = models.CharField(max_length=200, default='Contractor')
    contractor_address = models.CharField(
        max_length=350,
        default='Mana, word no. 15 Block -18, H No. 152, Mana Camp, Raipur Chhattisgarh 492005',
    )
    contractor_phone = models.CharField(max_length=100, default='8085407804, 7797775199')
    contractor_email = models.CharField(max_length=150, default='Parikshitmallicxxx@gamil.com')
    contractor_gstin = models.CharField(max_length=50, blank=True, default='')

    client_name = models.CharField('Name of the Company', max_length=200)
    building_name = models.CharField('Building / Project', max_length=200)
    bill_number = models.CharField('R.A. Bill No.', max_length=100, blank=True, default='')
    bill_date = models.DateField(default=timezone.localdate)

    sgst_rate = models.DecimalField('S GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    cgst_rate = models.DecimalField('C GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    apply_tds = models.BooleanField('Deduct 1% TDS', default=False)
    notes = models.TextField(blank=True, default='')

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-bill_date', '-id']

    def save(self, *args, **kwargs):
        if not (self.bill_number or '').strip():
            self.bill_number = WorkSite.suggest_bill_number(
                work_site=self.work_site,
                building_name=self.building_name,
                client_name=self.client_name,
                bill_date=self.bill_date,
            )
        super().save(*args, **kwargs)

    def __str__(self) -> str:
        return f'{self.client_name} — {self.building_name} ({self.bill_number})'

    @property
    def subtotal_amount(self) -> Decimal:
        total = Decimal('0.00')
        for item in self.abstract_items.all():
            total += item.amount
        return total

    @property
    def sgst_amount(self) -> Decimal:
        return (self.subtotal_amount * self.sgst_rate) / Decimal('100')

    @property
    def cgst_amount(self) -> Decimal:
        return (self.subtotal_amount * self.cgst_rate) / Decimal('100')

    @property
    def grand_total(self) -> Decimal:
        return self.subtotal_amount + self.sgst_amount + self.cgst_amount

    TDS_RATE = Decimal('1.00')

    @property
    def tds_amount(self) -> Decimal:
        if not self.apply_tds:
            return Decimal('0.00')
        return (self.subtotal_amount * self.TDS_RATE) / Decimal('100')

    @property
    def net_payable(self) -> Decimal:
        return self.grand_total - self.tds_amount

    @property
    def total_measurement_qty(self) -> Decimal:
        total = Decimal('0')
        for sec in self.measurement_sections.all():
            total += sec.total_quantity
        return total

    @property
    def steel_weights_by_dia(self) -> dict[int, Decimal]:
        totals = {d: Decimal('0') for d in STEEL_DIAMETERS}
        for sec in self.steel_sections.all():
            sec_weights = sec.weights_by_dia
            for d in STEEL_DIAMETERS:
                totals[d] += sec_weights[d]
        return totals

    @property
    def total_steel_weight_kg(self) -> Decimal:
        return sum(self.steel_weights_by_dia.values(), Decimal('0'))

    @property
    def total_steel_weight_mt(self) -> Decimal:
        return self.total_steel_weight_kg / Decimal('1000')


class MeasurementSection(models.Model):
    """A named section on the MEASUREMENT sheet (e.g., Building C 76, Bathroom & Servent Room)."""

    bill = models.ForeignKey(Bill, on_delete=models.CASCADE, related_name='measurement_sections')
    serial_no = models.PositiveIntegerField(default=1)
    title = models.CharField(max_length=250)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return f'{self.title} ({self.bill.bill_number})'

    @property
    def total_quantity(self) -> Decimal:
        return sum((row.quantity for row in self.rows.all()), Decimal('0'))


class MeasurementRow(models.Model):
    """A single measurement entry: Quantity = Nos1 * Nos2 * Length * Breadth * Height (or Nos1 * Nos2 when L/B/H are omitted)."""

    section = models.ForeignKey(MeasurementSection, on_delete=models.CASCADE, related_name='rows')
    serial_no = models.CharField(max_length=20, blank=True, default='')
    particulars = models.CharField(max_length=250, blank=True, default='')
    nos_1 = models.DecimalField(max_digits=12, decimal_places=3, null=True, blank=True, default=Decimal('1'))
    nos_2 = models.DecimalField(max_digits=12, decimal_places=3, null=True, blank=True, default=Decimal('1'))
    length = models.DecimalField(max_digits=12, decimal_places=4, null=True, blank=True)
    breadth = models.DecimalField(max_digits=12, decimal_places=4, null=True, blank=True)
    height = models.DecimalField(max_digits=12, decimal_places=4, null=True, blank=True)
    remark = models.CharField(max_length=250, blank=True, default='')
    is_header = models.BooleanField(default=False)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return self.particulars or f'Row {self.pk}'

    @property
    def quantity(self) -> Decimal:
        if self.is_header:
            return Decimal('0')
        values = (self.nos_1, self.nos_2, self.length, self.breadth, self.height)
        if all(v is None for v in values):
            return Decimal('0')
        qty = Decimal('1')
        for val in values:
            if val is not None:
                qty *= val
        return qty


class SteelSection(models.Model):
    """A named section on the SARIYA sheet (e.g., Steel 3.6, Steel 6.9)."""

    bill = models.ForeignKey(Bill, on_delete=models.CASCADE, related_name='steel_sections')
    serial_no = models.PositiveIntegerField(default=1)
    title = models.CharField(max_length=200)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return f'{self.serial_no}. {self.title}'

    @property
    def weights_by_dia(self) -> dict[int, Decimal]:
        totals = {d: Decimal('0') for d in STEEL_DIAMETERS}
        for row in self.rows.all():
            if row.diameter in totals:
                totals[row.diameter] += row.weight
        return totals

    @property
    def total_weight(self) -> Decimal:
        return sum(self.weights_by_dia.values(), Decimal('0'))


class SteelRow(models.Model):
    """A Bar Bending Schedule (SARIYA) row calculating total cutting length and diameter weight."""

    DIA_CHOICES = [(d, f'{d} mm') for d in STEEL_DIAMETERS]

    section = models.ForeignKey(SteelSection, on_delete=models.CASCADE, related_name='rows')
    serial_no = models.CharField(max_length=20, blank=True, default='')
    description = models.CharField(max_length=250, blank=True, default='')
    diameter = models.IntegerField('Dia / MM', choices=DIA_CHOICES, default=10)
    calc_nos = models.CharField('Calculation Of Nos', max_length=100, blank=True, default='')
    shape = models.CharField(max_length=100, blank=True, default='')
    no_of_bars = models.DecimalField('No. Bar', max_digits=12, decimal_places=3, default=Decimal('0'))
    cutting_length = models.DecimalField('Cutting Length', max_digits=12, decimal_places=4, default=Decimal('0'))
    is_header = models.BooleanField(default=False)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return f'{self.description or "Bar"} ({self.diameter}mm)'

    def save(self, *args, **kwargs):
        if (self.no_of_bars is None or self.no_of_bars == 0) and self.calc_nos:
            parsed = parse_calc_nos(self.calc_nos)
            if parsed is not None:
                self.no_of_bars = parsed
        super().save(*args, **kwargs)

    @property
    def total_cutting_length(self) -> Decimal:
        if self.is_header:
            return Decimal('0')
        bars = self.no_of_bars or Decimal('0')
        cl = self.cutting_length or Decimal('0')
        return bars * cl

    @property
    def unit_weight(self) -> Decimal:
        return STEEL_UNIT_WEIGHTS.get(self.diameter, Decimal('0'))

    @property
    def weight(self) -> Decimal:
        return self.total_cutting_length * self.unit_weight

    @property
    def weights_by_dia(self) -> dict[int, Decimal]:
        w = self.weight
        return {d: (w if d == self.diameter else Decimal('0')) for d in STEEL_DIAMETERS}


class AbstractItem(models.Model):
    """A line item on the ABSTRACT SHEET."""

    SOURCE_MANUAL = 'MANUAL'
    SOURCE_MEASUREMENT = 'MEASUREMENT'
    SOURCE_SARIYA_KG = 'SARIYA_KG'
    SOURCE_SARIYA_MT = 'SARIYA_MT'
    SOURCE_CHOICES = [
        (SOURCE_MANUAL, 'Manual Quantity'),
        (SOURCE_MEASUREMENT, 'From Measurement Section'),
        (SOURCE_SARIYA_KG, 'From Sariya Total (Kg)'),
        (SOURCE_SARIYA_MT, 'From Sariya Total (MT)'),
    ]

    bill = models.ForeignKey(Bill, on_delete=models.CASCADE, related_name='abstract_items')
    serial_no = models.CharField(max_length=20, blank=True, default='')
    description = models.CharField(max_length=250)
    unit = models.CharField(max_length=50, blank=True, default='')

    source_type = models.CharField(max_length=20, choices=SOURCE_CHOICES, default=SOURCE_MANUAL)
    measurement_section = models.ForeignKey(
        MeasurementSection,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='abstract_items',
    )
    steel_section = models.ForeignKey(
        SteelSection,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='abstract_items',
    )
    round_quantity = models.BooleanField(default=True)

    manual_quantity = models.DecimalField(max_digits=14, decimal_places=4, default=Decimal('0'))
    rate = models.DecimalField(max_digits=14, decimal_places=2, default=Decimal('0'))
    remark = models.CharField(max_length=250, blank=True, default='')
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return f'{self.description} ({self.bill.bill_number})'

    @property
    def quantity(self) -> Decimal:
        if self.source_type == self.SOURCE_MEASUREMENT and self.measurement_section is not None:
            qty = self.measurement_section.total_quantity
        elif self.source_type == self.SOURCE_SARIYA_KG:
            qty = self.steel_section.total_weight if self.steel_section is not None else self.bill.total_steel_weight_kg
        elif self.source_type == self.SOURCE_SARIYA_MT:
            kg = self.steel_section.total_weight if self.steel_section is not None else self.bill.total_steel_weight_kg
            qty = kg / Decimal('1000')
        else:
            qty = self.manual_quantity or Decimal('0')

        if self.round_quantity:
            return quantize_2(qty)
        return qty

    @property
    def amount(self) -> Decimal:
        return self.quantity * (self.rate or Decimal('0'))


class ShowcaseProject(models.Model):
    """Featured project / work experience displayed on the public client landing page."""

    CATEGORY_COMMERCIAL = 'COMMERCIAL'
    CATEGORY_INDUSTRIAL = 'INDUSTRIAL'
    CATEGORY_RESIDENTIAL = 'RESIDENTIAL'
    CATEGORY_INFRASTRUCTURE = 'INFRASTRUCTURE'
    CATEGORY_CHOICES = [
        (CATEGORY_COMMERCIAL, 'Commercial Building'),
        (CATEGORY_INDUSTRIAL, 'Industrial & Warehouse'),
        (CATEGORY_RESIDENTIAL, 'Residential Complex'),
        (CATEGORY_INFRASTRUCTURE, 'Civil & Structural'),
    ]

    title = models.CharField(max_length=200)
    client_name = models.CharField(max_length=200, blank=True, default='')
    location = models.CharField(max_length=200, blank=True, default='')
    category = models.CharField(max_length=20, choices=CATEGORY_CHOICES, default=CATEGORY_COMMERCIAL)
    completion_year = models.CharField(max_length=20, blank=True, default='')
    area_or_scope = models.CharField('Scope / Built-up Area', max_length=120, blank=True, default='')
    summary = models.TextField(blank=True, default='')
    image_filename = models.CharField(max_length=200, blank=True, default='')
    is_featured = models.BooleanField(default=True)
    display_order = models.PositiveIntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['display_order', '-id']

    def __str__(self) -> str:
        return f'{self.title} ({self.client_name or self.get_category_display()})'


class ClientReview(models.Model):
    """Verified client review / testimonial displayed on the public landing page."""

    client_name = models.CharField(max_length=150)
    company_or_role = models.CharField('Company / Designation', max_length=200, blank=True, default='')
    project_name = models.CharField(max_length=200, blank=True, default='')
    rating = models.PositiveSmallIntegerField(default=5)
    quote = models.TextField()
    is_published = models.BooleanField(default=True)
    display_order = models.PositiveIntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['display_order', '-id']

    def __str__(self) -> str:
        return f'{self.client_name} ({self.rating}★)'

    @property
    def stars_range(self):
        clamped = max(1, min(5, int(self.rating or 5)))
        return range(clamped)


class ClientInquiry(models.Model):
    """Quote / contact inquiry submitted by a prospective client on the public landing page."""

    STATUS_NEW = 'NEW'
    STATUS_CONTACTED = 'CONTACTED'
    STATUS_QUOTED = 'QUOTED'
    STATUS_ARCHIVED = 'ARCHIVED'
    STATUS_CHOICES = [
        (STATUS_NEW, 'New'),
        (STATUS_CONTACTED, 'Contacted'),
        (STATUS_QUOTED, 'Quoted'),
        (STATUS_ARCHIVED, 'Archived'),
    ]

    name = models.CharField('Full Name', max_length=150)
    company_name = models.CharField('Company / Organization', max_length=200, blank=True, default='')
    phone = models.CharField('Phone / WhatsApp', max_length=50)
    email = models.EmailField(blank=True, default='')
    project_type = models.CharField('Project Type', max_length=100, blank=True, default='')
    location = models.CharField('Site Location', max_length=200, blank=True, default='')
    estimated_area = models.CharField('Estimated Area / Budget', max_length=100, blank=True, default='')
    message = models.TextField('Project Requirements')
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=STATUS_NEW)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ['-created_at']
        verbose_name_plural = 'Client Inquiries'

    def __str__(self) -> str:
        return f'{self.name} ({self.phone}) — {self.get_status_display()}'


DEFAULT_RATE_LIST_2026 = [
    ('1', 'PCC Work (Including Sand / Aggregate)', 'CUM', Decimal('2800.00'), True),
    ('2', 'RCC Work (Including Sand / Aggregate)', 'CUM', Decimal('3300.00'), True),
    ('3', 'Shuttering Work', 'SQM', Decimal('550.00'), True),
    ('4', 'Stagging Work', 'CUM', Decimal('140.00'), True),
    ('5', 'Plaster Work', 'SQM', Decimal('200.00'), True),
    ('6', 'Reinforcement Steel', 'MT', Decimal('9000.00'), True),
    ('7', 'Insert Plate', 'MT', Decimal('12000.00'), True),
    ('8', 'Bolt Fixing', 'NOS', Decimal('500.00'), True),
    ('9', 'Brick Works (Without Bricks & Stagging Work)', 'CUM', Decimal('1600.00'), True),
    ('10', 'Skilled Labour', 'NOS', Decimal('800.00'), False),
    ('11', 'Semi Skilled Labour', 'NOS', Decimal('700.00'), False),
    ('12', 'Unskilled Labour', 'NOS', Decimal('600.00'), False),
]

DEFAULT_QUOTATION_TERMS = (
    'Note:- The rates of Excavation, PCC, RCC & Shuttering, Stagging, Brick Works, Plaster, '
    'Reinforcement, Bolt, Pocket, Insert & Angle Fixing of above is for ± 3.00 mtrs. '
    'Extra in every ± 3.00 mtrs. 10% will be added to above rates.\n'
    'GST (SGST + CGST) will be charged extra as applicable.\n'
    'Quotation validity: 30 days from date of issue.'
)


class RateListItem(models.Model):
    """Master standard rate item seeded from RATE_LIST_2026.xlsm."""

    serial_no = models.CharField(max_length=20, blank=True, default='')
    description = models.CharField('Work Description', max_length=250)
    unit = models.CharField(max_length=50, blank=True, default='')
    rate = models.DecimalField('Base Rate (₹)', max_digits=14, decimal_places=2, default=Decimal('0'))
    supports_height_escalation = models.BooleanField(
        '±3.00m Height Escalation (+10%/slab)',
        default=True,
    )
    is_active = models.BooleanField(default=True)
    order = models.PositiveIntegerField(default=0)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['order', 'id']
        verbose_name = 'Rate List Item'
        verbose_name_plural = 'Rate List Items'

    def __str__(self) -> str:
        return f'{self.description} ({self.unit} @ ₹{self.rate})'


class SiteQuotation(models.Model):
    """A site-based civil/steel quotation referencing the 2026 Rate List."""

    STATUS_DRAFT = 'DRAFT'
    STATUS_SENT = 'SENT'
    STATUS_APPROVED = 'APPROVED'
    STATUS_DECLINED = 'DECLINED'
    STATUS_CHOICES = [
        (STATUS_DRAFT, 'Draft'),
        (STATUS_SENT, 'Sent to Client'),
        (STATUS_APPROVED, 'Approved'),
        (STATUS_DECLINED, 'Declined'),
    ]

    MODE_BOQ = 'BOQ'
    MODE_RATE_LIST = 'RATE_LIST'
    MODE_CHOICES = [
        (MODE_BOQ, 'Site BOQ Quotation (Qty × Rate + Total)'),
        (MODE_RATE_LIST, 'Site Rate Card (Rates Only — Reference Style)'),
    ]

    work_site = models.ForeignKey(
        WorkSite,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='quotations',
        verbose_name='Work Site',
    )
    contractor_name = models.CharField(max_length=200, default='MALLICK CONSTRUCTION')
    contractor_tagline = models.CharField(max_length=200, default='Contractor')
    contractor_address = models.CharField(
        max_length=350,
        default='MANA CAMP, RAIPUR, CHHATTISGARH',
    )
    contractor_phone = models.CharField(max_length=100, default='7797775199, 8085407804')
    contractor_email = models.CharField(max_length=150, default='parikshitmallickxxx@gmail.com')
    contractor_gstin = models.CharField(max_length=50, blank=True, default='22FRBPM1596N1ZE')

    client_name = models.CharField('Client / Company Name', max_length=200, blank=True, default='')
    site_name = models.CharField('Work Site / Building Name', max_length=200, blank=True, default='')
    site_location = models.CharField('Site Location', max_length=300, blank=True, default='')
    quotation_number = models.CharField('Quotation No.', max_length=100, blank=True, default='')
    quotation_date = models.DateField(default=timezone.localdate)
    valid_until = models.DateField(null=True, blank=True)
    subject = models.CharField(
        max_length=250,
        default='Quotation for Civil, RCC & Steel Construction Work',
    )
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default=STATUS_DRAFT)
    quotation_mode = models.CharField(
        'Quotation Format',
        max_length=20,
        choices=MODE_CHOICES,
        default=MODE_RATE_LIST,
    )

    sgst_rate = models.DecimalField('S GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    cgst_rate = models.DecimalField('C GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    include_gst_in_total = models.BooleanField('Include GST in Grand Total', default=True)
    terms_and_conditions = models.TextField(blank=True, default=DEFAULT_QUOTATION_TERMS)
    notes = models.TextField(blank=True, default='')

    converted_bill = models.ForeignKey(
        Bill,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='source_quotations',
    )

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-quotation_date', '-id']

    def save(self, *args, **kwargs):
        if not (self.quotation_number or '').strip():
            self.quotation_number = WorkSite.suggest_quotation_number(
                work_site=self.work_site,
                site_name=self.site_name,
                client_name=self.client_name,
                quotation_date=self.quotation_date,
            )
        super().save(*args, **kwargs)

    def __str__(self) -> str:
        return f'{self.client_name} — {self.site_name} ({self.quotation_number})'

    @property
    def subtotal_amount(self) -> Decimal:
        return sum((item.amount for item in self.items.all()), Decimal('0.00'))

    @property
    def sgst_amount(self) -> Decimal:
        if not self.include_gst_in_total:
            return Decimal('0.00')
        return quantize_2((self.subtotal_amount * self.sgst_rate) / Decimal('100'))

    @property
    def cgst_amount(self) -> Decimal:
        if not self.include_gst_in_total:
            return Decimal('0.00')
        return quantize_2((self.subtotal_amount * self.cgst_rate) / Decimal('100'))

    @property
    def grand_total(self) -> Decimal:
        return self.subtotal_amount + self.sgst_amount + self.cgst_amount

    @property
    def has_quantities(self) -> bool:
        return any(item.quantity is not None and item.quantity > 0 for item in self.items.all())


class QuotationItem(models.Model):
    """A single work line item in a SiteQuotation."""

    quotation = models.ForeignKey(SiteQuotation, on_delete=models.CASCADE, related_name='items')
    rate_list_item = models.ForeignKey(
        RateListItem,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='quotation_items',
    )
    serial_no = models.CharField(max_length=20, blank=True, default='')
    description = models.CharField('Work Description', max_length=250)
    unit = models.CharField(max_length=50, blank=True, default='')
    base_rate = models.DecimalField('Base Rate (±3m)', max_digits=14, decimal_places=2, default=Decimal('0'))
    extra_height_slabs = models.PositiveIntegerField(
        'Extra ±3.00m Slabs (+10% each)',
        default=0,
    )
    rate = models.DecimalField('Quoted Rate (₹)', max_digits=14, decimal_places=2, default=Decimal('0'))
    quantity = models.DecimalField('Est. Quantity', max_digits=14, decimal_places=3, null=True, blank=True)
    remark = models.CharField(max_length=250, blank=True, default='')
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return f'{self.description} ({self.quotation.quotation_number})'

    @property
    def height_multiplier(self) -> Decimal:
        return Decimal('1') + (Decimal('0.10') * Decimal(self.extra_height_slabs or 0))

    @property
    def calculated_rate(self) -> Decimal:
        return quantize_2((self.base_rate or Decimal('0')) * self.height_multiplier)

    @property
    def height_label(self) -> str:
        slabs = int(self.extra_height_slabs or 0)
        if slabs <= 0:
            return '± 3.00 m (Base)'
        meters = (slabs + 1) * 3
        pct = slabs * 10
        return f'± {meters}.00 m (+{pct}%)'

    @property
    def amount(self) -> Decimal:
        if self.quantity is None:
            return Decimal('0.00')
        return quantize_2(self.quantity * (self.rate or Decimal('0')))


class IndividualPayment(models.Model):
    """Payment record for money paid to an individual with date, amount, and reason."""

    MODE_CASH = 'CASH'
    MODE_UPI = 'UPI'
    MODE_BANK = 'BANK_TRANSFER'
    MODE_CHEQUE = 'CHEQUE'
    MODE_OTHER = 'OTHER'
    MODE_CHOICES = [
        (MODE_CASH, 'Cash'),
        (MODE_UPI, 'UPI'),
        (MODE_BANK, 'Bank Transfer'),
        (MODE_CHEQUE, 'Cheque'),
        (MODE_OTHER, 'Other'),
    ]

    person_name = models.CharField('Person Name', max_length=200, db_index=True)
    payment_date = models.DateField('Payment Date', default=timezone.localdate, db_index=True)
    amount = models.DecimalField('Amount (₹)', max_digits=14, decimal_places=2)
    reason = models.TextField('Reason Given')
    payment_mode = models.CharField('Payment Mode', max_length=20, choices=MODE_CHOICES, default=MODE_CASH)
    work_site = models.ForeignKey(
        WorkSite,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='individual_payments',
        verbose_name='Work Site (Optional)',
    )
    reference_no = models.CharField('Ref / UTR / Receipt No.', max_length=100, blank=True, default='')
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        ordering = ['-payment_date', '-id']
        verbose_name = 'Individual Payment'
        verbose_name_plural = 'Individual Payments'

    def __str__(self) -> str:
        return f'{self.person_name} — ₹{self.amount} on {self.payment_date}'


class SupplyBill(models.Model):
    """A site-wise Labour & Machine Supply Bill (matching supply_ref.xlsx log + manpower rates & GST)."""

    work_site = models.ForeignKey(
        WorkSite,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name='supply_bills',
        verbose_name='Work Site',
    )
    contractor_name = models.CharField(max_length=200, default='MALLICK CONSTRUCTION')
    contractor_tagline = models.CharField(max_length=200, default='Contractor')
    contractor_address = models.CharField(
        max_length=350,
        default='Mana, word no. 15 Block -18, H No. 152, Mana Camp, Raipur Chhattisgarh 492005',
    )
    contractor_phone = models.CharField(max_length=100, default='8085407804, 7797775199')
    contractor_email = models.CharField(max_length=150, default='Parikshitmallicxxx@gamil.com')
    contractor_gstin = models.CharField(max_length=50, blank=True, default='')

    client_name = models.CharField('Name of the Company', max_length=200)
    building_name = models.CharField('Building / Work Site', max_length=200)
    bill_number = models.CharField('Supply Bill No.', max_length=100, blank=True, default='')
    bill_date = models.DateField(default=timezone.localdate)
    period_from = models.DateField('Period From', null=True, blank=True)
    period_to = models.DateField('Period To', null=True, blank=True)

    carpenter_rate = models.DecimalField('Carpenter Rate (₹/shift)', max_digits=10, decimal_places=2, default=Decimal('0.00'))
    mistri_rate = models.DecimalField('Mistri Rate (₹/shift)', max_digits=10, decimal_places=2, default=Decimal('0.00'))
    labour_rate = models.DecimalField('Labour Rate (₹/shift)', max_digits=10, decimal_places=2, default=Decimal('0.00'))
    supervisor_rate = models.DecimalField('Supervisor Rate (₹/shift)', max_digits=10, decimal_places=2, default=Decimal('0.00'))

    include_carpenter = models.BooleanField('Include Carpenter', default=True)
    include_mistri = models.BooleanField('Include Mistri', default=True)
    include_labour = models.BooleanField('Include Labour', default=True)
    include_supervisor = models.BooleanField('Include Supervisor', default=True)

    sgst_rate = models.DecimalField('S GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    cgst_rate = models.DecimalField('C GST %', max_digits=5, decimal_places=2, default=Decimal('9.00'))
    include_gst = models.BooleanField('Include GST (SGST + CGST)', default=True)
    apply_tds = models.BooleanField('Deduct 1% TDS', default=False)
    notes = models.TextField(blank=True, default='')

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    TDS_RATE = Decimal('1.00')
    MANPOWER_CATEGORIES = (
        ('carpenter', 'Carpenter', 'include_carpenter', 'carpenter_rate'),
        ('mistri', 'Mistri', 'include_mistri', 'mistri_rate'),
        ('labour', 'Labour', 'include_labour', 'labour_rate'),
        ('supervisor', 'Supervisor', 'include_supervisor', 'supervisor_rate'),
    )

    class Meta:
        ordering = ['-bill_date', '-id']

    def save(self, *args, **kwargs):
        if not (self.bill_number or '').strip():
            self.bill_number = WorkSite.suggest_supply_bill_number(
                work_site=self.work_site,
                building_name=self.building_name,
                client_name=self.client_name,
                bill_date=self.bill_date,
            )
        super().save(*args, **kwargs)

    def __str__(self) -> str:
        return f'{self.client_name} — {self.building_name} ({self.bill_number})'

    @property
    def total_carpenter(self) -> Decimal:
        return sum((item.carpenter or Decimal('0') for item in self.items.all()), Decimal('0'))

    @property
    def total_mistri(self) -> Decimal:
        return sum((item.mistri or Decimal('0') for item in self.items.all()), Decimal('0'))

    @property
    def total_labour(self) -> Decimal:
        return sum((item.labour or Decimal('0') for item in self.items.all()), Decimal('0'))

    @property
    def total_supervisor(self) -> Decimal:
        return sum((item.supervisor or Decimal('0') for item in self.items.all()), Decimal('0'))

    @property
    def category_rows(self) -> list[dict]:
        rows = []
        sno = 0
        for key, label, inc_field, rate_field in self.MANPOWER_CATEGORIES:
            included = bool(getattr(self, inc_field, True))
            if included:
                sno += 1
            total_qty = getattr(self, f'total_{key}')
            rate = getattr(self, rate_field) or Decimal('0')
            rows.append({
                'key': key,
                'label': label,
                'include_field': inc_field,
                'rate_field': rate_field,
                'included': included,
                'sno': sno if included else None,
                'total': total_qty,
                'rate': rate,
                'amount': quantize_2(total_qty * rate) if included else Decimal('0.00'),
            })
        return rows

    @property
    def selected_categories(self) -> list[dict]:
        return [c for c in self.category_rows if c['included']]

    @property
    def active_category_count(self) -> int:
        return sum(1 for _, _, inc_field, _ in self.MANPOWER_CATEGORIES if getattr(self, inc_field, True))

    @property
    def total_manpower(self) -> Decimal:
        return sum((c['total'] for c in self.selected_categories), Decimal('0'))

    def _category_amount(self, inc_field: str, total_qty: Decimal, rate: Decimal | None) -> Decimal:
        if not getattr(self, inc_field, True):
            return Decimal('0.00')
        return quantize_2(total_qty * (rate or Decimal('0')))

    @property
    def carpenter_amount(self) -> Decimal:
        return self._category_amount('include_carpenter', self.total_carpenter, self.carpenter_rate)

    @property
    def mistri_amount(self) -> Decimal:
        return self._category_amount('include_mistri', self.total_mistri, self.mistri_rate)

    @property
    def labour_amount(self) -> Decimal:
        return self._category_amount('include_labour', self.total_labour, self.labour_rate)

    @property
    def supervisor_amount(self) -> Decimal:
        return self._category_amount('include_supervisor', self.total_supervisor, self.supervisor_rate)

    @property
    def subtotal_amount(self) -> Decimal:
        return quantize_2(
            self.carpenter_amount
            + self.mistri_amount
            + self.labour_amount
            + self.supervisor_amount
        )

    @property
    def sgst_amount(self) -> Decimal:
        if not self.include_gst:
            return Decimal('0.00')
        return quantize_2((self.subtotal_amount * self.sgst_rate) / Decimal('100'))

    @property
    def cgst_amount(self) -> Decimal:
        if not self.include_gst:
            return Decimal('0.00')
        return quantize_2((self.subtotal_amount * self.cgst_rate) / Decimal('100'))

    @property
    def grand_total(self) -> Decimal:
        return self.subtotal_amount + self.sgst_amount + self.cgst_amount

    @property
    def tds_amount(self) -> Decimal:
        if not self.apply_tds:
            return Decimal('0.00')
        return quantize_2((self.subtotal_amount * self.TDS_RATE) / Decimal('100'))

    @property
    def net_payable(self) -> Decimal:
        return self.grand_total - self.tds_amount


class SupplyBillItem(models.Model):
    """A single daily/activity labour & machine supply entry on a SupplyBill."""

    supply_bill = models.ForeignKey(SupplyBill, on_delete=models.CASCADE, related_name='items')
    description = models.CharField('Description', max_length=250, blank=True, default='')
    work_date = models.DateField('Date', null=True, blank=True)
    carpenter = models.DecimalField('Carpenter', max_digits=8, decimal_places=2, default=Decimal('0'))
    mistri = models.DecimalField('Mistri', max_digits=8, decimal_places=2, default=Decimal('0'))
    labour = models.DecimalField('Labour', max_digits=8, decimal_places=2, default=Decimal('0'))
    supervisor = models.DecimalField('Supervisor', max_digits=8, decimal_places=2, default=Decimal('0'))
    work_details = models.CharField('Work Details', max_length=300, blank=True, default='')
    machines_used = models.CharField('Machines Used', max_length=300, blank=True, default='')
    time_in = models.TimeField('Time In', null=True, blank=True)
    time_out = models.TimeField('Time Out', null=True, blank=True)
    order = models.PositiveIntegerField(default=0)

    class Meta:
        ordering = ['order', 'id']

    def __str__(self) -> str:
        return f'{self.description or "Supply Entry"} ({self.work_date or "-"})'

    @property
    def category_values(self) -> dict[str, Decimal]:
        return {
            key: (getattr(self, key) or Decimal('0'))
            for key, _, _, _ in SupplyBill.MANPOWER_CATEGORIES
        }

    @property
    def total_workers(self) -> Decimal:
        sb = self.supply_bill
        return sum(
            (getattr(self, key) or Decimal('0'))
            for key, _, inc_field, _ in SupplyBill.MANPOWER_CATEGORIES
            if getattr(sb, inc_field, True)
        )

    @property
    def manpower_amount(self) -> Decimal:
        sb = self.supply_bill
        return quantize_2(
            sum(
                (getattr(self, key) or Decimal('0')) * (getattr(sb, rate_field) or Decimal('0'))
                for key, _, inc_field, rate_field in SupplyBill.MANPOWER_CATEGORIES
                if getattr(sb, inc_field, True)
            )
        )

    @property
    def amount(self) -> Decimal:
        return self.manpower_amount


class UserAccessProfile(models.Model):
    """Role and assigned WorkSite permissions for team users (e.g., Engineer)."""

    ROLE_BILLING = 'BILLING'
    ROLE_ENGINEER = 'ENGINEER'
    ROLE_CHOICES = [
        (ROLE_BILLING, 'Billing User (All Sites)'),
        (ROLE_ENGINEER, 'Engineer (Assigned Sites Only)'),
    ]

    user = models.OneToOneField(
        settings.AUTH_USER_MODEL,
        on_delete=models.CASCADE,
        related_name='access_profile',
    )
    role = models.CharField(max_length=20, choices=ROLE_CHOICES, default=ROLE_BILLING)
    assigned_sites = models.ManyToManyField(
        WorkSite,
        blank=True,
        related_name='assigned_engineers',
    )

    class Meta:
        verbose_name = 'User Access Profile'
        verbose_name_plural = 'User Access Profiles'

    def __str__(self) -> str:
        return f'{self.user.username} ({self.get_role_display()})'

