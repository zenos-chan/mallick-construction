from decimal import Decimal
from django.db import migrations

from billing.models import DEFAULT_RATE_LIST_2026


def seed_rate_list_2026(apps, schema_editor):
    RateListItem = apps.get_model('billing', 'RateListItem')
    CompanyProfile = apps.get_model('billing', 'CompanyProfile')

    if not RateListItem.objects.exists():
        items = [
            RateListItem(
                serial_no=sno,
                description=desc,
                unit=unit,
                rate=rate,
                supports_height_escalation=supports_height,
                is_active=True,
                order=idx,
            )
            for idx, (sno, desc, unit, rate, supports_height) in enumerate(DEFAULT_RATE_LIST_2026, start=1)
        ]
        RateListItem.objects.bulk_create(items)

    profile = CompanyProfile.objects.first()
    if profile is not None and not (profile.gstin or '').strip():
        profile.gstin = '22FRBPM1596N1ZE'
        profile.save(update_fields=['gstin'])


class Migration(migrations.Migration):

    dependencies = [
        ('billing', '0008_ratelistitem_sitequotation_quotationitem'),
    ]

    operations = [
        migrations.RunPython(seed_rate_list_2026, migrations.RunPython.noop),
    ]
