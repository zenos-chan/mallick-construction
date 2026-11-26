from django.db import migrations


def link_existing_bills_to_sites(apps, schema_editor):
    Bill = apps.get_model('billing', 'Bill')
    WorkSite = apps.get_model('billing', 'WorkSite')
    for bill in Bill.objects.filter(work_site__isnull=True):
        c_clean = (bill.client_name or 'Client').strip()
        b_clean = (bill.building_name or 'Work Site').strip()
        site = WorkSite.objects.filter(client_name__iexact=c_clean, name__iexact=b_clean).first()
        if site is None:
            site = WorkSite.objects.create(
                client_name=c_clean,
                name=b_clean,
                default_sgst_rate=bill.sgst_rate,
                default_cgst_rate=bill.cgst_rate,
            )
        bill.work_site = site
        bill.save(update_fields=['work_site'])


class Migration(migrations.Migration):

    dependencies = [
        ('billing', '0002_worksite_bill_work_site'),
    ]

    operations = [
        migrations.RunPython(link_existing_bills_to_sites, migrations.RunPython.noop),
    ]
