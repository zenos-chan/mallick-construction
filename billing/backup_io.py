import datetime
import io
import json
import zipfile
from decimal import Decimal

from django.contrib.auth import get_user_model
from django.contrib.auth.models import Group
from django.core.management import call_command
from django.db import connection
from django.utils import timezone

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
    SupplyBill,
    SupplyBillItem,
    UserAccessProfile,
    WorkSite,
)


def _backup_models_in_dependency_order() -> list:
    """Return models ordered so parent tables precede foreign-key dependents."""
    User = get_user_model()
    return [
        Group,
        User,
        User.groups.through,
        CompanyProfile,
        WorkSite,
        UserAccessProfile,
        RateListItem,
        ShowcaseProject,
        ClientReview,
        ClientInquiry,
        Bill,
        MeasurementSection,
        MeasurementRow,
        SteelSection,
        SteelRow,
        AbstractItem,
        SiteQuotation,
        QuotationItem,
        SupplyBill,
        SupplyBillItem,
        IndividualPayment,
    ]


def _sql_literal(value) -> str:
    """Convert a Python/ORM field value into a safe SQL literal."""
    if value is None:
        return 'NULL'
    if isinstance(value, bool):
        return 'TRUE' if value else 'FALSE'
    if isinstance(value, (int, Decimal)):
        return str(value)
    if isinstance(value, float):
        return repr(value)
    if isinstance(value, datetime.datetime):
        return "'" + value.isoformat(sep=' ').replace("'", "''") + "'"
    if isinstance(value, datetime.date):
        return "'" + value.isoformat() + "'"
    if isinstance(value, (bytes, memoryview)):
        hex_str = bytes(value).hex()
        return f"'\\x{hex_str}'" if connection.vendor == 'postgresql' else f"X'{hex_str}'"
    text = str(value).replace("'", "''")
    return f"'{text}'"


def _quote_ident(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def dump_json_backup() -> str:
    """Export billing and auth records using Django's JSON serializer."""
    buf = io.StringIO()
    call_command(
        'dumpdata',
        'billing',
        'auth.user',
        'auth.group',
        indent=2,
        use_natural_foreign_keys=True,
        use_natural_primary_keys=True,
        stdout=buf,
    )
    return buf.getvalue()


def dump_sql_backup() -> str:
    """Generate a portable SQL dump in pure Python (works on Vercel + Neon PostgreSQL & SQLite)."""
    models = _backup_models_in_dependency_order()
    now_str = timezone.localtime().strftime('%Y-%m-%d %H:%M:%S %Z')
    lines = [
        '-- Mallick Construction Database Backup (SQL)',
        f'-- Generated at: {now_str}',
        f'-- Source engine: {connection.vendor}',
        'BEGIN;',
        '',
        '-- Clear existing rows in reverse foreign-key order',
    ]

    for model_cls in reversed(models):
        table = _quote_ident(model_cls._meta.db_table)
        lines.append(f'DELETE FROM {table};')
    lines.append('')

    for model_cls in models:
        fields = [f for f in model_cls._meta.local_fields if f.column]
        col_names = [f.column for f in fields]
        attr_names = [f.attname for f in fields]
        table = _quote_ident(model_cls._meta.db_table)
        cols_sql = ', '.join(_quote_ident(c) for c in col_names)

        qs = model_cls.objects.all().order_by('pk')
        rows = list(qs.values_list(*attr_names))
        lines.append(f'-- {model_cls._meta.label} ({len(rows)} rows)')
        for row in rows:
            vals_sql = ', '.join(_sql_literal(v) for v in row)
            lines.append(f'INSERT INTO {table} ({cols_sql}) VALUES ({vals_sql});')
        lines.append('')

    if connection.vendor == 'postgresql':
        lines.append('-- Reset PostgreSQL / Neon sequences')
        for model_cls in models:
            pk_field = model_cls._meta.pk
            if pk_field and pk_field.get_internal_type() in ('AutoField', 'BigAutoField', 'SmallAutoField'):
                table_name = model_cls._meta.db_table
                quoted_table = _quote_ident(table_name)
                col = _quote_ident(pk_field.column)
                lines.append(
                    f"SELECT setval(pg_get_serial_sequence('{table_name}', '{pk_field.column}'), "
                    f"COALESCE((SELECT MAX({col}) FROM {quoted_table}), 1), "
                    f"(SELECT COUNT(*) > 0 FROM {quoted_table}));"
                )
        lines.append('')

    lines.append('COMMIT;')
    return '\n'.join(lines)


def build_backup_zip_bundle() -> tuple[bytes, dict]:
    """Build an in-memory .zip archive containing JSON backup, SQL dump, and manifest."""
    json_data = dump_json_backup()
    sql_data = dump_sql_backup()

    User = get_user_model()
    counts = {
        'work_sites': WorkSite.objects.count(),
        'bills': Bill.objects.count(),
        'abstract_items': AbstractItem.objects.count(),
        'measurement_sections': MeasurementSection.objects.count(),
        'measurement_rows': MeasurementRow.objects.count(),
        'steel_sections': SteelSection.objects.count(),
        'steel_rows': SteelRow.objects.count(),
        'site_quotations': SiteQuotation.objects.count(),
        'quotation_items': QuotationItem.objects.count(),
        'supply_bills': SupplyBill.objects.count(),
        'supply_bill_items': SupplyBillItem.objects.count(),
        'rate_list_items': RateListItem.objects.count(),
        'individual_payments': IndividualPayment.objects.count(),
        'showcase_projects': ShowcaseProject.objects.count(),
        'client_reviews': ClientReview.objects.count(),
        'client_inquiries': ClientInquiry.objects.count(),
        'users': User.objects.count(),
    }
    manifest = {
        'app': 'Mallick Construction R.A. Billing & Payments',
        'exported_at': timezone.localtime().isoformat(),
        'database_vendor': connection.vendor,
        'total_records': sum(counts.values()),
        'counts': counts,
    }
    readme_text = (
        'MALLICK CONSTRUCTION — DATABASE BACKUP BUNDLE\n'
        '=============================================\n\n'
        f'Exported at : {manifest["exported_at"]}\n'
        f'Source DB   : {manifest["database_vendor"]}\n'
        f'Total rows  : {manifest["total_records"]}\n\n'
        'FILES INCLUDED:\n'
        '1. mallick_backup.json\n'
        '   - Full portable Django JSON backup.\n'
        '   - Restore directly inside the web app at /backup/ ("Restore Backup").\n'
        '   - You can upload either this .zip file or the extracted .json file.\n\n'
        '2. mallick_database.sql\n'
        '   - Complete SQL dump (DELETE + INSERT statements).\n'
        '   - Can be executed directly in the Neon SQL Editor or via `psql`.\n\n'
        '3. backup_manifest.json\n'
        '   - Snapshot timestamp, engine info, and table record counts.\n'
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, mode='w', compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr('mallick_backup.json', json_data.encode('utf-8'))
        zf.writestr('mallick_database.sql', sql_data.encode('utf-8'))
        zf.writestr('backup_manifest.json', json.dumps(manifest, indent=2).encode('utf-8'))
        zf.writestr('README.txt', readme_text.encode('utf-8'))

    return buf.getvalue(), manifest


def reset_postgresql_sequences() -> None:
    """Synchronize PostgreSQL / Neon serial sequences after a JSON loaddata restore."""
    if connection.vendor != 'postgresql':
        return
    sql_buf = io.StringIO()
    call_command('sqlsequencereset', 'billing', 'auth', stdout=sql_buf, no_color=True)
    statements = [stmt.strip() for stmt in sql_buf.getvalue().split(';') if stmt.strip()]
    if not statements:
        return
    with connection.cursor() as cursor:
        for stmt in statements:
            cursor.execute(stmt)
