"""
WSGI config for mallick_billing project.

It exposes the WSGI callable as a module-level variable named ``application``
and ``app`` (for Vercel serverless runtime).
"""

import os
import sys
import traceback

from django.core.wsgi import get_wsgi_application

os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'mallick_billing.settings')

application = get_wsgi_application()
app = application


def _ensure_vercel_migrations() -> None:
    """Apply pending Django migrations once per cold start when running on Vercel."""
    from django.core.management import call_command
    from django.db import connection
    from django.db.migrations.executor import MigrationExecutor

    executor = MigrationExecutor(connection)
    targets = executor.loader.graph.leaf_nodes()
    if not executor.migration_plan(targets):
        return

    is_pg = connection.vendor == 'postgresql'
    lock_id = 7392014
    try:
        if is_pg:
            with connection.cursor() as cursor:
                cursor.execute('SELECT pg_advisory_lock(%s)', [lock_id])
        executor = MigrationExecutor(connection)
        if executor.migration_plan(executor.loader.graph.leaf_nodes()):
            call_command('migrate', interactive=False, verbosity=1)
    finally:
        if is_pg:
            try:
                with connection.cursor() as cursor:
                    cursor.execute('SELECT pg_advisory_unlock(%s)', [lock_id])
            except Exception:
                pass


if os.environ.get('VERCEL'):
    try:
        _ensure_vercel_migrations()
    except Exception:
        traceback.print_exc(file=sys.stderr)
