from decimal import Decimal, InvalidOperation
from django import template

register = template.Library()


@register.filter
def get_item(mapping, key):
    if isinstance(mapping, dict):
        return mapping.get(key)
    return None


@register.filter
def inr(value):
    """Format number in Indian numbering style (e.g., 8,68,145.44)."""
    if value is None or value == '':
        return '0.00'
    try:
        num = Decimal(str(value))
    except (InvalidOperation, ValueError):
        return str(value)

    sign = '-' if num < 0 else ''
    num = abs(num).quantize(Decimal('0.01'))
    int_part, dec_part = f'{num:.2f}'.split('.')
    if len(int_part) <= 3:
        formatted = int_part
    else:
        last3 = int_part[-3:]
        rest = int_part[:-3]
        groups = []
        while len(rest) > 2:
            groups.insert(0, rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.insert(0, rest)
        formatted = ','.join(groups) + ',' + last3
    return f'{sign}{formatted}.{dec_part}'


@register.filter
def num2(value):
    if value is None or value == '':
        return ''
    try:
        val = Decimal(str(value))
        return f'{val:.2f}'
    except (InvalidOperation, ValueError):
        return str(value)


@register.filter
def clean_num(value):
    if value is None or value == '':
        return ''
    try:
        val = Decimal(str(value))
        s = format(val.normalize(), 'f')
        if '.' in s:
            s = s.rstrip('0').rstrip('.')
        return s
    except (InvalidOperation, ValueError):
        return str(value)


@register.filter
def is_engineer(user) -> bool:
    if not user or not getattr(user, 'is_authenticated', False) or getattr(user, 'is_staff', False):
        return False
    profile = getattr(user, 'access_profile', None)
    return bool(profile and profile.role == 'ENGINEER')
