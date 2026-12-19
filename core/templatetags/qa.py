from django import template

register = template.Library()


@register.filter
def num(value):
    """1234.0 -> '1,234'; 2.5 -> '2.5'; None -> '—'"""
    if value is None or value == "":
        return "—"
    try:
        f = float(value)
    except (TypeError, ValueError):
        return value
    return f"{int(f):,}" if f.is_integer() else f"{f:,.1f}"


@register.filter
def pct(value):
    if value is None:
        return "—"
    f = float(value)
    return f"{f:g}%"


@register.filter
def rate_class(value):
    f = float(value or 0)
    return "good" if f >= 90 else "warn" if f >= 75 else "bad"


@register.filter
def tier_class(value):
    return {"critical": "t-critical", "high": "t-high"}.get(str(value).lower(), "t-moderate")


@register.filter
def money(value):
    if value is None or value == "":
        return "—"
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return value


@register.filter
def get_item(d, k):
    try:
        return d.get(k)
    except AttributeError:
        return None


@register.filter
def mask(phone):
    from fieldops.services import mask_phone
    return mask_phone(phone) or "—"
