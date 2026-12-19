"""Logins, roles and the audit trail."""
from functools import wraps

from django.conf import settings
from django.http import HttpResponseForbidden
from django.shortcuts import redirect

from .models import AuditLog

OPEN_PATHS = ("/accounts/login/", "/accounts/setup/", "/static/", "/ping/", "/favicon.ico")
QA_ROLES = ("admin", "qa")


def role_of(user):
    if not user or not user.is_authenticated:
        return None
    if user.is_superuser:
        return "admin"
    prof = getattr(user, "profile", None)
    return prof.role if prof else None


def branch_of(user):
    prof = getattr(user, "profile", None)
    return prof.branch if prof else None


def sees_all_branches(user):
    return role_of(user) in QA_ROLES


def branch_filter(user, qs, field="branch"):
    """Limit a queryset to what this user may see."""
    r = role_of(user)
    if r in QA_ROLES:
        return qs
    if r == "officer":
        return qs.filter(**{"officer": user}) if "officer" in [f.name for f in qs.model._meta.fields] else qs.none()
    b = branch_of(user)
    return qs.filter(**{field: b}) if b else qs.none()


def home_for(user):
    r = role_of(user)
    if r == "officer":
        return "/fo/m/"
    if r in ("supervisor", "teller"):
        return "/fo/"
    return "/"


def client_ip(request):
    fwd = request.META.get("HTTP_X_FORWARDED_FOR", "")
    return (fwd.split(",")[0].strip() if fwd and settings.HTTPS else request.META.get("REMOTE_ADDR", ""))[:60]


def audit(request, action, target="", details="", user=None):
    u = user or (request.user if request and request.user.is_authenticated else None)
    AuditLog.objects.create(user=u, username=(u.get_username() if u else ""), action=action[:60],
                            target=str(target)[:200], details=str(details)[:4000], ip=client_ip(request) if request else "")


def roles_required(*roles):
    def deco(view):
        @wraps(view)
        def wrapped(request, *a, **kw):
            if not request.user.is_authenticated:
                return redirect(f"{settings.LOGIN_URL}?next={request.path}")
            if role_of(request.user) not in roles:
                return HttpResponseForbidden("You don't have access to this page. Ask your administrator if you need it.")
            return view(request, *a, **kw)
        return wrapped
    return deco


class LoginRequiredMiddleware:
    """Field collections always need a login. In server mode, every page does,
    and the QA reporting pages are only for administrators and the QA team."""

    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        path = request.path
        if path.startswith(OPEN_PATHS):
            return self.get_response(request)
        needs_login = settings.SERVER_MODE or path.startswith("/fo/") or path.startswith("/accounts/")
        if needs_login and not request.user.is_authenticated:
            return redirect(f"{settings.LOGIN_URL}?next={path}")
        if request.user.is_authenticated:
            prof = getattr(request.user, "profile", None)
            if prof and prof.must_change_password and not path.startswith(("/accounts/password/", "/accounts/logout/")):
                return redirect("/accounts/password/")
            if settings.SERVER_MODE and not path.startswith(("/fo/", "/accounts/")) and role_of(request.user) not in QA_ROLES:
                return redirect(home_for(request.user))
        return self.get_response(request)
