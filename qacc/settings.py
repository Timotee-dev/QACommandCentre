"""Settings for QA Command Centre.

Local mode (default): binds to 127.0.0.1, only this computer can open it.
Server mode (config.json -> "server" -> "enabled": true): other devices on the bank network (e.g. officers' phones)
can reach it, and every page then needs a login.
"""
import json
import os
import secrets
import sys
from pathlib import Path

FROZEN = getattr(sys, "frozen", False)
BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent))
APP_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent.parent
DATA_DIR = Path(os.environ.get("QACC_DATA_DIR", APP_DIR / "data"))
UPLOAD_DIR = DATA_DIR / "uploads"
REPORT_DIR = DATA_DIR / "reports"
for _d in (DATA_DIR, UPLOAD_DIR, REPORT_DIR):
    _d.mkdir(parents=True, exist_ok=True)

_key_file = DATA_DIR / ".secret_key"
if not _key_file.exists():
    _key_file.write_text(secrets.token_urlsafe(50))
SECRET_KEY = _key_file.read_text().strip()

DEBUG = os.environ.get("QACC_DEBUG") == "1"


def _server_cfg():
    cfg = {}
    for path in [Path(f) / n for n in ("config.json", "config.local.json") for f in (BUNDLE_DIR, APP_DIR)]:
        if path.exists():
            try:
                cfg.update(json.loads(path.read_text(encoding="utf-8")).get("server", {}) or {})
            except (ValueError, OSError):
                pass
    if os.environ.get("QACC_SERVER") == "1":
        cfg["enabled"] = True
    return cfg


SERVER = _server_cfg()
SERVER_MODE = bool(SERVER.get("enabled"))
HTTPS = bool(SERVER.get("https"))
ALLOWED_HOSTS = (SERVER.get("allowed_hosts") or ["*"]) if SERVER_MODE else ["127.0.0.1", "localhost"]
CSRF_TRUSTED_ORIGINS = [u for u in SERVER.get("public_urls", []) if u.startswith("http")]

INSTALLED_APPS = ["django.contrib.contenttypes", "django.contrib.auth", "django.contrib.sessions", "core", "fieldops"]

MIDDLEWARE = [
    "django.middleware.security.SecurityMiddleware",
    "django.contrib.sessions.middleware.SessionMiddleware",
    "django.middleware.common.CommonMiddleware",
    "django.middleware.csrf.CsrfViewMiddleware",
    "django.contrib.auth.middleware.AuthenticationMiddleware",
    "fieldops.security.LoginRequiredMiddleware",
    "django.middleware.clickjacking.XFrameOptionsMiddleware",
]

# ---- accounts & sessions
LOGIN_URL = "/accounts/login/"
LOGIN_REDIRECT_URL = "/accounts/home/"
AUTH_PASSWORD_VALIDATORS = [
    {"NAME": "django.contrib.auth.password_validation.UserAttributeSimilarityValidator"},
    {"NAME": "django.contrib.auth.password_validation.MinimumLengthValidator", "OPTIONS": {"min_length": 10}},
    {"NAME": "django.contrib.auth.password_validation.CommonPasswordValidator"},
    {"NAME": "django.contrib.auth.password_validation.NumericPasswordValidator"},
]
SESSION_COOKIE_AGE = int(SERVER.get("session_minutes", 60)) * 60   # signed out after this long without activity
SESSION_SAVE_EVERY_REQUEST = True
SESSION_EXPIRE_AT_BROWSER_CLOSE = True
SESSION_COOKIE_HTTPONLY = True
SESSION_COOKIE_SAMESITE = "Lax"
SESSION_COOKIE_NAME = "qacc_session"
CSRF_COOKIE_NAME = "qacc_csrf"
SESSION_COOKIE_SECURE = CSRF_COOKIE_SECURE = HTTPS
SECURE_CONTENT_TYPE_NOSNIFF = True
SECURE_REFERRER_POLICY = "same-origin"
X_FRAME_OPTIONS = "DENY"
if HTTPS:
    SECURE_PROXY_SSL_HEADER = ("HTTP_X_FORWARDED_PROTO", "https")
    SECURE_HSTS_SECONDS = 31536000

ROOT_URLCONF = "qacc.urls"
WSGI_APPLICATION = "qacc.wsgi.application"

TEMPLATES = [{
    "BACKEND": "django.template.backends.django.DjangoTemplates",
    "DIRS": [BUNDLE_DIR / "core" / "templates", BUNDLE_DIR / "fieldops" / "templates"],
    "APP_DIRS": False,
    "OPTIONS": {"context_processors": ["django.template.context_processors.request",
                                       "django.contrib.auth.context_processors.auth",
                                       "core.views.nav_context"]},
}]

DATABASES = {"default": {"ENGINE": "django.db.backends.sqlite3", "NAME": DATA_DIR / "qa_command_centre.sqlite3",
                         "OPTIONS": {"timeout": 20}}}
DEFAULT_AUTO_FIELD = "django.db.models.BigAutoField"

LANGUAGE_CODE = "en-gb"
TIME_ZONE = "Africa/Lagos"
USE_I18N = False
USE_TZ = True

STATIC_URL = "/static/"
STATIC_DIR = BUNDLE_DIR / "core" / "static"
DATA_UPLOAD_MAX_MEMORY_SIZE = 50 * 1024 * 1024
FILE_UPLOAD_MAX_MEMORY_SIZE = 50 * 1024 * 1024
DATA_UPLOAD_MAX_NUMBER_FIELDS = 5000

APP_NAME = "QA Command Centre"
APP_VERSION = "5.0"
