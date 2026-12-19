"""Starts QA Command Centre on this computer only and opens it in the browser.
Double-click the .exe (or run `python launcher.py`). Close the black window to stop it."""
import json
import os
import socket
import sys
import threading
import time
import urllib.request
import webbrowser

os.environ.setdefault("DJANGO_SETTINGS_MODULE", "qacc.settings")
HOST, FIRST_PORT = "127.0.0.1", 8765


def lan_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("10.255.255.255", 1))
            return s.getsockname()[0]
    except OSError:
        return "this-computer's-IP"


def already_running(port):
    try:
        with urllib.request.urlopen(f"http://{HOST}:{port}/ping/", timeout=1.5) as r:
            return json.load(r).get("app") == "qacc"
    except Exception:
        return False


def free_port():
    for port in range(FIRST_PORT, FIRST_PORT + 20):
        if already_running(port):
            return port, True
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex((HOST, port)) != 0:
                return port, False
    raise SystemExit("No free port found between 8765 and 8784.")


def main():
    port, running = free_port()
    url = f"http://{HOST}:{port}/"
    if running:
        webbrowser.open(url)
        return
    import django
    django.setup()
    from django.core.management import call_command
    call_command("migrate", interactive=False, verbosity=0)
    from django.conf import settings
    from waitress import serve
    from qacc.wsgi import application
    from core.automation import inbox_path_display, start_watcher
    from fieldops.services import start_scheduler
    start_watcher(30)
    start_scheduler(600)
    bind = "0.0.0.0" if settings.SERVER_MODE else HOST

    print("=" * 60)
    print("  QA Command Centre is running")
    print(f"  Open {url} in your browser if it doesn't open by itself.")
    print("  Keep this window open while you work. Close it to stop.")
    print(f"  Inbox folder (files dropped here are imported): {inbox_path_display()}")
    if settings.SERVER_MODE:
        print(f"  SERVER MODE: other devices on the network can open http://{lan_ip()}:{port}/")
        print("  Every page needs a login. Use HTTPS in front of this before real use.")
    print("=" * 60)
    if "--no-browser" not in sys.argv:
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    serve(application, host=bind, port=port, threads=8, _quiet=True)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # keep the window open so the error can be read
        import traceback
        traceback.print_exc()
        print("\nSomething went wrong:", exc)
        time.sleep(30)
