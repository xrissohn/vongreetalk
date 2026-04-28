from __future__ import annotations

import sys
from pathlib import Path
from tkinter import PhotoImage, Tk, messagebox, ttk

from excel_loader import ensure_sample_excel
from gui import KakaoSenderGUI
from license_dialog import LicenseDialog
from license_storage import clear_license, load_license
from license_watcher import LicenseWatcher
from vongreet_api import validate_license


def resource_path(relative_path: str) -> Path:
    base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_path / relative_path


def main() -> None:
    ensure_sample_excel("sample_contacts.xlsx")
    root = Tk()
    root.title("본그릿톡")
    root.geometry("1380x820")
    root.minsize(1200, 760)

    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")

    icon_path = resource_path("assets/app.ico")
    if icon_path.exists():
        try:
            root.iconbitmap(default=str(icon_path))
        except Exception:
            pass

    logo_path = resource_path("assets/videogreet_logo.png")
    if logo_path.exists():
        try:
            root._app_icon_image = PhotoImage(file=str(logo_path))
            root.iconphoto(True, root._app_icon_image)
        except Exception:
            pass

    root.withdraw()
    if not _ensure_valid_license(root):
        root.destroy()
        return

    root.deiconify()
    app = KakaoSenderGUI(root)
    watcher = LicenseWatcher(lambda result: root.after(0, lambda: _handle_license_failure(root, app, watcher, result)))
    watcher.start()
    root.protocol("WM_DELETE_WINDOW", lambda: _close_app(root, watcher))
    root.mainloop()


def _ensure_valid_license(root: Tk, message: str | None = None) -> bool:
    saved_key = load_license()
    if saved_key:
        result = validate_license(saved_key)
        if result.get("valid"):
            return True
        clear_license()
        message = str(result.get("message") or "라이선스 재인증이 필요합니다.")

    dialog = LicenseDialog(root, initial_message=message)
    return bool(dialog.license_key)


def _handle_license_failure(root: Tk, app: KakaoSenderGUI, watcher: LicenseWatcher, result: dict) -> None:
    clear_license()
    message = str(result.get("message") or "라이선스 재인증이 필요합니다.")
    messagebox.showwarning("라이선스 재인증 필요", message)
    _lock_sender_ui(app)
    root.withdraw()
    if _ensure_valid_license(root, message):
        root.deiconify()
        _unlock_sender_ui(app)
        root.after(1000, watcher.start)
    else:
        root.destroy()


def _lock_sender_ui(app: KakaoSenderGUI) -> None:
    for button_name in (
        "settings_button",
        "test_button",
        "start_button",
        "pause_button",
        "resume_button",
        "stop_button",
    ):
        button = getattr(app, button_name, None)
        if button is not None:
            try:
                button.configure(state="disabled")
            except Exception:
                pass


def _unlock_sender_ui(app: KakaoSenderGUI) -> None:
    for button_name in ("settings_button", "test_button", "start_button"):
        button = getattr(app, button_name, None)
        if button is not None:
            try:
                button.configure(state="normal")
            except Exception:
                pass


def _close_app(root: Tk, watcher: LicenseWatcher) -> None:
    watcher.stop()
    root.destroy()


if __name__ == "__main__":
    main()
