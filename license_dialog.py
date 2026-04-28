from __future__ import annotations

import queue
import threading
import webbrowser
from tkinter import BOTH, DISABLED, END, LEFT, NORMAL, StringVar, Toplevel, ttk

from license_storage import save_license
from vongreet_api import validate_license


class LicenseDialog:
    """Modal license activation dialog shown before the main sender UI opens."""

    def __init__(self, parent: Toplevel, initial_message: str | None = None) -> None:
        self.parent = parent
        self.window = Toplevel(parent)
        self.window.title("본그릿톡 라이선스 인증")
        self.window.geometry("520x300")
        self.window.resizable(False, False)
        self.window.protocol("WM_DELETE_WINDOW", self._cancel)

        self.license_key: str | None = None
        self.key_var = StringVar(value="")
        self.message_var = StringVar(value=initial_message or "")
        self._auth_queue: queue.Queue[tuple[str, dict]] = queue.Queue()
        self._polling_auth = False

        self._build_ui()
        self.window.bind("<Return>", lambda _event: self._authenticate())
        self._show_on_top()
        self.window.grab_set()
        self.window.wait_window()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.window, padding=18)
        frame.pack(fill=BOTH, expand=True)

        ttk.Label(
            frame,
            text=(
                "본그릿(vongreet.com) 웹사이트의 [라이선스 관리] 메뉴에서 발급받은\n"
                "키를 입력하세요. (유료 플랜 사용자만 발급 가능)"
            ),
            justify=LEFT,
        ).pack(anchor="w", pady=(0, 14))

        ttk.Label(frame, text="라이선스 키").pack(anchor="w")
        self.key_entry = ttk.Entry(frame, textvariable=self.key_var, width=42)
        self.key_entry.pack(anchor="w", fill="x", pady=(4, 4))
        self.key_entry.bind("<KeyRelease>", self._normalize_key)
        self.key_entry.focus_set()

        ttk.Label(frame, text="예: VGT-XXXX-XXXX-XXXX-XXXX", foreground="gray").pack(
            anchor="w", pady=(0, 12)
        )

        button_row = ttk.Frame(frame)
        button_row.pack(anchor="w", pady=(0, 12))
        self.auth_button = ttk.Button(button_row, text="인증하기", command=self._authenticate)
        self.auth_button.pack(side=LEFT, padx=(0, 8))
        ttk.Button(
            button_row,
            text="본그릿 웹사이트 열기",
            command=lambda: webbrowser.open("https://vongreet.com/license"),
        ).pack(side=LEFT)

        self.result_label = ttk.Label(frame, textvariable=self.message_var, foreground="red")
        self.result_label.pack(anchor="w", fill="x")

    def _normalize_key(self, _event: object | None = None) -> None:
        value = self.key_var.get().upper().replace(" ", "")
        if value != self.key_var.get():
            cursor = self.key_entry.index("insert")
            self.key_var.set(value)
            self.key_entry.icursor(min(cursor, len(value)))

    def _authenticate(self) -> None:
        key = self.key_var.get().strip().upper()
        if not key:
            self._show_error("라이선스 키를 입력해 주세요.")
            return

        self.auth_button.configure(state=DISABLED)
        self.message_var.set("인증 중입니다. 잠시만 기다려 주세요...")
        threading.Thread(target=self._authenticate_worker, args=(key,), daemon=True).start()
        if not self._polling_auth:
            self._polling_auth = True
            self.window.after(100, self._poll_auth_result)

    def _authenticate_worker(self, key: str) -> None:
        try:
            result = validate_license(key)
        except Exception as error:
            result = {
                "valid": False,
                "reason": "server_error",
                "message": f"라이선스 인증 중 오류가 발생했습니다: {error}",
                "license": None,
            }
        self._auth_queue.put((key, result))

    def _poll_auth_result(self) -> None:
        try:
            key, result = self._auth_queue.get_nowait()
        except queue.Empty:
            self.window.after(100, self._poll_auth_result)
            return

        self._polling_auth = False
        self._handle_auth_result(key, result)

    def _handle_auth_result(self, key: str, result: dict) -> None:
        self.auth_button.configure(state=NORMAL)
        if result.get("valid"):
            try:
                save_license(key)
            except Exception as error:
                self._show_error(f"인증은 완료되었지만 라이선스 저장에 실패했습니다: {error}")
                return
            license_info = result.get("license") or {}
            user_email = license_info.get("user_email") or "사용자"
            self.license_key = key
            self.result_label.configure(foreground="blue")
            self.message_var.set(f"인증 완료. 환영합니다, {user_email}!")
            self.window.after(1000, self.window.destroy)
            return

        self._show_error(str(result.get("message") or "라이선스 인증에 실패했습니다."))

    def _show_error(self, message: str) -> None:
        self.result_label.configure(foreground="red")
        self.message_var.set(message)

    def _cancel(self) -> None:
        self.license_key = None
        self.window.destroy()

    def _show_on_top(self) -> None:
        self.window.update_idletasks()
        self.window.deiconify()
        self.window.lift()
        self.window.focus_force()
        self.window.attributes("-topmost", True)
        self.window.after(800, lambda: self.window.attributes("-topmost", False))
