from __future__ import annotations

import calendar
import os
import sys
import threading
from datetime import datetime
from pathlib import Path
from tkinter import (
    BOTH,
    Canvas,
    DISABLED,
    END,
    LEFT,
    NORMAL,
    RIGHT,
    HORIZONTAL,
    VERTICAL,
    BooleanVar,
    StringVar,
    Text,
    Tk,
    Toplevel,
    WORD,
    PhotoImage,
    filedialog,
    messagebox,
    ttk,
)

import pandas as pd

from app_version import APP_VERSION
from config_manager import ConfigManager
from excel_loader import ExcelValidationError, build_preview_rows, load_excel
from image_downloader import ImageDownloader
from sender import KakaoTalkSender, SendArtifacts, SendStats


class KakaoSenderGUI:
    """Builds and controls the tkinter desktop application."""

    def __init__(self, root: Tk) -> None:
        self.root = root
        self.config_manager = ConfigManager()
        self.sender = KakaoTalkSender(self.config_manager)
        self.image_downloader = ImageDownloader(Path(os.environ.get("TEMP", ".")) / "BongritTalk" / "image_cache")
        self.dataframe = pd.DataFrame()
        self.file_path: Path | None = None
        self.worker_thread: threading.Thread | None = None
        self.image_prepare_thread: threading.Thread | None = None
        self.last_artifacts: SendArtifacts | None = None
        self._schedule_refresh_job: str | None = None

        self.file_var = StringVar(value="선택된 파일 없음")
        self.status_var = StringVar(value="엑셀 또는 CSV 파일을 불러와 주세요.")
        self.start_row_var = StringVar(value="1")
        self.min_delay_var = StringVar(
            value=str(self.config_manager.config["timing"]["min_message_delay"])
        )
        self.max_delay_var = StringVar(
            value=str(self.config_manager.config["timing"]["max_message_delay"])
        )
        self.total_var = StringVar(value="0")
        self.success_var = StringVar(value="0")
        self.failure_var = StringVar(value="0")
        self.current_row_var = StringVar(value="-")
        self.current_target_var = StringVar(value="-")
        self.window_title_var = StringVar(
            value=self.config_manager.config["window_title_keyword"]
        )

        self.test_mode_var = BooleanVar(
            value=bool(self.config_manager.config["test_mode_enabled"])
        )
        self.confirm_var = BooleanVar(
            value=bool(self.config_manager.config["confirm_before_send"])
        )
        self.send_enter_var = BooleanVar(
            value=bool(self.config_manager.config["send_with_enter"])
        )
        self.schedule_enabled_var = BooleanVar(value=False)
        self.batch_schedule_var = StringVar(value="")
        self.test_mode_action_var = StringVar(
            value=str(self.config_manager.config["test_mode_action"])
        )

        self._build_ui()
        self.schedule_enabled_var.trace_add("write", self._on_schedule_setting_changed)
        self.batch_schedule_var.trace_add("write", self._on_schedule_setting_changed)

    def _resource_path(self, relative_path: str) -> Path:
        base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
        return base_path / relative_path

    def _build_ui(self) -> None:
        style = ttk.Style(self.root)
        style.configure("Treeview", rowheight=30)

        root_frame = ttk.Frame(self.root, padding=12)
        root_frame.pack(fill=BOTH, expand=True)

        top_frame = ttk.LabelFrame(root_frame, text="파일 선택", padding=12)
        top_frame.pack(fill="x", pady=(0, 10))

        ttk.Button(top_frame, text="파일 불러오기", command=self.load_excel_file).pack(
            side=LEFT, padx=(0, 8)
        )
        ttk.Button(top_frame, text="사용 매뉴얼", command=self.open_user_manual).pack(
            side=LEFT, padx=(0, 12)
        )
        ttk.Label(top_frame, textvariable=self.file_var).pack(side=LEFT, padx=(0, 12))
        ttk.Label(top_frame, textvariable=self.status_var, foreground="blue").pack(side=LEFT)
        ttk.Label(
            top_frame,
            text="카카오톡 PC로그인 해야 사용가능합니다.",
            foreground="red",
        ).pack(side=LEFT, padx=(16, 0))

        content_frame = ttk.Frame(root_frame)
        content_frame.pack(fill=BOTH, expand=True)
        content_frame.columnconfigure(0, weight=1)
        content_frame.columnconfigure(1, weight=0, minsize=310)
        content_frame.rowconfigure(0, weight=1)

        table_frame = ttk.LabelFrame(content_frame, text="업로드 데이터 미리보기", padding=12)
        table_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(table_frame, show="headings")
        self.tree.grid(row=0, column=0, sticky="nsew")

        tree_scroll = ttk.Scrollbar(table_frame, orient=VERTICAL, command=self.tree.yview)
        tree_scroll.grid(row=0, column=1, sticky="ns")
        tree_xscroll = ttk.Scrollbar(table_frame, orient=HORIZONTAL, command=self.tree.xview)
        tree_xscroll.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=tree_scroll.set, xscrollcommand=tree_xscroll.set)

        side_frame = ttk.Frame(content_frame, width=300)
        side_frame.grid(row=0, column=1, sticky="ns")
        side_frame.columnconfigure(0, weight=1)
        side_frame.rowconfigure(0, weight=1)
        side_frame.pack_propagate(False)
        side_frame.grid_propagate(False)

        side_canvas = Canvas(side_frame, width=300, highlightthickness=0)
        side_canvas.grid(row=0, column=0, sticky="nsew")
        side_scroll = ttk.Scrollbar(side_frame, orient=VERTICAL, command=side_canvas.yview)
        side_scroll.grid(row=0, column=1, sticky="ns")
        side_canvas.configure(yscrollcommand=side_scroll.set)

        side_content = ttk.Frame(side_canvas)
        side_window = side_canvas.create_window((0, 0), window=side_content, anchor="nw")
        side_content.bind(
            "<Configure>",
            lambda _event: side_canvas.configure(scrollregion=side_canvas.bbox("all")),
        )
        side_canvas.bind(
            "<Configure>",
            lambda event: side_canvas.itemconfigure(side_window, width=event.width),
        )

        def _scroll_side_panel(event: object) -> None:
            delta = getattr(event, "delta", 0)
            side_canvas.yview_scroll(int(-1 * (delta / 120)), "units")

        side_content.bind("<Enter>", lambda _event: side_canvas.bind_all("<MouseWheel>", _scroll_side_panel))
        side_content.bind("<Leave>", lambda _event: side_canvas.unbind_all("<MouseWheel>"))

        option_frame = ttk.LabelFrame(side_content, text="발송 옵션", padding=12)
        option_frame.pack(fill="x", pady=(0, 10))

        brand_frame = ttk.Frame(option_frame)
        brand_frame.pack(fill="x", pady=(0, 10))

        self.logo_image = None
        logo_path = self._resource_path("assets/videogreet_logo.png")
        if logo_path.exists():
            try:
                self.logo_image = PhotoImage(file=str(logo_path)).subsample(6, 6)
                ttk.Label(brand_frame, image=self.logo_image).pack(anchor="w")
            except Exception:
                self.logo_image = None

        ttk.Label(
            brand_frame,
            text=(
                "서비스명: 본그릿톡\n"
                "회사명: 주식회사 본웨이브\n"
                f"버전: {APP_VERSION}\n"
                "문의: contact@vongreet.com"
            ),
            justify=LEFT,
        ).pack(anchor="w", pady=(6, 0))

        ttk.Label(
            option_frame,
            text=(
                "주의: 이 프로그램은 사용자가 직접\n"
                "관리하는 대상에게 1:1 개인 안내\n"
                "메시지를 보내는 용도입니다."
            ),
            foreground="red",
            justify=LEFT,
            wraplength=250,
        ).pack(anchor="w", pady=(0, 8))

        ttk.Checkbutton(
            option_frame,
            text="테스트 모드",
            variable=self.test_mode_var,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            option_frame,
            text="전송 전 확인창 표시",
            variable=self.confirm_var,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            option_frame,
            text="Enter로 실제 전송",
            variable=self.send_enter_var,
        ).pack(anchor="w", pady=(2, 8))
        ttk.Checkbutton(
            option_frame,
            text="예약 발송 사용",
            variable=self.schedule_enabled_var,
        ).pack(anchor="w", pady=2)

        ttk.Label(option_frame, text="전체 예약 시작시간").pack(anchor="w")
        schedule_row = ttk.Frame(option_frame)
        schedule_row.pack(anchor="w", fill="x")
        ttk.Entry(schedule_row, textvariable=self.batch_schedule_var, width=21).pack(
            side=LEFT
        )
        ttk.Button(
            schedule_row,
            text="선택",
            width=6,
            command=self.open_schedule_picker,
        ).pack(side=LEFT, padx=(6, 0))
        ttk.Label(
            option_frame,
            text="예: 2026-04-27 15:30 또는 15:30\n비우면 각 행의 예약시간/발송시간 사용",
            foreground="gray",
            justify=LEFT,
        ).pack(anchor="w", pady=(0, 8))

        ttk.Label(option_frame, text="테스트 모드 방식").pack(anchor="w")
        test_mode_box = ttk.Combobox(
            option_frame,
            textvariable=self.test_mode_action_var,
            state="readonly",
            values=["preview", "log_only"],
            width=20,
        )
        test_mode_box.pack(anchor="w", pady=(0, 8))

        ttk.Label(option_frame, text="시작 행 번호").pack(anchor="w")
        ttk.Entry(option_frame, textvariable=self.start_row_var, width=12).pack(
            anchor="w", pady=(0, 8)
        )

        ttk.Label(option_frame, text="최소 대기시간 (초)").pack(anchor="w")
        ttk.Entry(option_frame, textvariable=self.min_delay_var, width=12).pack(
            anchor="w"
        )
        ttk.Label(option_frame, text="최대 대기시간 (초)").pack(anchor="w")
        ttk.Entry(option_frame, textvariable=self.max_delay_var, width=12).pack(
            anchor="w", pady=(0, 8)
        )

        status_frame = ttk.LabelFrame(side_content, text="진행 상태", padding=12)
        status_frame.pack(fill="x")
        self._add_status_row(status_frame, "총 건수", self.total_var)
        self._add_status_row(status_frame, "성공", self.success_var)
        self._add_status_row(status_frame, "실패", self.failure_var)
        self._add_status_row(status_frame, "현재 행", self.current_row_var)
        self._add_status_row(status_frame, "현재 대상", self.current_target_var)

        bottom_frame = ttk.LabelFrame(root_frame, text="실행 버튼", padding=12)
        bottom_frame.pack(fill="x", pady=(10, 0))

        self.settings_button = ttk.Button(
            bottom_frame, text="설정", command=self.open_settings_window
        )
        self.settings_button.pack(side=LEFT, padx=(0, 6))

        self.test_button = ttk.Button(
            bottom_frame, text="테스트 발송", command=self.run_single_test
        )
        self.test_button.pack(side=LEFT, padx=(0, 6))

        self.start_button = ttk.Button(bottom_frame, text="시작", command=self.start_sending)
        self.start_button.pack(side=LEFT, padx=(0, 6))

        self.pause_button = ttk.Button(
            bottom_frame, text="일시정지", command=self.pause_sending, state=DISABLED
        )
        self.pause_button.pack(side=LEFT, padx=(0, 6))

        self.resume_button = ttk.Button(
            bottom_frame, text="재개", command=self.resume_sending, state=DISABLED
        )
        self.resume_button.pack(side=LEFT, padx=(0, 6))

        self.stop_button = ttk.Button(
            bottom_frame, text="중지", command=self.stop_sending, state=DISABLED
        )
        self.stop_button.pack(side=LEFT, padx=(0, 6))

        ttk.Button(bottom_frame, text="로그 열기", command=self.open_logs_folder).pack(
            side=LEFT
        )

    def _add_status_row(self, parent: ttk.Widget, label: str, variable: StringVar) -> None:
        row = ttk.Frame(parent)
        row.pack(fill="x", pady=2)
        ttk.Label(row, text=f"{label}: ", width=10).pack(side=LEFT)
        ttk.Label(row, textvariable=variable).pack(side=LEFT)

    def open_user_manual(self) -> None:
        manual_path = self._resource_path("USER_MANUAL.md")
        if not manual_path.exists():
            manual_path = Path(__file__).resolve().parent / "USER_MANUAL.md"

        try:
            manual_text = manual_path.read_text(encoding="utf-8")
        except Exception as error:
            messagebox.showerror("매뉴얼 열기 실패", f"사용 매뉴얼을 열 수 없습니다.\n\n{error}")
            return

        manual_window = Toplevel(self.root)
        manual_window.title("본그릿톡 사용 매뉴얼")
        manual_window.geometry("860x680")
        manual_window.minsize(680, 520)

        frame = ttk.Frame(manual_window, padding=12)
        frame.pack(fill=BOTH, expand=True)
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(1, weight=1)

        ttk.Label(
            frame,
            text="본그릿톡 사용 매뉴얼",
            font=("", 14, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 8))

        text_widget = Text(frame, wrap=WORD, padx=10, pady=10)
        text_widget.grid(row=1, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(frame, orient=VERTICAL, command=text_widget.yview)
        scrollbar.grid(row=1, column=1, sticky="ns")
        text_widget.configure(yscrollcommand=scrollbar.set)
        text_widget.insert("1.0", manual_text)
        text_widget.configure(state=DISABLED)

    def load_excel_file(self) -> None:
        file_path = filedialog.askopenfilename(
            title="엑셀 또는 CSV 파일 선택",
            filetypes=[
                ("지원 파일", "*.xlsx;*.csv"),
                ("Excel Files", "*.xlsx"),
                ("CSV Files", "*.csv"),
            ],
        )
        if not file_path:
            return

        try:
            self.dataframe = load_excel(file_path)
            self.file_path = Path(file_path)
            self.file_var.set(str(self.file_path))
            self.status_var.set("파일을 불러왔습니다. 이름과 메시지만 있어도 됩니다.")
            self._apply_batch_schedule_to_dataframe(refresh=False)
            self._prepare_image_files_async()
            self._populate_tree()
            self.total_var.set(str(len(self.dataframe)))
            self.success_var.set("0")
            self.failure_var.set("0")
            self.current_row_var.set("-")
            self.current_target_var.set("-")
        except ExcelValidationError as error:
            messagebox.showerror("엑셀 오류", str(error))
        except Exception as error:
            messagebox.showerror("파일 열기 실패", f"상세 오류:\n{error}")

    def _populate_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        if self.dataframe.empty:
            self.tree["columns"] = ()
            return

        columns = [column for column in self.dataframe.columns if not str(column).startswith("_")]
        self.tree["columns"] = columns

        for column in columns:
            self.tree.heading(column, text=column)
            self.tree.column(
                column,
                width=self._preview_column_width(column),
                minwidth=self._preview_column_min_width(column),
                anchor="w" if column in {"메시지", "이미지URL", "영상URL", "실패사유", "이메일"} else "center",
                stretch=column in {"메시지", "이미지URL", "영상URL"},
            )

        preview_dataframe = self.dataframe[columns]
        for index, row in enumerate(build_preview_rows(preview_dataframe, limit=len(preview_dataframe))):
            self.tree.insert("", END, iid=str(index), values=row)

    def _preview_column_width(self, column: str) -> int:
        widths = {
            "이름": 95,
            "메시지": 560,
            "카카오톡대화명": 140,
            "이미지URL": 260,
            "영상URL": 260,
            "예약시간": 150,
            "발송여부": 95,
            "발송시간": 155,
            "실패사유": 260,
            "이메일": 200,
            "전화번호": 140,
            "상태": 90,
        }
        return widths.get(column, 140)

    def _preview_column_min_width(self, column: str) -> int:
        if column == "메시지":
            return 360
        if column in {"이미지URL", "영상URL", "실패사유", "이메일"}:
            return 160
        return 80

    def _prepare_image_files_async(self) -> None:
        if self.dataframe.empty:
            return
        if self.image_prepare_thread and self.image_prepare_thread.is_alive():
            return

        if "_이미지파일" not in self.dataframe.columns:
            self.dataframe["_이미지파일"] = ""
        if "이미지준비" not in self.dataframe.columns and self._has_image_url_rows():
            self.dataframe["이미지준비"] = ""

        self.status_var.set("이미지 URL을 미리 다운로드하는 중입니다...")
        self.image_prepare_thread = threading.Thread(target=self._prepare_image_files_worker, daemon=True)
        self.image_prepare_thread.start()

    def _prepare_image_files_worker(self) -> None:
        prepared = 0
        failed = 0
        total = 0

        for index, row in self.dataframe.copy().iterrows():
            image_url = self._get_image_url_from_row(row)
            if not image_url:
                continue

            total += 1
            try:
                image_path = self.image_downloader.get_image_file(image_url)
                self.dataframe.at[index, "_이미지파일"] = str(image_path)
                self.dataframe.at[index, "이미지준비"] = "완료"
                prepared += 1
            except Exception as error:
                self.dataframe.at[index, "_이미지파일"] = ""
                self.dataframe.at[index, "이미지준비"] = f"실패: {error}"
                failed += 1

            self.root.after(0, self._populate_tree)
            self.root.after(
                0,
                lambda prepared=prepared, failed=failed, total=total: self.status_var.set(
                    f"이미지 준비 중: 완료 {prepared}건 / 실패 {failed}건 / 대상 {total}건"
                ),
            )

        self.root.after(0, self._populate_tree)
        if total:
            self.root.after(
                0,
                lambda: self.status_var.set(f"이미지 준비 완료: 성공 {prepared}건, 실패 {failed}건"),
            )
        else:
            self.root.after(0, lambda: self.status_var.set("파일을 불러왔습니다. 이미지URL 대상은 없습니다."))

    def _has_image_url_rows(self) -> bool:
        return any(self._get_image_url_from_row(row) for _, row in self.dataframe.iterrows())

    @staticmethod
    def _get_image_url_from_row(row: pd.Series) -> str:
        candidate_columns = [
            "이미지URL",
            "이미지 URL",
            "이미지 url",
            "이미지_url",
            "이미지링크",
            "이미지 링크",
            "ImageURL",
            "Image URL",
            "image_url",
            "imageUrl",
            "img_url",
        ]
        row_values = {str(key): value for key, value in row.items()}
        for column in candidate_columns:
            value = str(row_values.get(column, "")).strip()
            if value.lower().startswith(("http://", "https://")):
                return value

        for column, raw_value in row_values.items():
            value = str(raw_value).strip()
            normalized = "".join(char.lower() for char in str(column) if char.isalnum())
            if not value.lower().startswith(("http://", "https://")):
                continue
            if ("이미지" in normalized or "image" in normalized or "img" in normalized) and (
                "url" in normalized or "링크" in normalized or "link" in normalized
            ):
                return value
        return ""

    def _on_schedule_setting_changed(self, *_args: object) -> None:
        if self._schedule_refresh_job is not None:
            self.root.after_cancel(self._schedule_refresh_job)
        self._schedule_refresh_job = self.root.after(250, self._apply_batch_schedule_to_dataframe)

    def _apply_batch_schedule_to_dataframe(self, refresh: bool = True) -> None:
        self._schedule_refresh_job = None
        if self.dataframe.empty:
            return
        if not self.schedule_enabled_var.get():
            return

        schedule_text = self.batch_schedule_var.get().strip()
        if not schedule_text:
            return

        if "예약시간" not in self.dataframe.columns:
            self.dataframe["예약시간"] = ""

        self.dataframe["예약시간"] = schedule_text
        self.status_var.set(f"전체 예약시간을 미리보기에 반영했습니다: {schedule_text}")

        if refresh:
            self._populate_tree()

    def _save_runtime_settings(self) -> bool:
        try:
            min_delay = max(2.0, float(self.min_delay_var.get().strip()))
            max_delay = max(min_delay, float(self.max_delay_var.get().strip()))
            config = self.config_manager.config
            config["window_title_keyword"] = self.window_title_var.get().strip() or "KakaoTalk,카카오톡"
            config["timing"]["min_message_delay"] = min_delay
            config["timing"]["max_message_delay"] = max_delay
            config["send_with_enter"] = bool(self.send_enter_var.get())
            config["confirm_before_send"] = bool(self.confirm_var.get())
            config["test_mode_enabled"] = bool(self.test_mode_var.get())
            config["test_mode_action"] = self.test_mode_action_var.get().strip() or "preview"
            self.config_manager.save(config)
            self.min_delay_var.set(str(min_delay))
            self.max_delay_var.set(str(max_delay))
            return True
        except ValueError:
            messagebox.showerror("입력 오류", "대기시간은 숫자로 입력해 주세요.")
            return False

    def open_settings_window(self) -> None:
        window = Toplevel(self.root)
        window.title("설정")
        window.geometry("420x220")
        window.resizable(False, False)

        frame = ttk.Frame(window, padding=12)
        frame.pack(fill=BOTH, expand=True)

        ttk.Label(frame, text="카카오톡 창 제목 키워드 (쉼표로 여러 개 가능)").pack(anchor="w")
        ttk.Entry(frame, textvariable=self.window_title_var, width=30).pack(anchor="w", pady=(0, 8))

        ttk.Label(
            frame,
            text=(
                "이 버전은 좌표를 사용하지 않습니다.\n"
                "실행 중인 카카오톡 창과 입력 컨트롤을 자동으로 찾습니다.\n"
                "창 제목 키워드는 보통 `KakaoTalk,카카오톡` 그대로 두면 됩니다."
            ),
            justify=LEFT,
        ).pack(anchor="w", pady=(0, 12))

        ttk.Button(frame, text="설정 저장", command=self._save_settings_from_popup).pack(anchor="w")

    def _save_settings_from_popup(self) -> None:
        if self._save_runtime_settings():
            self.status_var.set("설정을 저장했습니다.")

    def open_schedule_picker(self) -> None:
        now = datetime.now()
        selected_date = {"year": now.year, "month": now.month, "day": now.day}

        window = Toplevel(self.root)
        window.title("예약 날짜/시간 선택")
        window.geometry("360x420")
        window.resizable(False, False)
        window.transient(self.root)

        frame = ttk.Frame(window, padding=12)
        frame.pack(fill=BOTH, expand=True)

        header = ttk.Frame(frame)
        header.pack(fill="x", pady=(0, 8))

        month_label = StringVar()
        days_frame = ttk.Frame(frame)
        days_frame.pack(fill="x")

        def render_calendar() -> None:
            for child in days_frame.winfo_children():
                child.destroy()

            month_label.set(f"{selected_date['year']}년 {selected_date['month']:02d}월")

            for column, day_name in enumerate(["월", "화", "수", "목", "금", "토", "일"]):
                ttk.Label(days_frame, text=day_name, anchor="center", width=4).grid(
                    row=0, column=column, padx=2, pady=2
                )

            month_matrix = calendar.monthcalendar(selected_date["year"], selected_date["month"])
            for row_index, week in enumerate(month_matrix, start=1):
                for column_index, day in enumerate(week):
                    if day == 0:
                        ttk.Label(days_frame, text="", width=4).grid(
                            row=row_index, column=column_index, padx=2, pady=2
                        )
                        continue

                    def select_day(value: int = day) -> None:
                        selected_date["day"] = value
                        render_calendar()
                        update_preview()

                    button_text = f"[{day}]" if day == selected_date["day"] else str(day)
                    ttk.Button(days_frame, text=button_text, width=4, command=select_day).grid(
                        row=row_index, column=column_index, padx=2, pady=2
                    )

        def move_month(delta: int) -> None:
            year = selected_date["year"]
            month = selected_date["month"] + delta
            if month < 1:
                year -= 1
                month = 12
            elif month > 12:
                year += 1
                month = 1

            selected_date["year"] = year
            selected_date["month"] = month
            last_day = calendar.monthrange(year, month)[1]
            selected_date["day"] = min(selected_date["day"], last_day)
            render_calendar()
            update_preview()

        ttk.Button(header, text="<", width=4, command=lambda: move_month(-1)).pack(side=LEFT)
        ttk.Label(header, textvariable=month_label, anchor="center").pack(
            side=LEFT, fill="x", expand=True
        )
        ttk.Button(header, text=">", width=4, command=lambda: move_month(1)).pack(side=RIGHT)

        time_frame = ttk.LabelFrame(frame, text="시간 선택", padding=10)
        time_frame.pack(fill="x", pady=(14, 8))

        current_hour = f"{now.hour:02d}"
        current_minute = f"{(now.minute // 5) * 5:02d}"
        hour_var = StringVar(value=current_hour)
        minute_var = StringVar(value=current_minute)

        ttk.Label(time_frame, text="시").pack(side=LEFT)
        ttk.Combobox(
            time_frame,
            textvariable=hour_var,
            values=[f"{hour:02d}" for hour in range(24)],
            width=5,
            state="readonly",
        ).pack(side=LEFT, padx=(6, 12))
        ttk.Label(time_frame, text="분").pack(side=LEFT)
        ttk.Combobox(
            time_frame,
            textvariable=minute_var,
            values=[f"{minute:02d}" for minute in range(0, 60, 5)],
            width=5,
            state="readonly",
        ).pack(side=LEFT, padx=(6, 0))

        preview_var = StringVar()

        def update_preview() -> None:
            preview_var.set(
                f"{selected_date['year']}-{selected_date['month']:02d}-{selected_date['day']:02d} "
                f"{hour_var.get()}:{minute_var.get()}"
            )

        def apply_value() -> None:
            update_preview()
            self.schedule_enabled_var.set(True)
            self.batch_schedule_var.set(preview_var.get())
            self._apply_batch_schedule_to_dataframe(refresh=True)
            window.destroy()

        footer = ttk.Frame(frame)
        footer.pack(fill="x", pady=(10, 0))
        ttk.Label(footer, textvariable=preview_var, foreground="blue").pack(
            anchor="w", pady=(0, 8)
        )
        ttk.Button(footer, text="적용", command=apply_value).pack(side=LEFT)
        ttk.Button(footer, text="취소", command=window.destroy).pack(side=LEFT, padx=(6, 0))

        hour_var.trace_add("write", lambda *_args: update_preview())
        minute_var.trace_add("write", lambda *_args: update_preview())
        render_calendar()
        update_preview()

    def start_sending(self) -> None:
        self._start_worker(test_one_only=False, force_real_send=True)

    def run_single_test(self) -> None:
        self._start_worker(test_one_only=True, force_real_send=True)

    def _start_worker(self, test_one_only: bool, force_real_send: bool = False) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            messagebox.showwarning("진행 중", "이미 발송 작업이 실행 중입니다.")
            return

        if self.dataframe.empty:
            messagebox.showwarning("파일 필요", "먼저 엑셀 파일을 불러와 주세요.")
            return

        self._apply_batch_schedule_to_dataframe(refresh=True)

        if not self._save_runtime_settings():
            return

        try:
            start_row = max(1, int(self.start_row_var.get().strip()))
        except ValueError:
            messagebox.showerror("입력 오류", "시작 행 번호는 1 이상의 숫자로 입력해 주세요.")
            return

        start_index = max(0, start_row - 1)
        if start_index >= len(self.dataframe):
            messagebox.showerror("입력 오류", "시작 행 번호가 데이터 범위를 벗어났습니다.")
            return

        if self.image_prepare_thread and self.image_prepare_thread.is_alive():
            messagebox.showwarning(
                "이미지 준비 중",
                "이미지 파일을 다운로드해 카카오톡 첨부 준비 중입니다.\n"
                "상단 상태가 '이미지 준비 완료'로 바뀐 뒤 시작해 주세요.",
            )
            return

        self._set_running_state(True)
        self.status_var.set("발송 준비 중...")

        self.worker_thread = threading.Thread(
            target=self._worker_send,
            args=(start_index, bool(self.test_mode_var.get()), test_one_only, force_real_send),
            daemon=True,
        )
        self.worker_thread.start()

    def _worker_send(
        self,
        start_index: int,
        test_mode_enabled: bool,
        test_one_only: bool,
        force_real_send: bool,
    ) -> None:
        try:
            updated, artifacts = self.sender.send_messages(
                dataframe=self.dataframe,
                start_index=start_index,
                test_mode_enabled=(False if force_real_send else test_mode_enabled),
                test_mode_action=self.test_mode_action_var.get().strip(),
                test_one_only=test_one_only,
                schedule_enabled=bool(self.schedule_enabled_var.get()),
                batch_schedule_text=self.batch_schedule_var.get().strip(),
                confirm_before_send=bool(self.confirm_var.get()),
                ask_confirmation=self.ask_confirmation,
                on_status=self.update_status,
                on_progress=self.update_progress,
                on_row_update=self.update_row,
            )
            self.dataframe = updated
            self.last_artifacts = artifacts
            self.root.after(
                0,
                lambda: messagebox.showinfo(
                    "작업 완료",
                    "작업이 완료되었습니다.\n\n"
                    f"결과 파일:\n{artifacts.result_file_path}\n\n"
                    f"활동 로그:\n{artifacts.log_bundle.activity_log_path}\n\n"
                    f"오류 로그:\n{artifacts.log_bundle.traceback_log_path}",
                ),
            )
        except Exception as error:
            self.root.after(
                0,
                lambda: messagebox.showerror("발송 실패", f"상세 오류:\n{error}"),
            )
        finally:
            self.root.after(0, self._set_running_state, False)
            self.root.after(0, self._populate_tree)

    def ask_confirmation(self, row_number: int, target: str, message: str) -> bool:
        waiter = threading.Event()
        result = {"approved": False}

        def _prompt() -> None:
            result["approved"] = messagebox.askyesno(
                "전송 확인",
                f"{row_number}행\n대상: {target}\n\n메시지를 전송할까요?\n\n{message}",
            )
            waiter.set()

        self.root.after(0, _prompt)
        waiter.wait()
        return bool(result["approved"])

    def update_status(self, text: str) -> None:
        self.root.after(0, lambda: self.status_var.set(text))

    def update_progress(self, stats: SendStats) -> None:
        self.root.after(0, lambda: self.total_var.set(str(stats.total)))
        self.root.after(0, lambda: self.success_var.set(str(stats.success)))
        self.root.after(0, lambda: self.failure_var.set(str(stats.failure)))
        self.root.after(
            0, lambda: self.current_row_var.set(str(stats.current_row) if stats.current_row else "-")
        )
        self.root.after(0, lambda: self.current_target_var.set(stats.current_target))

    def update_row(self, index: int, result: dict[str, str]) -> None:
        for key, value in result.items():
            self.dataframe.at[index, key] = value

        def _apply() -> None:
            if str(index) in self.tree.get_children():
                columns = [column for column in self.dataframe.columns if not str(column).startswith("_")]
                values = [str(self.dataframe.iloc[index][column]) for column in columns]
                self.tree.item(str(index), values=values)
            else:
                self._populate_tree()

        self.root.after(0, _apply)

    def pause_sending(self) -> None:
        self.sender.pause()
        self.pause_button.configure(state=DISABLED)
        self.resume_button.configure(state=NORMAL)
        self.status_var.set("일시정지 상태입니다.")

    def resume_sending(self) -> None:
        self.sender.resume()
        self.pause_button.configure(state=NORMAL)
        self.resume_button.configure(state=DISABLED)
        self.status_var.set("발송을 재개합니다.")

    def stop_sending(self) -> None:
        self.sender.stop()
        self.status_var.set("중지 요청을 보냈습니다.")

    def open_logs_folder(self) -> None:
        logs_dir = Path(self.config_manager.config["logs_dir"]).resolve()
        logs_dir.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(logs_dir))
        except Exception as error:
            messagebox.showerror("로그 열기 실패", f"상세 오류:\n{error}")

    def _set_running_state(self, running: bool) -> None:
        self.start_button.configure(state=DISABLED if running else NORMAL)
        self.test_button.configure(state=DISABLED if running else NORMAL)
        self.settings_button.configure(state=DISABLED if running else NORMAL)
        self.pause_button.configure(state=NORMAL if running else DISABLED)
        self.resume_button.configure(state=DISABLED)
        self.stop_button.configure(state=NORMAL if running else DISABLED)
