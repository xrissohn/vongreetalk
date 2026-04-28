from __future__ import annotations

import ctypes
import io
import os
import random
import tempfile
import threading
import time
from dataclasses import dataclass
from datetime import datetime
from datetime import timedelta
from pathlib import Path
from typing import Callable
from ctypes import wintypes

import pandas as pd
import pyperclip
from PIL import Image
from pywinauto import Desktop
from pywinauto.controls.uiawrapper import UIAWrapper
from pywinauto.findwindows import ElementNotFoundError
from pywinauto.keyboard import send_keys

from config_manager import ConfigManager
from excel_loader import is_blank_row, prepare_result_path, save_result_excel
from image_downloader import ImageDownloadError, ImageDownloader
from logger_util import LogBundle, LogManager


WM_SETTEXT = 0x000C
WM_CLOSE = 0x0010
WM_PASTE = 0x0302
WM_KEYDOWN = 0x0100
WM_KEYUP = 0x0101
CF_HDROP = 15
CF_DIB = 8
VK_BACK = 0x08
VK_CONTROL = 0x11
VK_RETURN = 0x0D
VK_ESCAPE = 0x1B
VK_SHIFT = 0x10
SW_RESTORE = 9

user32 = ctypes.windll.user32
kernel32 = ctypes.windll.kernel32
kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
user32.SetClipboardData.restype = wintypes.HANDLE
user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]

GHND = 0x0042
GMEM_MOVEABLE = 0x0002
GMEM_ZEROINIT = 0x0040
DROPFILES_P_WIDE_OFFSET = 20

EnumWindowsProc = ctypes.WINFUNCTYPE(ctypes.c_bool, wintypes.HWND, wintypes.LPARAM)


class SenderError(Exception):
    """Raised when KakaoTalk automation cannot continue safely."""


@dataclass
class SendStats:
    total: int = 0
    success: int = 0
    failure: int = 0
    skipped: int = 0
    current_target: str = "-"
    current_row: int = 0


@dataclass
class SendArtifacts:
    result_file_path: Path
    log_bundle: LogBundle


class KakaoTalkSender:
    """Automates KakaoTalk PC with guard rails for small, consented sends."""

    def __init__(self, config_manager: ConfigManager) -> None:
        self.config_manager = config_manager
        self.log_manager: LogManager | None = None
        cache_dir = Path(tempfile.gettempdir()) / "BongritTalk" / "image_cache"
        self.image_downloader = ImageDownloader(cache_dir)
        self.pause_event = threading.Event()
        self.stop_event = threading.Event()
        self.pause_event.set()

    def pause(self) -> None:
        self.pause_event.clear()

    def resume(self) -> None:
        self.pause_event.set()

    def stop(self) -> None:
        self.stop_event.set()
        self.pause_event.set()

    def reset_controls(self) -> None:
        self.stop_event.clear()
        self.pause_event.set()

    def send_messages(
        self,
        dataframe: pd.DataFrame,
        start_index: int,
        test_mode_enabled: bool,
        test_mode_action: str,
        test_one_only: bool,
        schedule_enabled: bool,
        batch_schedule_text: str,
        confirm_before_send: bool,
        ask_confirmation: Callable[[int, str, str], bool] | None,
        on_status: Callable[[str], None],
        on_progress: Callable[[SendStats], None],
        on_row_update: Callable[[int, dict[str, str]], None],
    ) -> tuple[pd.DataFrame, SendArtifacts]:
        self.reset_controls()
        config = self.config_manager.config
        log_manager = LogManager(config["logs_dir"])
        self.log_manager = log_manager
        effective_test_mode_enabled = test_mode_enabled and not test_one_only
        batch_schedule_at = (
            self._parse_schedule_time(batch_schedule_text)
            if schedule_enabled and batch_schedule_text.strip()
            else None
        )

        working = dataframe.copy()
        for column in ["발송여부", "발송시간", "실패사유"]:
            if column not in working.columns:
                working[column] = ""

        result_path = prepare_result_path(
            log_manager.log_dir,
            prefix=str(config.get("result_prefix", "result")),
        )
        save_result_excel(working, result_path)

        stats = SendStats(total=max(0, len(working) - start_index))
        on_progress(stats)
        log_manager.info(
            f"작업 시작: start_index={start_index}, test_mode={effective_test_mode_enabled}, "
            f"test_action={test_mode_action}, total={stats.total}"
        )
        log_manager.log_failure_detail("실행 시작", "traceback 로그 파일 생성 및 단계 기록 시작")

        countdown_seconds = int(config["timing"]["countdown_seconds"])
        for remaining in range(countdown_seconds, 0, -1):
            if self.stop_event.is_set():
                on_status("카운트다운 중 사용자가 중지했습니다.")
                save_result_excel(working, result_path)
                return working, SendArtifacts(result_file_path=result_path, log_bundle=log_manager.bundle)
            on_status(f"{remaining}초 후 발송을 시작합니다.")
            time.sleep(1)

        on_status("발송을 시작합니다.")

        for index in range(start_index, len(working)):
            self._wait_if_paused()
            if self.stop_event.is_set():
                on_status("사용자 요청으로 발송이 중지되었습니다.")
                log_manager.warning("사용자 요청으로 작업이 중지되었습니다.")
                break

            row = working.iloc[index]
            excel_row_number = index + 1
            target = str(row.get("카카오톡대화명", "")).strip()
            if not target:
                target = str(row.get("이름", "")).strip()
            message = str(row.get("메시지", "")).strip()
            image_url = self._get_first_text_value(
                row,
                [
                    "이미지URL",
                    "이미지 URL",
                    "이미지 url",
                    "이미지_url",
                    "이미지링크",
                    "이미지 링크",
                    "ImageURL",
                    "Image URL",
                    "image url",
                    "image_url",
                    "imageUrl",
                    "image",
                ],
            )
            if not image_url:
                image_url = self._find_image_url_by_header(row)
            image_file_path = str(row.get("_이미지파일", "")).strip()
            stats.current_target = target or "(대화명 없음)"
            stats.current_row = excel_row_number
            on_progress(stats)

            try:
                if is_blank_row(row):
                    result = {
                        "발송여부": "건너뜀",
                        "발송시간": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "실패사유": "빈 행",
                    }
                    stats.skipped += 1
                    self._apply_row_result(working, index, result, on_row_update)
                    on_status(f"{excel_row_number}행은 빈 행이라 건너뜁니다.")
                    log_manager.info(f"{excel_row_number}행 건너뜀: 빈 행")
                    save_result_excel(working, result_path)
                    on_progress(stats)
                    continue

                if not target:
                    raise SenderError("검색할 이름 또는 카카오톡대화명이 비어 있습니다.")
                if not message:
                    raise SenderError("메시지가 비어 있습니다.")
                if image_url:
                    log_manager.info(
                        f"{excel_row_number}행 이미지URL 감지: {image_url[:200]} / "
                        f"prepared_file={image_file_path or '(없음)'}"
                    )
                else:
                    log_manager.info(
                        f"{excel_row_number}행 이미지URL 없음 / 컬럼={', '.join(str(column) for column in row.index)}"
                    )

                if schedule_enabled and not test_one_only:
                    row_schedule_at = self._get_row_schedule_time(row)
                    schedule_at = batch_schedule_at or row_schedule_at
                    if schedule_at is not None:
                        self._wait_until_schedule(
                            schedule_at=schedule_at,
                            target=target,
                            row_number=excel_row_number,
                            on_status=on_status,
                            log_manager=log_manager,
                        )
                        if self.stop_event.is_set():
                            on_status("예약 대기 중 사용자가 중지했습니다.")
                            log_manager.warning("예약 대기 중 사용자 요청으로 작업이 중지되었습니다.")
                            break

                if confirm_before_send and ask_confirmation is not None:
                    approved = ask_confirmation(excel_row_number, target, message)
                    if not approved:
                        result = {
                            "발송여부": "사용자건너뜀",
                            "발송시간": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "실패사유": "전송 전 확인창에서 취소됨",
                        }
                        stats.skipped += 1
                        self._apply_row_result(working, index, result, on_row_update)
                        on_status(f"{target} 전송이 사용자 취소로 건너뛰어졌습니다.")
                        log_manager.warning(f"{excel_row_number}행 사용자 취소: {target}")
                        save_result_excel(working, result_path)
                        on_progress(stats)
                        continue

                if effective_test_mode_enabled:
                    if test_mode_action == "preview":
                        on_status(f"[테스트 미리보기] {target} 대상 카카오톡 동작을 확인합니다.")
                        log_manager.info(f"{excel_row_number}행 테스트 시작: Ctrl+F 검색 방식으로 {target} 탐색")
                        self._preview_single_message(target, self._build_preview_message(image_url, message))
                    else:
                        on_status(f"[테스트 로그 전용] {target} 대상은 실제 동작 없이 로그만 남깁니다.")
                        time.sleep(0.5)
                    send_state = "테스트성공"
                else:
                    if test_one_only:
                        on_status(f"[테스트 1건 실제 전송] {target} 대화방을 찾아 메시지를 전송합니다.")
                        log_manager.info(
                            f"{excel_row_number}행 테스트 1건 실제 전송 시작: {target}, "
                            f"image_url={'yes' if image_url else 'no'}"
                        )
                    else:
                        on_status(f"{target} 대화방을 찾아 메시지를 전송합니다.")
                        log_manager.info(
                            f"{excel_row_number}행 실제 발송 시작: {target}, "
                            f"image_url={'yes' if image_url else 'no'}"
                        )
                    self._send_single_message(
                        target,
                        message,
                        image_url=image_url,
                        image_file_path=image_file_path,
                    )
                    send_state = "테스트실전송" if test_one_only else "성공"

                sent_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                result = {
                    "발송여부": send_state,
                    "발송시간": sent_at,
                    "실패사유": "",
                }
                stats.success += 1
                self._apply_row_result(working, index, result, on_row_update)
                on_status(f"{target} 처리 완료")
                log_manager.info(f"{excel_row_number}행 완료: {target}, 상태={send_state}")
            except Exception as error:
                sent_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                reason = str(error)
                result = {
                    "발송여부": "실패",
                    "발송시간": sent_at,
                    "실패사유": reason,
                }
                stats.failure += 1
                self._apply_row_result(working, index, result, on_row_update)
                on_status(f"{target or '(대화명 없음)'} 실패: {reason}")
                log_manager.error(f"{excel_row_number}행 실패: {target or '(대화명 없음)'} / {reason}")
                log_manager.log_exception(error, f"{excel_row_number}행 처리 중 오류")
                log_manager.log_failure_detail(
                    f"{excel_row_number}행 실패 상세",
                    f"대상={target or '(대화명 없음)'}\n이미지URL={image_url[:200]}\n이미지파일={image_file_path[:200]}\n메시지={message[:200]}\n사유={reason}",
                )

            on_progress(stats)
            save_result_excel(working, result_path)

            if test_one_only:
                on_status("테스트 1건 실행이 완료되어 종료합니다.")
                log_manager.info("테스트 1건 실행 후 작업 종료")
                break

            if index < len(working) - 1:
                delay = random.uniform(
                    float(config["timing"]["min_message_delay"]),
                    float(config["timing"]["max_message_delay"]),
                )
                on_status(f"다음 발송까지 {delay:.1f}초 대기합니다.")
                self._interruptible_sleep(delay)

        stats.current_target = "-"
        stats.current_row = 0
        on_progress(stats)
        save_result_excel(working, result_path)
        log_manager.info("작업 종료")
        return working, SendArtifacts(result_file_path=result_path, log_bundle=log_manager.bundle)

    def _send_single_message(
        self,
        target: str,
        message: str,
        image_url: str = "",
        image_file_path: str = "",
    ) -> None:
        hwnd_chat = self._open_chat_room(target)
        hwnd_richedit = self._find_chat_input_handle(hwnd_chat)
        image_path: Path | None = None
        if image_file_path:
            candidate = Path(image_file_path)
            if candidate.exists():
                image_path = candidate
            else:
                self._log_debug(f"미리 준비된 이미지 파일을 찾지 못했습니다: {candidate}")

        if image_url or image_path is not None:
            try:
                if image_path is None:
                    image_path = self.image_downloader.get_image_file(image_url)
                self._send_image_file_via_handle(hwnd_chat, hwnd_richedit, image_path)
                self._log_debug(f"이미지 파일 선전송 완료: target={target}, path={image_path}")
            except (ImageDownloadError, SenderError, OSError) as error:
                self._log_debug(f"이미지 파일 전송 실패, URL 텍스트로 대체: target={target}, error={error}")
                if image_url:
                    self._send_message_via_handle(hwnd_chat, hwnd_richedit, image_url)
                    self._log_debug(f"이미지 URL 선전송 완료: target={target}, length={len(image_url)}")
            time.sleep(1.0)
            hwnd_richedit = self._find_chat_input_handle(hwnd_chat)
        self._send_message_via_handle(hwnd_chat, hwnd_richedit, message)
        self._close_chat_room(hwnd_chat)

    @staticmethod
    def _get_first_text_value(row: pd.Series, columns: list[str]) -> str:
        row_values = {str(key): value for key, value in row.items()}
        for column in columns:
            value = str(row_values.get(column, "")).strip()
            if value:
                return value
        normalized_targets = {KakaoTalkSender._normalize_column_name(column) for column in columns}
        for column, raw_value in row_values.items():
            if KakaoTalkSender._normalize_column_name(column) in normalized_targets:
                value = str(raw_value).strip()
                if value:
                    return value
        return ""

    @staticmethod
    def _build_preview_message(image_url: str, message: str) -> str:
        if image_url:
            return f"{image_url}\n\n{message}"
        return message

    @staticmethod
    def _normalize_column_name(column: str) -> str:
        return "".join(char.lower() for char in str(column) if char.isalnum())

    @staticmethod
    def _find_image_url_by_header(row: pd.Series) -> str:
        for column, raw_value in row.items():
            value = str(raw_value).strip()
            if not value.lower().startswith(("http://", "https://")):
                continue
            normalized = KakaoTalkSender._normalize_column_name(str(column))
            is_image_column = (
                ("이미지" in normalized or "image" in normalized or "img" in normalized)
                and ("url" in normalized or "링크" in normalized or "link" in normalized)
            )
            if is_image_column:
                return value
        return ""

    def _preview_single_message(self, target: str, message: str) -> None:
        hwnd_chat = self._open_chat_room(target)
        hwnd_richedit = self._find_chat_input_handle(hwnd_chat)
        self._focus_chat_input_handle(hwnd_chat, hwnd_richedit)
        self._set_text(hwnd_input := hwnd_richedit, "")
        time.sleep(0.1)
        self._set_text(hwnd_input, message)
        pyperclip.copy(message)
        self._log_debug(
            f"테스트 미리보기 준비 완료: hwnd_chat={hwnd_chat}, hwnd_richedit={hwnd_richedit}, "
            f"message_length={len(message)}"
        )
        time.sleep(0.3)

    def _focus_kakaotalk_window(self) -> UIAWrapper:
        keyword_text = str(self.config_manager.config["window_title_keyword"]).strip()
        keywords = [item.strip() for item in keyword_text.split(",") if item.strip()]
        defaults = ["KakaoTalk", "카카오톡"]
        for default in defaults:
            if default not in keywords:
                keywords.append(default)
        retry_count = int(self.config_manager.config["window_retry_count"])
        retry_delay = float(self.config_manager.config["timing"]["window_retry_delay"])
        excluded_titles = {
            "카카오톡 개인 맞춤 메시지 발송기",
            "개인 맞춤 카카오톡 발송 도우미",
            "본그릿톡",
        }
        excluded_title_parts = [
            "codex",
            "chatgpt",
            "openai",
        ]

        for attempt in range(1, retry_count + 1):
            candidates = self._find_kakao_windows(
                keywords,
                excluded_titles,
                excluded_title_parts,
            )
            if candidates:
                window = candidates[0]
                try:
                    if window.is_minimized():
                        window.restore()
                        time.sleep(0.3)
                except Exception:
                    pass

                try:
                    window.set_focus()
                except Exception:
                    pass
                time.sleep(float(self.config_manager.config["timing"]["after_focus_delay"]))
                return window

            if attempt < retry_count:
                time.sleep(retry_delay)

        raise SenderError(
            f"창 제목에 '{', '.join(keywords)}' 중 하나가 포함된 카카오톡 창을 찾지 못했습니다."
        )

    def _open_chat_room(self, target: str) -> int:
        timing = self.config_manager.config["timing"]
        hwnd_main = self._find_hwnd_eva()
        if hwnd_main == 0:
            raise SenderError("카카오톡 메인창 핸들을 찾지 못했습니다.")

        self._focus_hwnd(hwnd_main, "카카오톡 메인창 핸들 포커스")
        hwnd_online = self._find_child_window_by_name(hwnd_main, "OnlineMainView")
        if hwnd_online == 0:
            raise SenderError("OnlineMainView 컨트롤을 찾지 못했습니다.")

        hwnd_listview = self._find_child_window_by_name(hwnd_online, "ContactListView")
        if hwnd_listview == 0:
            raise SenderError("ContactListView 컨트롤을 찾지 못했습니다.")

        hwnd_edit = self._find_child_by_class(hwnd_listview, "Edit")
        if hwnd_edit == 0:
            raise SenderError("친구 검색 Edit 컨트롤을 찾지 못했습니다.")

        self._log_debug(
            f"채팅 열기 핸들: hwnd_main={hwnd_main}, hwnd_online={hwnd_online}, "
            f"hwnd_listview={hwnd_listview}, hwnd_edit={hwnd_edit}"
        )

        self._set_text(hwnd_edit, target)
        self._log_debug(f"친구 검색 텍스트 입력 완료: target={target}")
        time.sleep(float(timing["after_focus_delay"]))
        self._post_enter(hwnd_edit)
        self._log_debug("친구 검색 Enter 전송 완료")
        time.sleep(float(timing["after_chat_open_delay"]))
        self._set_text(hwnd_edit, "")

        hwnd_chat = self._wait_for_chat_window(target, timeout_seconds=5.0)
        self._log_debug(f"대상 채팅창 탐색 결과: hwnd_chat={hwnd_chat}")
        self._find_chat_input_handle(hwnd_chat)
        return hwnd_chat

    def _wait_if_paused(self) -> None:
        while not self.pause_event.is_set():
            if self.stop_event.is_set():
                return
            time.sleep(0.2)

    def _interruptible_sleep(self, seconds: float) -> None:
        end_time = time.time() + seconds
        while time.time() < end_time:
            self._wait_if_paused()
            if self.stop_event.is_set():
                return
            time.sleep(0.2)

    def _get_row_schedule_time(self, row: pd.Series) -> datetime | None:
        for column in ["예약시간", "발송예약시간", "발송시간"]:
            value = str(row.get(column, "")).strip()
            if not value:
                continue
            return self._parse_schedule_time(value)
        return None

    def _parse_schedule_time(self, value: str) -> datetime | None:
        text = str(value or "").strip()
        if not text:
            return None

        if text.lower() in {"nan", "nat", "none"}:
            return None

        for fmt in ["%H:%M", "%H:%M:%S"]:
            try:
                parsed_time = datetime.strptime(text, fmt).time()
                today = datetime.now().date()
                scheduled = datetime.combine(today, parsed_time)
                if scheduled < datetime.now():
                    scheduled = datetime.combine(today + timedelta(days=1), parsed_time)
                return scheduled
            except ValueError:
                continue

        try:
            timestamp = pd.to_datetime(text, errors="raise")
            if pd.isna(timestamp):
                return None
            parsed = timestamp.to_pydatetime()
            return parsed.replace(tzinfo=None)
        except Exception:
            pass

        raise SenderError(
            "예약시간 형식을 읽지 못했습니다. 예: 2026-04-27 15:30 또는 15:30"
        )

    def _wait_until_schedule(
        self,
        schedule_at: datetime,
        target: str,
        row_number: int,
        on_status: Callable[[str], None],
        log_manager: LogManager,
    ) -> None:
        now = datetime.now()
        if schedule_at <= now:
            log_manager.info(
                f"{row_number}행 예약시간이 이미 지나 즉시 발송: target={target}, schedule_at={schedule_at:%Y-%m-%d %H:%M:%S}"
            )
            return

        log_manager.info(
            f"{row_number}행 예약 대기 시작: target={target}, schedule_at={schedule_at:%Y-%m-%d %H:%M:%S}"
        )

        while datetime.now() < schedule_at:
            self._wait_if_paused()
            if self.stop_event.is_set():
                return

            remaining = int((schedule_at - datetime.now()).total_seconds())
            if remaining <= 0:
                break

            minutes, seconds = divmod(remaining, 60)
            if minutes >= 60:
                hours, minutes = divmod(minutes, 60)
                remaining_text = f"{hours}시간 {minutes}분"
            elif minutes > 0:
                remaining_text = f"{minutes}분 {seconds}초"
            else:
                remaining_text = f"{seconds}초"

            on_status(
                f"{row_number}행 {target} 예약 대기 중: {schedule_at:%Y-%m-%d %H:%M}까지 {remaining_text}"
            )
            time.sleep(min(1.0, max(0.2, remaining)))

    def _apply_row_result(
        self,
        dataframe: pd.DataFrame,
        index: int,
        result: dict[str, str],
        on_row_update: Callable[[int, dict[str, str]], None],
    ) -> None:
        for key, value in result.items():
            dataframe.at[index, key] = value
        on_row_update(index, result)

    def _find_kakao_windows(
        self,
        keywords: list[str],
        excluded_titles: set[str],
        excluded_title_parts: list[str],
    ) -> list[UIAWrapper]:
        windows: list[UIAWrapper] = []
        desktop = Desktop(backend="uia")

        for window in desktop.windows():
            title = (window.window_text() or "").strip()
            if not title:
                continue
            if title in excluded_titles:
                continue
            lowered = title.lower()
            if any(part in lowered for part in excluded_title_parts):
                continue
            if not any(keyword.lower() in lowered for keyword in keywords):
                continue
            windows.append(window)

        def _window_rank(item: UIAWrapper) -> tuple[int, int]:
            title = item.window_text()
            lowered_title = title.lower()
            exact = 2
            for keyword in keywords:
                lowered_keyword = keyword.lower()
                if lowered_title == lowered_keyword:
                    exact = 0
                    break
                if lowered_title.startswith(lowered_keyword):
                    exact = min(exact, 1)
            return (exact, len(title))

        windows.sort(key=_window_rank)
        return windows

    def _find_message_edit(self, window: UIAWrapper) -> UIAWrapper:
        edits = self._find_visible_edits(window)
        if not edits:
            raise SenderError("카카오톡 메시지 입력창을 찾지 못했습니다.")

        candidates: list[UIAWrapper] = []
        try:
            window_rect = window.rectangle()
        except Exception:
            window_rect = None

        for control in edits:
            try:
                rect = control.rectangle()
                width = rect.width()
                height = rect.height()

                # 친구 추가 팝업의 작은 입력칸이 아니라, 채팅창 하단의 넓은 입력칸만 우선 선택
                if width < 180:
                    continue
                if height < 20:
                    continue
                if window_rect is not None and rect.top < (window_rect.top + window_rect.height() * 0.55):
                    continue
                candidates.append(control)
            except Exception:
                continue

        if candidates:
            candidates.sort(key=lambda item: item.rectangle().top)
            return candidates[-1]

        raise SenderError("카카오톡 메시지 입력창을 찾지 못했습니다.")

    def _find_search_edit(self, window: UIAWrapper) -> UIAWrapper:
        edits = self._find_visible_edits(window)
        if not edits:
            raise SenderError("카카오톡 검색 입력창을 찾지 못했습니다.")

        candidates: list[tuple[tuple[int, int, int], UIAWrapper]] = []
        debug_rows: list[str] = []

        try:
            window_rect = window.rectangle()
        except Exception:
            window_rect = None

        for control in edits:
            try:
                rect = control.rectangle()
                width = rect.width()
                height = rect.height()
                title = (control.window_text() or "").strip()

                debug_rows.append(
                    f"title={title!r}, left={rect.left}, top={rect.top}, width={width}, height={height}"
                )

                if width < 140:
                    continue
                if height < 18:
                    continue

                if window_rect is not None:
                    if rect.top > window_rect.top + int(window_rect.height() * 0.45):
                        continue

                # 상단에 있고, 왼쪽에 가까운 입력창을 검색창으로 우선 판단합니다.
                score = (rect.top, rect.left, -width)
                candidates.append((score, control))
            except Exception:
                continue

        if debug_rows:
            self._log_debug("검색 입력창 후보: " + " | ".join(debug_rows[:20]))

        if candidates:
            candidates.sort(key=lambda item: item[0])
            return candidates[0][1]

        raise SenderError("카카오톡 검색 입력창을 찾지 못했습니다.")

    def _find_main_search_trigger(self, window: UIAWrapper) -> UIAWrapper | None:
        candidates: list[tuple[tuple[int, int, int], UIAWrapper]] = []
        debug_rows: list[str] = []

        try:
            window_rect = window.rectangle()
        except Exception:
            window_rect = None

        try:
            descendants = window.descendants()
        except Exception:
            descendants = []

        for control in descendants:
            try:
                if not control.is_visible():
                    continue
                title = (control.window_text() or "").strip()
                rect = control.rectangle()
                control_type = getattr(control.element_info, "control_type", "")

                if window_rect is not None:
                    if rect.top > window_rect.top + int(window_rect.height() * 0.35):
                        continue
                    if rect.left > window_rect.left + int(window_rect.width() * 0.45):
                        continue

                if not title:
                    continue
                if "검색" not in title and "search" not in title.lower():
                    continue

                debug_rows.append(
                    f"title={title!r}, type={control_type}, left={rect.left}, top={rect.top}, right={rect.right}, bottom={rect.bottom}"
                )
                score = (rect.top, rect.left, 0 if control_type in {"Button", "Edit", "Pane"} else 1)
                candidates.append((score, control))
            except Exception:
                continue

        if debug_rows:
            self._log_debug("메인 검색 트리거 후보: " + " | ".join(debug_rows[:20]))

        if not candidates:
            return None

        candidates.sort(key=lambda item: item[0])
        return candidates[0][1]

    def _find_search_edit_near_top_left(self, window: UIAWrapper) -> UIAWrapper | None:
        edits = self._find_visible_edits(window)
        if not edits:
            return None

        try:
            window_rect = window.rectangle()
        except Exception:
            window_rect = None

        candidates: list[tuple[tuple[int, int, int], UIAWrapper]] = []
        debug_rows: list[str] = []

        for control in edits:
            try:
                rect = control.rectangle()
                width = rect.width()
                height = rect.height()
                if width < 120 or height < 18:
                    continue

                if window_rect is not None:
                    if rect.top > window_rect.top + int(window_rect.height() * 0.35):
                        continue
                    if rect.left > window_rect.left + int(window_rect.width() * 0.45):
                        continue

                debug_rows.append(
                    f"left={rect.left}, top={rect.top}, width={width}, height={height}"
                )
                candidates.append(((rect.top, rect.left, -width), control))
            except Exception:
                continue

        if debug_rows:
            self._log_debug("좌상단 검색 입력창 후보: " + " | ".join(debug_rows[:20]))

        if not candidates:
            return None

        candidates.sort(key=lambda item: item[0])
        return candidates[0][1]

    def _find_visible_edits(self, window: UIAWrapper) -> list[UIAWrapper]:
        edits: list[UIAWrapper] = []
        try:
            descendants = window.descendants(control_type="Edit")
        except ElementNotFoundError:
            descendants = []

        for control in descendants:
            try:
                if not control.is_visible():
                    continue
                if not control.is_enabled():
                    continue
                edits.append(control)
            except Exception:
                continue

        edits.sort(
            key=lambda item: (
                item.rectangle().top,
                item.rectangle().left,
            )
        )
        return edits

    def _find_controls_by_text(self, window: UIAWrapper, text: str) -> list[UIAWrapper]:
        candidates: list[UIAWrapper] = []
        try:
            descendants = window.descendants()
        except Exception:
            return candidates

        for control in descendants:
            try:
                title = (control.window_text() or "").strip()
                if not title:
                    continue
                if text.strip().lower() not in title.lower():
                    continue
                if not control.is_visible():
                    continue
                candidates.append(control)
            except Exception:
                continue

        candidates.sort(
            key=lambda item: (
                item.rectangle().top,
                item.rectangle().left,
            )
        )
        return candidates

    def _focus_friends_tab(self, window: UIAWrapper) -> None:
        candidates = self._find_controls_by_text(window, "친구")
        ranked: list[tuple[tuple[int, int, int], UIAWrapper]] = []
        debug_rows: list[str] = []

        try:
            window_rect = window.rectangle()
        except Exception:
            window_rect = None

        for control in candidates:
            try:
                title = (control.window_text() or "").strip()
                rect = control.rectangle()
                control_type = getattr(control.element_info, "control_type", "")
                debug_rows.append(
                    f"title={title}, type={control_type}, left={rect.left}, top={rect.top}, right={rect.right}, bottom={rect.bottom}"
                )

                if window_rect is not None:
                    if rect.top > window_rect.top + 260:
                        continue
                    if rect.left > window_rect.left + 220:
                        continue

                type_priority = 1
                if control_type in {"Button", "TabItem", "ListItem", "TreeItem"}:
                    type_priority = 0

                ranked.append(((type_priority, rect.left, rect.top), control))
            except Exception:
                continue

        if ranked:
            ranked.sort(key=lambda item: item[0])
            selected = ranked[0][1]
            selected.click_input()
            self._log_debug(f"친구 탭 선택 성공: {self._describe_control(selected)}")
            return

        if debug_rows:
            self._log_debug("친구 탭 후보: " + " | ".join(debug_rows[:20]))
        else:
            self._log_debug("친구 탭 후보를 찾지 못했습니다.")

    def _focus_search_input(self, window: UIAWrapper) -> UIAWrapper:
        timing = self.config_manager.config["timing"]
        self._set_window_focus(window, "검색 입력창 탐색 전 포커스 재확인")

        direct_edit = self._find_search_edit_near_top_left(window)
        if direct_edit is not None:
            try:
                direct_edit.click_input()
                time.sleep(0.1)
                direct_edit.set_focus()
                self._log_debug("직접 검색 입력창 포커스 성공")
                return direct_edit
            except Exception:
                pass

        trigger = self._find_main_search_trigger(window)
        if trigger is not None:
            try:
                trigger.click_input()
                time.sleep(float(timing["after_focus_delay"]))
                direct_edit = self._find_search_edit_near_top_left(window)
                if direct_edit is not None:
                    direct_edit.click_input()
                    time.sleep(0.1)
                    direct_edit.set_focus()
                    self._log_debug("메인 검색 트리거 클릭 후 검색 입력창 포커스 성공")
                    return direct_edit
            except Exception as error:
                self._log_debug(f"메인 검색 트리거 클릭 실패: {error}")

        self._set_window_focus(window, "검색 단축키 전송 전 포커스 재확인")
        send_keys("^f")
        self._log_debug("검색 단축키 전송: Ctrl+F")
        time.sleep(float(timing["after_focus_delay"]))

        search_edit = self._find_search_edit(window)
        try:
            search_edit.click_input()
            time.sleep(0.1)
            search_edit.set_focus()
        except Exception as error:
            raise SenderError("카카오톡 검색 입력창에 포커스를 주지 못했습니다.") from error
        return search_edit

    def _try_open_chat_from_search_results(
        self,
        window: UIAWrapper,
        search_edit: UIAWrapper,
        target: str,
    ) -> bool:
        candidates = self._find_search_result_candidates(window, search_edit, target)
        if not candidates:
            self._log_debug(f"검색 결과에서 대상 후보를 찾지 못함: {target}")
            return False

        for control in candidates:
            try:
                control.click_input(double=True)
                time.sleep(0.3)
                self._log_debug(f"검색 결과 더블클릭 성공: {self._describe_control(control)}")
                return True
            except Exception as error:
                self._log_debug(
                    f"검색 결과 더블클릭 실패: {self._describe_control(control)} / error={error}"
                )

        return False

    def _find_search_result_candidates(
        self,
        window: UIAWrapper,
        search_edit: UIAWrapper,
        target: str,
    ) -> list[UIAWrapper]:
        matches: list[tuple[tuple[int, int, int], UIAWrapper]] = []
        debug_rows: list[str] = []
        lowered_target = target.strip().lower()

        try:
            search_rect = search_edit.rectangle()
        except Exception:
            search_rect = None

        try:
            descendants = window.descendants()
        except Exception:
            descendants = []

        for control in descendants:
            try:
                title = (control.window_text() or "").strip()
                if not title:
                    continue
                if title.strip().lower() != lowered_target:
                    continue
                if not control.is_visible():
                    continue

                rect = control.rectangle()
                control_type = getattr(control.element_info, "control_type", "")
                debug_rows.append(
                    f"title={title!r}, type={control_type}, left={rect.left}, top={rect.top}, right={rect.right}, bottom={rect.bottom}"
                )

                if search_rect is not None and rect.top <= search_rect.bottom:
                    continue

                parent = control
                for _ in range(3):
                    try:
                        maybe_parent = parent.parent()
                    except Exception:
                        break
                    if maybe_parent is None:
                        break
                    parent_title = (maybe_parent.window_text() or "").strip()
                    parent_type = getattr(maybe_parent.element_info, "control_type", "")
                    parent_rect = maybe_parent.rectangle()
                    if (
                        parent_type in {"ListItem", "DataItem", "TreeItem", "Button"}
                        and parent_rect.height() >= rect.height()
                    ):
                        parent = maybe_parent
                        if parent_title and parent_title.strip().lower() == lowered_target:
                            break

                parent_rect = parent.rectangle()
                score = (parent_rect.top, parent_rect.left, -parent_rect.width())
                matches.append((score, parent))
            except Exception:
                continue

        if debug_rows:
            self._log_debug("검색 결과 후보: " + " | ".join(debug_rows[:20]))

        matches.sort(key=lambda item: item[0])

        unique: list[UIAWrapper] = []
        seen: set[tuple[int, int, int, int]] = set()
        for _, control in matches:
            try:
                rect = control.rectangle()
                key = (rect.left, rect.top, rect.right, rect.bottom)
            except Exception:
                key = (id(control), 0, 0, 0)
            if key in seen:
                continue
            seen.add(key)
            unique.append(control)

        return unique

    def _focus_message_input(self, window: UIAWrapper) -> None:
        try:
            input_edit = self._find_message_edit(window)
            input_edit.click_input()
            time.sleep(0.1)
            input_edit.set_focus()
            return
        except Exception:
            pass

        # 채팅방에서는 일반적으로 마지막 포커스를 메시지 입력창으로 둘 수 있도록 Tab 기반 fallback 사용
        try:
            window.set_focus()
            send_keys("{TAB}")
            time.sleep(0.1)
            send_keys("+{TAB}")
            time.sleep(0.1)
            send_keys("{TAB}")
            return
        except Exception as error:
            raise SenderError("카카오톡 메시지 입력창을 찾지 못했습니다.") from error

    def _verify_chat_room_opened(self, target: str, window: UIAWrapper | None = None) -> None:
        active_window = window or self._focus_kakaotalk_window()
        self._raise_if_friend_add_open(target, active_window)

        try:
            self._find_message_edit(active_window)
        except Exception as error:
            raise SenderError(f"{target} 채팅방을 열지 못했습니다.") from error

    def _close_chat_room(self, hwnd_chat: int) -> None:
        try:
            self._focus_hwnd(hwnd_chat, "채팅창 닫기 전 포커스")
            self._post_escape(hwnd_chat)
            self._log_debug(f"채팅창 닫기 전송: hwnd_chat={hwnd_chat}, key=ESC")
            time.sleep(0.3)
            if user32.IsWindow(hwnd_chat):
                user32.PostMessageW(hwnd_chat, WM_CLOSE, 0, 0)
                self._log_debug(f"채팅창 닫기 전송: hwnd_chat={hwnd_chat}, message=WM_CLOSE")
                time.sleep(0.2)
        except Exception:
            return

    def _raise_if_friend_add_open(self, target: str, window: UIAWrapper | None = None) -> None:
        desktop = Desktop(backend="uia")
        for popup in desktop.windows():
            try:
                title = (popup.window_text() or "").strip()
            except Exception:
                continue

            found_friend_add = "친구 추가" in title

            if not found_friend_add:
                try:
                    texts = []
                    for descendant in popup.descendants():
                        text = (descendant.window_text() or "").strip()
                        if text:
                            texts.append(text)
                    combined = " ".join(texts[:200])
                    if "친구 추가" in combined or "연락처로 추가" in combined or "ID로 추가" in combined:
                        found_friend_add = True
                except Exception:
                    found_friend_add = False

            if not found_friend_add:
                continue

            try:
                popup.set_focus()
                send_keys("{ESC}")
                time.sleep(0.2)
            except Exception:
                pass

            raise SenderError(f"{target} 검색 시 친구 추가 창이 열렸습니다.")

        # 카카오톡 내부 오버레이 형태로 뜨는 경우도 같이 검사합니다.
        if window is not None:
            try:
                texts = []
                for descendant in window.descendants():
                    text = (descendant.window_text() or "").strip()
                    if text:
                        texts.append(text)
                combined = " ".join(texts[:300])
                if (
                    "친구 추가" in combined
                    or "연락처로 추가" in combined
                    or "ID로 추가" in combined
                ):
                    raise SenderError(f"{target} 검색 시 친구 추가 창이 열렸습니다.")
            except SenderError:
                raise
            except Exception:
                pass

    def _is_chat_room_open(self, window: UIAWrapper, target: str) -> bool:
        try:
            self._raise_if_friend_add_open(target, window)
        except SenderError:
            raise

        try:
            self._find_message_edit(window)
            return True
        except Exception:
            return False

    def _log_debug(self, message: str) -> None:
        if self.log_manager is not None:
            self.log_manager.info(message)

    def _set_window_focus(self, window: UIAWrapper, context: str) -> None:
        try:
            window.set_focus()
            self._log_debug(f"{context}: title={window.window_text()!r}")
        except Exception as error:
            self._log_debug(f"{context} 실패: {error}")

    def _describe_control(self, control: UIAWrapper) -> str:
        try:
            title = (control.window_text() or "").strip()
        except Exception:
            title = ""

        try:
            rect = control.rectangle()
            rect_text = (
                f"left={rect.left}, top={rect.top}, right={rect.right}, bottom={rect.bottom}"
            )
        except Exception:
            rect_text = "rect=unknown"

        control_type = ""
        try:
            control_type = getattr(control.element_info, "control_type", "")
        except Exception:
            control_type = ""

        return f"title={title!r}, type={control_type}, {rect_text}"

    def _focus_hwnd(self, hwnd: int, context: str) -> None:
        try:
            if user32.IsWindow(hwnd):
                user32.ShowWindow(hwnd, SW_RESTORE)
                user32.SetForegroundWindow(hwnd)
                user32.SetActiveWindow(hwnd)
                self._log_debug(f"{context}: hwnd={hwnd}, title={self._get_window_text(hwnd)!r}")
        except Exception as error:
            self._log_debug(f"{context} 실패: hwnd={hwnd}, error={error}")

    def _get_window_text(self, hwnd: int) -> str:
        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return ""
        buffer = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buffer, length + 1)
        return buffer.value

    def _get_class_name(self, hwnd: int) -> str:
        buffer = ctypes.create_unicode_buffer(256)
        length = user32.GetClassNameW(hwnd, buffer, 256)
        if length <= 0:
            return ""
        return buffer.value

    def _find_hwnd_eva(self) -> int:
        matches: list[int] = []

        @EnumWindowsProc
        def _enum_proc(hwnd: int, lparam: int) -> bool:
            try:
                if not user32.IsWindowVisible(hwnd):
                    return True
                class_name = self._get_class_name(hwnd)
                title = self._get_window_text(hwnd)
                if "EVA_Window_Dblclk" in class_name and (
                    "카카오톡" in title or "KakaoTalk" in title
                ):
                    matches.append(hwnd)
            except Exception:
                pass
            return True

        user32.EnumWindows(_enum_proc, 0)
        if matches:
            self._log_debug(
                "EVA 메인창 후보: "
                + " | ".join(
                    f"hwnd={hwnd}, class={self._get_class_name(hwnd)!r}, title={self._get_window_text(hwnd)!r}"
                    for hwnd in matches[:10]
                )
            )
            return matches[0]
        return 0

    def _find_child_window_by_name(self, hwnd_parent: int, name_part: str) -> int:
        hwnd_child = 0
        debug_rows: list[str] = []

        while True:
            hwnd_child = user32.FindWindowExW(hwnd_parent, hwnd_child, None, None)
            if hwnd_child == 0:
                break

            title = self._get_window_text(hwnd_child)
            class_name = self._get_class_name(hwnd_child)
            if title or class_name:
                debug_rows.append(
                    f"hwnd={hwnd_child}, title={title!r}, class={class_name!r}"
                )

            if name_part.lower() in title.lower() or name_part.lower() in class_name.lower():
                self._log_debug(
                    f"자식창 이름 매칭 성공: parent={hwnd_parent}, name_part={name_part!r}, hwnd={hwnd_child}, class={class_name!r}"
                )
                return hwnd_child

        if debug_rows:
            self._log_debug(
                f"자식창 이름 후보(parent={hwnd_parent}, name_part={name_part!r}): "
                + " | ".join(debug_rows[:20])
            )
        return 0

    def _find_child_by_class(self, hwnd_parent: int, class_name: str) -> int:
        hwnd_child = user32.FindWindowExW(hwnd_parent, 0, class_name, None)
        self._log_debug(
            f"자식창 클래스 검색: parent={hwnd_parent}, class_name={class_name!r}, hwnd={hwnd_child}"
        )
        return hwnd_child

    def _set_text(self, hwnd: int, text: str) -> None:
        user32.SendMessageW(hwnd, WM_SETTEXT, 0, ctypes.c_wchar_p(text))

    def _post_enter(self, hwnd: int) -> None:
        user32.PostMessageW(hwnd, WM_KEYDOWN, VK_RETURN, 0)

    def _post_escape(self, hwnd: int) -> None:
        user32.PostMessageW(hwnd, WM_KEYDOWN, VK_ESCAPE, 0)

    def _wait_for_chat_window(self, target: str, timeout_seconds: float) -> int:
        end_time = time.time() + timeout_seconds
        partial_match = 0

        while time.time() < end_time:
            matches = self._find_windows_by_title(target)
            if matches:
                for hwnd in matches:
                    title = self._get_window_text(hwnd).strip()
                    if title == target:
                        return hwnd
                    if partial_match == 0:
                        partial_match = hwnd
            time.sleep(0.1)

        if partial_match:
            return partial_match
        raise SenderError(f"{target} 채팅창을 열지 못했습니다.")

    def _find_windows_by_title(self, target: str) -> list[int]:
        matches: list[int] = []
        lowered_target = target.lower()

        @EnumWindowsProc
        def _enum_proc(hwnd: int, lparam: int) -> bool:
            try:
                if not user32.IsWindowVisible(hwnd):
                    return True
                title = self._get_window_text(hwnd).strip()
                if not title:
                    return True
                if title == target or lowered_target in title.lower():
                    matches.append(hwnd)
            except Exception:
                pass
            return True

        user32.EnumWindows(_enum_proc, 0)
        return matches

    def _find_chat_input_handle(self, hwnd_chat: int) -> int:
        end_time = time.time() + 5.0

        while time.time() < end_time:
            hwnd_richedit = user32.FindWindowExW(hwnd_chat, 0, "RichEdit50W", None)
            if hwnd_richedit:
                self._log_debug(
                    f"채팅 입력창 검색 성공: hwnd_chat={hwnd_chat}, hwnd_richedit={hwnd_richedit}"
                )
                return hwnd_richedit

            hwnd_edit = user32.FindWindowExW(hwnd_chat, 0, "Edit", None)
            if hwnd_edit:
                self._log_debug(
                    f"채팅 입력창 대체 Edit 검색 성공: hwnd_chat={hwnd_chat}, hwnd_edit={hwnd_edit}"
                )
                return hwnd_edit

            time.sleep(0.1)

        raise SenderError("카카오톡 메시지 입력창을 찾지 못했습니다.")

    def _focus_chat_input_handle(self, hwnd_chat: int, hwnd_input: int) -> None:
        self._focus_hwnd(hwnd_chat, "채팅창 포커스")
        time.sleep(0.1)
        user32.SetFocus(hwnd_input)
        self._log_debug(f"채팅 입력창 포커스 완료: hwnd_chat={hwnd_chat}, hwnd_input={hwnd_input}")

    def _send_message_via_handle(self, hwnd_chat: int, hwnd_input: int, message: str) -> None:
        self._focus_chat_input_handle(hwnd_chat, hwnd_input)
        self._set_text(hwnd_input, "")
        time.sleep(0.1)

        # Excel VBA 매크로와 동일하게 입력창을 "실제 입력 가능한 상태"로 한번 흔들어 줍니다.
        user32.keybd_event(VK_SHIFT, 0, 0, 0)
        user32.keybd_event(VK_RETURN, 0, 0, 0)
        time.sleep(0.05)
        user32.keybd_event(VK_SHIFT, 0, 0x0002, 0)
        user32.keybd_event(VK_RETURN, 0, 0x0002, 0)
        time.sleep(0.05)
        user32.keybd_event(VK_BACK, 0, 0, 0)
        time.sleep(0.05)
        user32.keybd_event(VK_BACK, 0, 0x0002, 0)
        time.sleep(0.05)

        self._set_text(hwnd_input, "")
        time.sleep(0.05)
        self._set_text(hwnd_input, message)
        time.sleep(0.1)
        pyperclip.copy("")
        user32.SendMessageW(hwnd_input, WM_PASTE, 0, 0)
        self._log_debug(
            f"채팅 입력창 텍스트 입력 완료: hwnd_chat={hwnd_chat}, hwnd_input={hwnd_input}, length={len(message)}"
        )
        time.sleep(0.2)

        if bool(self.config_manager.config["send_with_enter"]):
            self._post_enter(hwnd_chat)
            self._log_debug(f"메시지 전송 Enter 완료: hwnd_chat={hwnd_chat}")
            time.sleep(0.2)

    def _send_image_file_via_handle(self, hwnd_chat: int, hwnd_input: int, image_path: Path) -> None:
        if not image_path.exists():
            raise SenderError(f"이미지 파일을 찾을 수 없습니다: {image_path}")

        self._focus_chat_input_handle(hwnd_chat, hwnd_input)
        try:
            self._set_image_clipboard(image_path)
            clipboard_mode = "image"
        except Exception as image_error:
            self._log_debug(f"이미지 클립보드 설정 실패, 파일 클립보드로 대체: {image_error}")
            self._set_file_clipboard([image_path])
            clipboard_mode = "file"

        time.sleep(0.2)
        self._paste_clipboard_into_chat(hwnd_chat, hwnd_input)
        self._log_debug(
            f"이미지 붙여넣기 시도 완료: hwnd_chat={hwnd_chat}, path={image_path}, mode={clipboard_mode}"
        )
        time.sleep(1.5)

        if bool(self.config_manager.config["send_with_enter"]):
            try:
                send_keys("{ENTER}")
            except Exception:
                self._post_enter(hwnd_chat)
            self._log_debug(f"이미지 파일 전송 Enter 시도 완료: hwnd_chat={hwnd_chat}")
            time.sleep(1.0)

    def _paste_clipboard_into_chat(self, hwnd_chat: int, hwnd_input: int) -> None:
        user32.SetForegroundWindow(hwnd_chat)
        user32.SetFocus(hwnd_input)
        time.sleep(0.2)

        try:
            send_keys("^v")
        except Exception:
            user32.keybd_event(VK_CONTROL, 0, 0, 0)
            user32.keybd_event(ord("V"), 0, 0, 0)
            time.sleep(0.05)
            user32.keybd_event(ord("V"), 0, 0x0002, 0)
            user32.keybd_event(VK_CONTROL, 0, 0x0002, 0)

    def _set_file_clipboard(self, paths: list[Path]) -> None:
        file_list = [str(path.resolve()) for path in paths]
        payload = ("\0".join(file_list) + "\0\0").encode("utf-16le")
        total_size = DROPFILES_P_WIDE_OFFSET + len(payload)

        handle = kernel32.GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, total_size)
        if not handle:
            raise SenderError("파일 클립보드 메모리 할당에 실패했습니다.")

        locked = kernel32.GlobalLock(handle)
        if not locked:
            kernel32.GlobalFree(handle)
            raise SenderError("파일 클립보드 메모리 잠금에 실패했습니다.")

        try:
            ctypes.memset(locked, 0, total_size)
            ctypes.c_uint32.from_address(locked).value = DROPFILES_P_WIDE_OFFSET
            ctypes.c_int32.from_address(locked + 16).value = 1
            ctypes.memmove(locked + DROPFILES_P_WIDE_OFFSET, payload, len(payload))
        finally:
            kernel32.GlobalUnlock(handle)

        if not user32.OpenClipboard(None):
            kernel32.GlobalFree(handle)
            raise SenderError("Windows 클립보드를 열지 못했습니다.")

        try:
            user32.EmptyClipboard()
            if not user32.SetClipboardData(CF_HDROP, handle):
                kernel32.GlobalFree(handle)
                raise SenderError("파일 클립보드 설정에 실패했습니다.")
            handle = None
        finally:
            user32.CloseClipboard()

    def _set_image_clipboard(self, image_path: Path) -> None:
        with Image.open(image_path) as image:
            rgb_image = image.convert("RGB")
            buffer = io.BytesIO()
            rgb_image.save(buffer, "BMP")
            # CF_DIB expects a BMP payload without the 14-byte BITMAPFILEHEADER.
            dib_data = buffer.getvalue()[14:]

        handle = kernel32.GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, len(dib_data))
        if not handle:
            raise SenderError("이미지 클립보드 메모리 할당에 실패했습니다.")

        locked = kernel32.GlobalLock(handle)
        if not locked:
            kernel32.GlobalFree(handle)
            raise SenderError("이미지 클립보드 메모리 잠금에 실패했습니다.")

        try:
            ctypes.memmove(locked, dib_data, len(dib_data))
        finally:
            kernel32.GlobalUnlock(handle)

        if not user32.OpenClipboard(None):
            kernel32.GlobalFree(handle)
            raise SenderError("Windows 클립보드를 열지 못했습니다.")

        try:
            user32.EmptyClipboard()
            if not user32.SetClipboardData(CF_DIB, handle):
                kernel32.GlobalFree(handle)
                raise SenderError("이미지 클립보드 설정에 실패했습니다.")
            handle = None
        finally:
            user32.CloseClipboard()
