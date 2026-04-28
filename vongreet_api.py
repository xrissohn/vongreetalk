from __future__ import annotations

import json
import os
import platform
import socket
import subprocess
import uuid
from pathlib import Path
from typing import Any

import requests

from app_version import APP_VERSION

LICENSE_API_URL = "https://dwvvyvziekwjxsvxfqid.supabase.co/functions/v1/validate-license"
APPDATA_DIR = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
MACHINE_ID_CACHE = APPDATA_DIR / "BongritTalk" / "machine_id.dat"


def get_machine_id() -> str:
    """Return a stable machine ID and cache it so the same PC keeps the same value."""
    cached = _read_cached_machine_id()
    if cached:
        return cached

    machine_id = _get_windows_uuid() or str(uuid.UUID(int=uuid.getnode()))
    machine_id = machine_id.strip().replace(" ", "").replace("\r", "").replace("\n", "")
    _write_cached_machine_id(machine_id)
    return machine_id


def validate_license(key: str) -> dict[str, Any]:
    """Validate a Vongreet license key against the server."""
    key = key.strip().upper()
    if not key:
        return _failure("missing_params", "라이선스 키를 입력해 주세요.")

    payload = {
        "key": key,
        "machine_id": get_machine_id(),
        "machine_label": _get_machine_label(),
        "app_version": APP_VERSION,
    }

    try:
        response = requests.post(
            LICENSE_API_URL,
            headers={"Content-Type": "application/json"},
            data=json.dumps(payload),
            timeout=10,
        )
    except requests.RequestException:
        return _failure(
            "server_error",
            "본그릿 서버에 연결할 수 없습니다. 네트워크를 확인해주세요.",
        )

    try:
        data = response.json()
    except ValueError:
        return _failure("server_error", "본그릿 서버 응답을 읽을 수 없습니다. 잠시 후 다시 시도해주세요.")

    valid = bool(data.get("valid"))
    reason = str(data.get("reason") or ("ok" if valid else "server_error"))
    message = str(data.get("message") or data.get("reason") or "")
    license_info = data.get("license") if isinstance(data.get("license"), dict) else None

    if valid:
        return {
            "valid": True,
            "reason": reason,
            "message": message or "인증이 완료되었습니다.",
            "license": license_info,
        }

    return {
        "valid": False,
        "reason": reason,
        "message": message or _message_for_reason(reason),
        "license": license_info,
    }


def _get_windows_uuid() -> str | None:
    if platform.system().lower() != "windows":
        return None

    try:
        result = subprocess.run(
            ["wmic", "csproduct", "get", "UUID"],
            capture_output=True,
            text=True,
            timeout=5,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception:
        return None

    lines = [line.strip() for line in result.stdout.splitlines() if line.strip()]
    for line in lines:
        if line.upper() != "UUID":
            return line
    return None


def _get_machine_label() -> str:
    return f"{socket.gethostname()} / {platform.system()} {platform.release()}"


def _read_cached_machine_id() -> str | None:
    try:
        if MACHINE_ID_CACHE.exists():
            value = MACHINE_ID_CACHE.read_text(encoding="utf-8").strip()
            return value or None
    except Exception:
        return None
    return None


def _write_cached_machine_id(machine_id: str) -> None:
    try:
        MACHINE_ID_CACHE.parent.mkdir(parents=True, exist_ok=True)
        MACHINE_ID_CACHE.write_text(machine_id, encoding="utf-8")
    except Exception:
        pass


def _failure(reason: str, message: str) -> dict[str, Any]:
    return {"valid": False, "reason": reason, "message": message, "license": None}


def _message_for_reason(reason: str) -> str:
    messages = {
        "invalid_key": "라이선스 키가 올바르지 않습니다.",
        "expired": "라이선스가 만료되었습니다. 본그릿 웹에서 갱신해주세요.",
        "revoked": "사용이 중지된 라이선스입니다. 본그릿 고객센터에 문의해주세요.",
        "subscription_inactive": "유료 플랜이 활성화되어 있지 않습니다.",
        "missing_params": "라이선스 인증 정보가 부족합니다.",
        "server_error": "본그릿 서버 오류가 발생했습니다. 잠시 후 다시 시도해주세요.",
    }
    return messages.get(reason, "라이선스 인증에 실패했습니다.")
