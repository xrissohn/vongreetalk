from __future__ import annotations

import base64
import hashlib
import json
import os
from datetime import datetime
from pathlib import Path

from cryptography.fernet import Fernet, InvalidToken

from vongreet_api import get_machine_id


APPDATA_DIR = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
LICENSE_DIR = APPDATA_DIR / "BongritTalk"
LICENSE_FILE = LICENSE_DIR / "license.dat"


def save_license(key: str) -> None:
    machine_id = get_machine_id()
    payload = {
        "key": key.strip().upper(),
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "machine_id": machine_id,
    }
    LICENSE_DIR.mkdir(parents=True, exist_ok=True)
    encrypted = _fernet(machine_id).encrypt(json.dumps(payload).encode("utf-8"))
    LICENSE_FILE.write_bytes(encrypted)


def load_license() -> str | None:
    if not LICENSE_FILE.exists():
        return None

    machine_id = get_machine_id()
    try:
        decrypted = _fernet(machine_id).decrypt(LICENSE_FILE.read_bytes())
        payload = json.loads(decrypted.decode("utf-8"))
    except (OSError, InvalidToken, json.JSONDecodeError, ValueError):
        clear_license()
        return None

    if payload.get("machine_id") != machine_id:
        clear_license()
        return None

    key = str(payload.get("key") or "").strip().upper()
    return key or None


def clear_license() -> None:
    try:
        if LICENSE_FILE.exists():
            LICENSE_FILE.unlink()
    except OSError:
        pass


def _fernet(machine_id: str) -> Fernet:
    digest = hashlib.sha256(machine_id.encode("utf-8")).digest()
    key = base64.urlsafe_b64encode(digest)
    return Fernet(key)
