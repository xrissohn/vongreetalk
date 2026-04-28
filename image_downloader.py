from __future__ import annotations

import hashlib
import mimetypes
from pathlib import Path
from urllib.parse import urlparse

import requests


class ImageDownloadError(Exception):
    """Raised when an image URL cannot be downloaded safely."""


CONTENT_TYPE_EXTENSIONS = {
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/png": ".png",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/bmp": ".bmp",
}


class ImageDownloader:
    """Downloads image URLs once and reuses cached files for repeated sends."""

    def __init__(self, cache_dir: str | Path, timeout: int = 15) -> None:
        self.cache_dir = Path(cache_dir)
        self.timeout = timeout
        self.cache_dir.mkdir(parents=True, exist_ok=True)

    def get_image_file(self, image_url: str) -> Path:
        url = image_url.strip()
        if not url:
            raise ImageDownloadError("이미지 URL이 비어 있습니다.")
        if not url.lower().startswith(("http://", "https://")):
            raise ImageDownloadError("이미지 URL은 http:// 또는 https://로 시작해야 합니다.")

        cache_key = hashlib.sha256(url.encode("utf-8")).hexdigest()
        cached = self._find_cached_file(cache_key)
        if cached is not None:
            return cached

        try:
            response = requests.get(url, timeout=self.timeout, allow_redirects=True)
            response.raise_for_status()
        except requests.RequestException as error:
            raise ImageDownloadError(f"이미지 다운로드 실패: {error}") from error

        content_type = response.headers.get("Content-Type", "").split(";")[0].strip().lower()
        extension = self._extension_from_content_type(content_type) or self._extension_from_url(url) or ".jpg"

        url_extension = self._extension_from_url(url)
        if content_type and not content_type.startswith("image/") and not url_extension:
            raise ImageDownloadError(f"이미지 파일이 아닙니다. Content-Type={content_type}")

        file_path = self.cache_dir / f"{cache_key}{extension}"
        file_path.write_bytes(response.content)

        if file_path.stat().st_size == 0:
            file_path.unlink(missing_ok=True)
            raise ImageDownloadError("다운로드한 이미지 파일이 비어 있습니다.")

        return file_path

    def _find_cached_file(self, cache_key: str) -> Path | None:
        for candidate in self.cache_dir.glob(f"{cache_key}.*"):
            if candidate.is_file() and candidate.stat().st_size > 0:
                return candidate
        return None

    @staticmethod
    def _extension_from_content_type(content_type: str) -> str:
        if content_type in CONTENT_TYPE_EXTENSIONS:
            return CONTENT_TYPE_EXTENSIONS[content_type]
        guessed = mimetypes.guess_extension(content_type)
        return guessed or ""

    @staticmethod
    def _extension_from_url(url: str) -> str:
        suffix = Path(urlparse(url).path).suffix.lower()
        if suffix in {".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"}:
            return ".jpg" if suffix == ".jpeg" else suffix
        return ""
