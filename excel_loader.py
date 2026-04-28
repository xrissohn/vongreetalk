from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl import Workbook


REQUIRED_COLUMNS = ["이름", "메시지"]
OPTIONAL_COLUMNS = [
    "카카오톡대화명",
    "이미지URL",
    "영상URL",
    "예약시간",
    "발송여부",
    "발송시간",
    "실패사유",
]
COLUMN_ORDER = REQUIRED_COLUMNS + OPTIONAL_COLUMNS


class ExcelValidationError(Exception):
    """Raised when the uploaded Excel file is missing required columns."""


def load_excel(file_path: str | Path) -> pd.DataFrame:
    path = Path(file_path)
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        dataframe = pd.read_excel(path, engine="openpyxl")
    elif suffix == ".csv":
        dataframe = _read_csv_with_fallback(path)
    else:
        raise ExcelValidationError("`.xlsx` 또는 `.csv` 형식의 파일만 불러올 수 있습니다.")

    if dataframe.empty and not list(dataframe.columns):
        raise ExcelValidationError("업로드한 파일이 비어 있습니다.")

    dataframe = dataframe.fillna("")

    missing = [column for column in REQUIRED_COLUMNS if column not in dataframe.columns]
    if missing:
        raise ExcelValidationError(
            "필수 컬럼이 없습니다: " + ", ".join(missing)
        )

    for column in OPTIONAL_COLUMNS:
        if column not in dataframe.columns:
            dataframe[column] = ""

    for column in REQUIRED_COLUMNS + OPTIONAL_COLUMNS:
        dataframe[column] = dataframe[column].astype(str).str.strip()

    ordered_columns = [column for column in COLUMN_ORDER if column in dataframe.columns]
    extra_columns = [column for column in dataframe.columns if column not in ordered_columns]
    return dataframe[ordered_columns + extra_columns]


def _read_csv_with_fallback(path: Path) -> pd.DataFrame:
    encodings = ["utf-8-sig", "utf-8", "cp949", "euc-kr"]
    last_error: Exception | None = None

    for encoding in encodings:
        try:
            return pd.read_csv(path, encoding=encoding)
        except UnicodeDecodeError as error:
            last_error = error
        except Exception as error:
            last_error = error

    raise ExcelValidationError(
        "CSV 파일 인코딩을 읽지 못했습니다. UTF-8 또는 CP949 형식으로 저장해 주세요."
    ) from last_error


def build_preview_rows(dataframe: pd.DataFrame, limit: int = 200) -> list[list[str]]:
    preview = dataframe.head(limit)
    rows: list[list[str]] = []
    for _, row in preview.iterrows():
        rows.append([_format_preview_value(row[column]) for column in preview.columns])
    return rows


def _format_preview_value(value: object) -> str:
    text = str(value)
    # Treeview cells do not wrap reliably, so show multi-line messages as one readable line.
    return " / ".join(part.strip() for part in text.replace("\r", "\n").split("\n") if part.strip())


def is_blank_row(row: pd.Series) -> bool:
    values = [
        str(row.get("이름", "")).strip(),
        str(row.get("카카오톡대화명", "")).strip(),
        str(row.get("메시지", "")).strip(),
    ]
    return not any(values)


def prepare_result_path(base_dir: str | Path, prefix: str = "result") -> Path:
    path = Path(base_dir)
    path.mkdir(parents=True, exist_ok=True)
    timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
    return path / f"{prefix}_{timestamp}.xlsx"


def save_result_excel(dataframe: pd.DataFrame, file_path: str | Path) -> Path:
    path = Path(file_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    dataframe.to_excel(path, index=False, engine="openpyxl")
    return path


def ensure_sample_excel(file_path: str | Path) -> Path:
    path = Path(file_path)
    if path.exists():
        return path

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Contacts"
    worksheet.append(COLUMN_ORDER)
    worksheet.append(
        [
            "김민수",
            "안녕하세요 민수님. 오늘 상담 일정 확인 부탁드립니다.",
            "민수",
            "",
            "",
            "",
            "",
        ]
    )
    worksheet.append(
        [
            "이서연",
            "서연님 안녕하세요. 요청하신 안내사항 전달드립니다.",
            "",
            "",
            "",
            "",
            "",
        ]
    )
    worksheet.append(
        [
            "박준호",
            "준호님, 테스트 메시지입니다. 회신 부탁드립니다.",
            "준호",
            "",
            "",
            "",
            "",
        ]
    )
    workbook.save(path)
    return path
