"""프로젝트 전역 설정, 상수 및 실행 환경 판별 유틸리티."""

from __future__ import annotations

import os
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_INPUT_DIR = PROJECT_ROOT / "input"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output"
DEFAULT_DATA_DIR = PROJECT_ROOT / "data"
DEFAULT_TEMPLATE_PATH = PROJECT_ROOT / "templates" / "report_template.docx"

REQUIRED_COLUMNS: list[str] = [
    "일자",
    "생산라인",
    "품목",
    "계획수량",
    "생산수량",
    "불량수량",
    "정지시간(분)",
]

NUMERIC_COLUMNS: list[str] = [
    "계획수량",
    "생산수량",
    "불량수량",
    "정지시간(분)",
]

TEXT_COLUMNS: list[str] = [
    "생산라인",
    "품목",
]

SUPPORTED_EXCEL_EXTENSIONS: tuple[str, ...] = (".xlsx", ".xlsm")

DEFAULT_TARGET_ACHIEVEMENT: float = 95.0
DEFAULT_MAX_DEFECT_RATE: float = 2.0
DEFAULT_COMPANY_INFO: str = "한빛정밀 (가상기업) | 생산관리부 | 내부 검토용"
DEFAULT_REPORT_TITLE: str = "생산실적 분석 보고서"

STATUS_NORMAL: str = "정상"
STATUS_WARNING: str = "주의"
STATUS_CRITICAL: str = "기준 초과"


def is_cloud_environment() -> bool:
    """Streamlit Community Cloud 등 클라우드 배포 환경 여부를 판별합니다.

    클라우드 환경에서는 서버 로컬 파일시스템의 임의 폴더 접근을 차단하고
    브라우저 파일 업로드 및 다운로드 방식만 허용합니다.
    """
    if os.environ.get("IS_CLOUD_ENV", "").strip().lower() in {"1", "true", "yes"}:
        return True
    if os.environ.get("STREAMLIT_SHARING_MODE") or os.environ.get("STREAMLIT_CLOUD"):
        return True
    # Streamlit Community Cloud mounts repository under /mount/src
    if Path("/mount/src").exists():
        return True
    return False
