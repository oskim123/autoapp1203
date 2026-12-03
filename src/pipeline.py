"""분석 및 보고서 생성 공통 파이프라인 (Streamlit 앱과 batch.py 공용)."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Sequence

from src.analyzer import AnalysisResult, AnalysisThresholds, analyze_production
from src.config import DEFAULT_OUTPUT_DIR, DEFAULT_TEMPLATE_PATH
from src.data_loader import LoadedDataset
from src.excel_report import generate_excel_report_bytes
from src.insights import AnalysisInsights, generate_insights
from src.word_report import generate_word_report_bytes


@dataclass
class GeneratedReports:
    """생성된 Word/Excel 보고서 바이트, 파일명 및 저장 경로."""

    analysis: AnalysisResult
    insights: AnalysisInsights
    word_bytes: bytes
    excel_bytes: bytes
    word_filename: str
    excel_filename: str
    word_saved_path: Path | None = None
    excel_saved_path: Path | None = None


def build_unique_output_path(
    output_dir: Path,
    base_name: str,
    extension: str,
    timestamp: datetime | None = None,
) -> Path:
    """타임스탬프와 중복 순번을 이용해 기존 파일 덮어쓰기를 방지하는 저장 경로를 생성합니다."""
    output_dir.mkdir(parents=True, exist_ok=True)
    ts_str = (timestamp or datetime.now()).strftime("%Y%m%d_%H%M%S")
    ext = extension if extension.startswith(".") else f".{extension}"
    candidate = output_dir / f"{base_name}_{ts_str}{ext}"
    if not candidate.exists():
        return candidate

    seq = 1
    while True:
        numbered = output_dir / f"{base_name}_{ts_str}_{seq:02d}{ext}"
        if not numbered.exists():
            return numbered
        seq += 1


def run_analysis_and_reports(
    dataset: LoadedDataset,
    thresholds: AnalysisThresholds | None = None,
    date_range: tuple[date, date] | None = None,
    lines: Sequence[str] | None = None,
    items: Sequence[str] | None = None,
    save_to_disk: bool = False,
    output_dir: Path = DEFAULT_OUTPUT_DIR,
    template_path: Path = DEFAULT_TEMPLATE_PATH,
    generated_at: datetime | None = None,
) -> GeneratedReports:
    """통합 데이터셋에 대해 분석, 자동 의견 작성, Word/Excel 보고서 생성을 수행합니다."""
    now_dt = generated_at or datetime.now()
    analysis = analyze_production(
        dataset.df,
        thresholds=thresholds,
        date_range=date_range,
        lines=lines,
        items=items,
    )
    insights = generate_insights(analysis, validation_issues=dataset.issues)

    word_bytes = generate_word_report_bytes(
        analysis,
        insights,
        validation_issues=dataset.issues,
        template_path=template_path,
        generated_at=now_dt,
    )
    excel_bytes = generate_excel_report_bytes(
        analysis,
        insights,
        dataset=dataset,
        generated_at=now_dt,
    )

    ts_str = now_dt.strftime("%Y%m%d_%H%M%S")
    word_filename = f"생산실적_분석보고서_{ts_str}.docx"
    excel_filename = f"생산실적_분석자료_{ts_str}.xlsx"
    word_saved: Path | None = None
    excel_saved: Path | None = None

    if save_to_disk:
        word_saved = build_unique_output_path(
            output_dir, "생산실적_분석보고서", ".docx", timestamp=now_dt
        )
        excel_saved = build_unique_output_path(
            output_dir, "생산실적_분석자료", ".xlsx", timestamp=now_dt
        )
        word_saved.write_bytes(word_bytes)
        excel_saved.write_bytes(excel_bytes)
        word_filename = word_saved.name
        excel_filename = excel_saved.name

    return GeneratedReports(
        analysis=analysis,
        insights=insights,
        word_bytes=word_bytes,
        excel_bytes=excel_bytes,
        word_filename=word_filename,
        excel_filename=excel_filename,
        word_saved_path=word_saved,
        excel_saved_path=excel_saved,
    )
