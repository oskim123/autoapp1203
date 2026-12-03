"""Production data ingestion, validation, analysis, and report generation."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from io import BytesIO
import json
from pathlib import Path
import re
from typing import Iterable, Mapping
from urllib.parse import quote
from urllib.request import Request, urlopen

import matplotlib
from matplotlib import font_manager

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


EXPECTED_COLUMNS = [
    "일자",
    "생산라인",
    "품목",
    "계획수량",
    "생산수량",
    "불량수량",
    "정지시간(분)",
]
NUMERIC_COLUMNS = ["계획수량", "생산수량", "불량수량", "정지시간(분)"]
SOURCE_COLUMNS = ["원본파일", "원본시트", "원본행"]
ISSUE_COLUMNS = ["심각도", "파일", "시트", "행", "열", "내용"]
ALIASES = {
    "일자": {"일자", "날짜", "생산일자", "작업일", "date"},
    "생산라인": {"생산라인", "라인", "라인명", "생산 line", "line"},
    "품목": {"품목", "제품", "제품명", "품명", "item", "product"},
    "계획수량": {"계획수량", "생산계획", "계획", "목표수량", "plan_qty"},
    "생산수량": {"생산수량", "실적수량", "실제생산수량", "생산실적", "actual_qty"},
    "불량수량": {"불량수량", "불량", "불량품수량", "defect_qty"},
    "정지시간(분)": {"정지시간(분)", "정지시간", "설비정지시간", "비가동시간(분)", "downtime"},
}
TEMPLATE_MARKERS = {
    "[[REPORT_TITLE]]": "title",
    "[[GENERATED_AT]]": "generated",
    "[[PERIOD]]": "period",
    "[[OVERVIEW]]": "overview",
    "[[KPI_TABLE]]": "kpi",
    "[[LINE_TABLE]]": "line",
    "[[PRODUCT_TABLE]]": "product",
    "[[ISSUES]]": "issues",
    "[[OPINION]]": "opinion",
    "[[ACTIONS]]": "actions",
    "[[CHART]]": "chart",
}
GITHUB_SAMPLE_URL = (
    "https://raw.githubusercontent.com/oskim123/autoapp1203/main/sample_production.xlsx"
)
GITHUB_REPOSITORY_TREE_URL = (
    "https://api.github.com/repos/oskim123/autoapp1203/git/trees/main?recursive=1"
)


@dataclass
class LoadResult:
    data: pd.DataFrame
    issues: pd.DataFrame
    files: list[dict[str, object]]


def _column_key(value: object) -> str:
    return re.sub(r"\s+", "", str(value).strip().lower())


def _resolve_columns(columns: Iterable[object]) -> dict[object, str]:
    alias_to_canonical: dict[str, str] = {}
    for canonical, aliases in ALIASES.items():
        for alias in aliases | {canonical}:
            alias_to_canonical[_column_key(alias)] = canonical
    return {col: alias_to_canonical[_column_key(col)] for col in columns if _column_key(col) in alias_to_canonical}


def _issue(severity: str, file: str, sheet: str, row: object, column: str, message: str) -> dict[str, object]:
    return {"심각도": severity, "파일": file, "시트": sheet, "행": row, "열": column, "내용": message}


def load_sources(sources: Iterable[tuple[str, object]]) -> LoadResult:
    """Load Excel file paths or uploaded byte streams; invalid rows are reported and excluded."""
    issue_rows: list[dict[str, object]] = []
    frames: list[pd.DataFrame] = []
    file_results: list[dict[str, object]] = []

    for filename, source in sources:
        try:
            if isinstance(source, (bytes, bytearray)):
                excel = pd.ExcelFile(BytesIO(source))
            elif hasattr(source, "getvalue"):
                excel = pd.ExcelFile(BytesIO(source.getvalue()))
            else:
                excel = pd.ExcelFile(source)
        except Exception as exc:
            issue_rows.append(_issue("오류", filename, "", "", "", f"엑셀 파일을 열 수 없습니다: {exc}"))
            file_results.append({"파일": filename, "상태": "오류", "행수": 0, "시트수": 0})
            continue

        valid_file_rows = 0
        valid_sheets = 0
        for sheet_name in excel.sheet_names:
            try:
                frame = pd.read_excel(excel, sheet_name=sheet_name)
            except Exception as exc:
                issue_rows.append(_issue("오류", filename, sheet_name, "", "", f"시트를 읽을 수 없습니다: {exc}"))
                continue
            if frame.empty and len(frame.columns) == 0:
                continue

            frame.columns = [str(column).strip() for column in frame.columns]
            mapping = _resolve_columns(frame.columns)
            missing = [column for column in EXPECTED_COLUMNS if column not in mapping.values()]
            if missing:
                issue_rows.append(
                    _issue("오류", filename, sheet_name, "", "", "필수 열 누락: " + ", ".join(missing))
                )
                continue

            frame = frame.rename(columns=mapping)
            frame = frame[EXPECTED_COLUMNS].copy()
            frame["원본파일"] = filename
            frame["원본시트"] = str(sheet_name)
            frame["원본행"] = range(2, len(frame) + 2)

            frame["일자"] = pd.to_datetime(frame["일자"], errors="coerce").dt.normalize()
            for column in ["생산라인", "품목"]:
                frame[column] = frame[column].map(lambda value: value.strip() if isinstance(value, str) else value)
                frame[column] = frame[column].replace("", np.nan)
            for column in NUMERIC_COLUMNS:
                if frame[column].dtype == object:
                    frame[column] = frame[column].astype(str).str.replace(",", "", regex=False)
                frame[column] = pd.to_numeric(frame[column], errors="coerce")
                frame.loc[~np.isfinite(frame[column]), column] = np.nan

            for index, row in frame.iterrows():
                source_row = row["원본행"]
                for column in EXPECTED_COLUMNS:
                    if pd.isna(row[column]):
                        issue_rows.append(
                            _issue("오류", filename, str(sheet_name), source_row, column, "필수 값이 비어 있거나 형식이 올바르지 않습니다.")
                        )
            required_missing = frame[EXPECTED_COLUMNS].isna().any(axis=1)
            for index, row in frame.loc[required_missing].iterrows():
                issue_rows.append(
                    _issue("오류", filename, str(sheet_name), row["원본행"], "", "필수 값 또는 숫자/날짜 형식 오류로 분석에서 제외했습니다.")
                )
            frame = frame.loc[~required_missing].copy()

            for column in ["계획수량", "생산수량", "불량수량", "정지시간(분)"]:
                negative = frame[column] < 0
                for _, row in frame.loc[negative].iterrows():
                    issue_rows.append(
                        _issue("오류", filename, str(sheet_name), row["원본행"], column, "음수 값은 분석에서 제외했습니다.")
                    )
                frame = frame.loc[~negative].copy()

            excessive_defects = frame["불량수량"] > frame["생산수량"]
            for _, row in frame.loc[excessive_defects].iterrows():
                issue_rows.append(
                    _issue("오류", filename, str(sheet_name), row["원본행"], "불량수량", "불량수량이 생산수량보다 많아 분석에서 제외했습니다.")
                )
            frame = frame.loc[~excessive_defects].copy()

            frames.append(frame)
            valid_file_rows += len(frame)
            valid_sheets += 1
        file_results.append(
            {"파일": filename, "상태": "정상" if valid_file_rows else "분석 가능한 데이터 없음", "행수": valid_file_rows, "시트수": valid_sheets}
        )

    if frames:
        data = pd.concat(frames, ignore_index=True)
    else:
        data = pd.DataFrame(columns=EXPECTED_COLUMNS + SOURCE_COLUMNS)

    if not data.empty:
        duplicate_mask = data.duplicated(subset=EXPECTED_COLUMNS, keep="first")
        for _, row in data.loc[duplicate_mask].iterrows():
            issue_rows.append(
                _issue("주의", row["원본파일"], row["원본시트"], row["원본행"], "", "중복 레코드로 분석에서 제외했습니다.")
            )
        data = data.loc[~duplicate_mask].reset_index(drop=True)

    issues = pd.DataFrame(issue_rows, columns=ISSUE_COLUMNS)
    return LoadResult(data=data, issues=issues, files=file_results)


def load_github_sample() -> LoadResult:
    """Fetch the public synthetic workbook and process it through normal validation."""
    with urlopen(GITHUB_SAMPLE_URL, timeout=30) as response:
        payload = response.read()
    result = load_sources([("GitHub sample_production.xlsx", payload)])
    if result.data.empty:
        details = "; ".join(result.issues["내용"].astype(str).tolist()) if not result.issues.empty else "유효 데이터가 없습니다."
        raise ValueError(f"GitHub 실습자료를 분석할 수 없습니다: {details}")
    return result


def list_github_repository_files() -> list[dict[str, object]]:
    """List public repository files with stable raw download links."""
    request = Request(
        GITHUB_REPOSITORY_TREE_URL,
        headers={"Accept": "application/vnd.github+json", "User-Agent": "manufacturing-ax"},
    )
    with urlopen(request, timeout=20) as response:
        payload = json.loads(response.read())
    if payload.get("truncated"):
        raise ValueError("GitHub 저장소 파일 목록이 너무 커 일부만 반환되었습니다.")
    if "tree" not in payload:
        raise ValueError("GitHub 저장소에서 파일 목록을 받지 못했습니다.")
    files = []
    for item in payload["tree"]:
        if item.get("type") != "blob":
            continue
        path = str(item["path"])
        files.append(
            {
                "파일": path,
                "크기(bytes)": int(item.get("size", 0)),
                "다운로드": f"https://raw.githubusercontent.com/oskim123/autoapp1203/main/{quote(path, safe='/')}",
            }
        )
    return sorted(files, key=lambda item: str(item["파일"]).casefold())


def discover_excel_files(folder: str | Path) -> list[Path]:
    """Return supported Excel workbooks directly inside a folder, excluding temporary files."""
    path = Path(folder).expanduser()
    if not path.exists():
        raise FileNotFoundError(f"입력 폴더가 존재하지 않습니다: {path}")
    if not path.is_dir():
        raise NotADirectoryError(f"폴더 경로가 아닙니다: {path}")
    return sorted(
        file for file in path.iterdir()
        if file.is_file() and file.suffix.lower() in {".xlsx", ".xlsm", ".xls"} and not file.name.startswith("~$")
    )


def _safe_ratio(numerator: float, denominator: float) -> float:
    return float(numerator / denominator * 100) if denominator else 0.0


def _group_metrics(data: pd.DataFrame, keys: list[str], attainment_target: float, defect_limit: float) -> pd.DataFrame:
    if data.empty:
        return pd.DataFrame(columns=keys + ["계획수량", "생산수량", "불량수량", "양품수량", "달성률(%)", "불량률(%)", "정지시간(분)", "목표미달", "불량률초과"])
    aggregations = {
        "계획수량": ("계획수량", "sum"),
        "생산수량": ("생산수량", "sum"),
        "불량수량": ("불량수량", "sum"),
        "정지시간(분)": ("정지시간(분)", "sum"),
    }
    result = data.groupby(keys, dropna=False, as_index=False).agg(**aggregations)
    result["양품수량"] = result["생산수량"] - result["불량수량"]
    result["달성률(%)"] = result.apply(lambda row: _safe_ratio(row["생산수량"], row["계획수량"]), axis=1)
    result["불량률(%)"] = result.apply(lambda row: _safe_ratio(row["불량수량"], row["생산수량"]), axis=1)
    result["목표미달"] = result["달성률(%)"] < attainment_target
    result["불량률초과"] = result["불량률(%)"] > defect_limit
    return result.sort_values(keys).reset_index(drop=True)


def analyze(data: pd.DataFrame, attainment_target: float = 100.0, defect_limit: float = 2.0) -> dict[str, object]:
    if data.empty:
        raise ValueError("조건에 해당하는 분석 데이터가 없습니다.")
    total_plan = float(data["계획수량"].sum())
    total_actual = float(data["생산수량"].sum())
    total_defects = float(data["불량수량"].sum())
    summary = {
        "계획수량": total_plan,
        "생산수량": total_actual,
        "달성률(%)": _safe_ratio(total_actual, total_plan),
        "불량수량": total_defects,
        "불량률(%)": _safe_ratio(total_defects, total_actual),
        "양품수량": total_actual - total_defects,
        "정지시간(분)": float(data["정지시간(분)"].sum()),
        "행수": int(len(data)),
        "목표달성": _safe_ratio(total_actual, total_plan) >= attainment_target,
        "불량률기준초과": _safe_ratio(total_defects, total_actual) > defect_limit,
    }
    daily_input = data.assign(일자=data["일자"].dt.strftime("%Y-%m-%d"))
    return {
        "summary": summary,
        "lines": _group_metrics(data, ["생산라인"], attainment_target, defect_limit),
        "products": _group_metrics(data, ["품목"], attainment_target, defect_limit),
        "daily": _group_metrics(daily_input, ["일자"], attainment_target, defect_limit),
        "data": data,
        "attainment_target": attainment_target,
        "defect_limit": defect_limit,
    }


def build_opinions(analysis: Mapping[str, object]) -> tuple[list[str], list[str]]:
    summary = analysis["summary"]
    lines = analysis["lines"]
    opinions: list[str] = []
    actions: list[str] = []
    attainment = summary["달성률(%)"]
    defect_rate = summary["불량률(%)"]
    target = float(analysis["attainment_target"])
    limit = float(analysis["defect_limit"])

    if summary["목표달성"]:
        opinions.append(f"전체 생산 달성률은 {attainment:.1f}%로 설정 목표 {target:.1f}%를 충족했습니다.")
    else:
        opinions.append(f"전체 생산 달성률은 {attainment:.1f}%로 설정 목표 {target:.1f}%에 미달했습니다.")
        actions.append("계획 대비 실적 차이가 큰 라인과 일자를 확인하고, 생산계획·실적 편차를 일일 단위로 점검합니다.")
    if summary["불량률기준초과"]:
        opinions.append(f"전체 불량률은 {defect_rate:.2f}%로 허용 기준 {limit:.2f}%를 초과했습니다.")
        actions.append("불량률이 높은 라인·품목과 해당 생산 로트를 확인하고 품질 점검 및 원인 분석을 진행합니다.")
    else:
        opinions.append(f"전체 불량률은 {defect_rate:.2f}%로 허용 기준 {limit:.2f}% 이내입니다.")

    line_data = lines.to_dict("records")
    if line_data:
        best = max(line_data, key=lambda row: row["달성률(%)"])
        opinions.append(f"생산 달성률이 가장 높은 라인은 {best['생산라인']}({best['달성률(%)']:.1f}%)입니다.")
        watch = [row for row in line_data if row["목표미달"] or row["불량률초과"]]
        if watch:
            names = ", ".join(str(row["생산라인"]) for row in watch)
            opinions.append(f"집중 관리 대상 라인: {names}.")
            actions.append(f"{names}의 계획 달성률, 불량률 및 정지시간 추이를 우선 확인합니다.")
        else:
            opinions.append("설정한 기준을 미달한 생산라인은 없습니다.")

    opinions.append("정지시간과 생산실적 간 관계만으로 정지 원인을 단정할 수 없으므로 설비 로그 및 작업 기록을 추가 확인해야 합니다.")
    if not actions:
        actions.append("현재 기준을 유지하면서 일자별 생산실적과 불량률을 지속 모니터링합니다.")
    actions.append("본 분석은 제공된 생산실적 데이터에 한정되며, 원인 판정에는 현장·설비·품질 기록의 추가 확인이 필요합니다.")
    return opinions, actions


def make_chart(analysis: Mapping[str, object]) -> BytesIO:
    font_candidates = ["Malgun Gothic", "Noto Sans CJK KR", "NanumGothic", "Arial Unicode MS"]
    for candidate in font_candidates:
        try:
            font_manager.findfont(candidate, fallback_to_default=False)
            plt.rcParams["font.family"] = candidate
            break
        except ValueError:
            continue
    plt.rcParams["axes.unicode_minus"] = False
    data = analysis["data"]
    lines = analysis["lines"]
    products = analysis["products"]
    fig, axes = plt.subplots(2, 2, figsize=(11, 7))
    fig.suptitle("생산실적 분석", fontsize=15, fontweight="bold")
    daily = data.groupby(data["일자"].dt.strftime("%Y-%m-%d"))[["계획수량", "생산수량"]].sum()
    daily.plot(kind="line", marker="o", ax=axes[0, 0], color=["#94a3b8", "#0f766e"])
    axes[0, 0].set_title("일자별 계획 대비 실적")
    axes[0, 0].set_ylabel("수량")
    axes[0, 0].tick_params(axis="x", rotation=35)
    if not lines.empty:
        axes[0, 1].bar(lines["생산라인"], lines["달성률(%)"], color="#0f766e")
        axes[0, 1].axhline(float(analysis["attainment_target"]), color="#d97706", linestyle="--")
    axes[0, 1].set_title("라인별 달성률(%)")
    if not products.empty:
        axes[1, 0].bar(products["품목"].astype(str), products["생산수량"], color="#2563eb")
    axes[1, 0].set_title("품목별 생산수량")
    axes[1, 0].tick_params(axis="x", rotation=30)
    if not lines.empty:
        axes[1, 1].bar(lines["생산라인"], lines["불량률(%)"], color="#dc2626")
        axes[1, 1].axhline(float(analysis["defect_limit"]), color="#d97706", linestyle="--")
    axes[1, 1].set_title("라인별 불량률(%)")
    fig.tight_layout(rect=(0, 0, 1, 0.95))
    buffer = BytesIO()
    fig.savefig(buffer, format="png", dpi=150, bbox_inches="tight")
    plt.close(fig)
    buffer.seek(0)
    return buffer


def build_template(path: str | Path) -> Path:
    """Create the editable default company report template with replaceable markers."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    normal = document.styles["Normal"]
    normal.font.name = "Malgun Gothic"
    normal.font.size = Pt(9)
    normal.font.color.rgb = RGBColor(51, 65, 85)
    document.add_paragraph("[[REPORT_TITLE]]")
    document.add_paragraph("[[GENERATED_AT]]")
    document.add_heading("1. 분석 개요", level=1)
    document.add_paragraph("[[PERIOD]]")
    document.add_paragraph("[[OVERVIEW]]")
    document.add_heading("2. 종합 생산실적 및 주요 KPI", level=1)
    document.add_paragraph("[[KPI_TABLE]]")
    document.add_heading("3. 생산라인별 실적 분석", level=1)
    document.add_paragraph("[[LINE_TABLE]]")
    document.add_heading("4. 제품별 실적 분석", level=1)
    document.add_paragraph("[[PRODUCT_TABLE]]")
    document.add_heading("5. 주요 문제점 및 확인 사항", level=1)
    document.add_paragraph("[[ISSUES]]")
    document.add_heading("6. 종합 분석 의견", level=1)
    document.add_paragraph("[[OPINION]]")
    document.add_heading("7. 개선방안 및 후속 조치", level=1)
    document.add_paragraph("[[ACTIONS]]")
    document.add_heading("8. 주요 시각화", level=1)
    document.add_paragraph("[[CHART]]")
    document.save(target)
    return target


def _add_table_after(document: Document, marker_paragraph, headers: list[str], rows: list[list[object]]) -> None:
    marker_paragraph.text = ""
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Light Shading Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, header in enumerate(headers):
        table.rows[0].cells[idx].text = str(header)
    for values in rows:
        cells = table.add_row().cells
        for idx, value in enumerate(values):
            cells[idx].text = str(value)
    marker_paragraph._p.addnext(table._tbl)


def _doc_rows(frame: pd.DataFrame) -> tuple[list[str], list[list[object]]]:
    selected = ["생산라인" if "생산라인" in frame.columns else "품목", "계획수량", "생산수량", "달성률(%)", "불량수량", "불량률(%)", "양품수량", "정지시간(분)"]
    selected = [column for column in selected if column in frame.columns]
    rows = []
    for _, row in frame[selected].iterrows():
        rows.append([
            row[column] if column in {"생산라인", "품목"} else (f"{row[column]:,.2f}%" if "(%)" in column else f"{row[column]:,.0f}")
            for column in selected
        ])
    return selected, rows


def generate_word_report(
    analysis: Mapping[str, object],
    issues: pd.DataFrame,
    output_path: str | Path,
    template_path: str | Path,
    generated_at: datetime | None = None,
) -> Path:
    template = Path(template_path)
    if not template.exists():
        build_template(template)
    document = Document(template)
    timestamp = generated_at or datetime.now()
    data = analysis["data"]
    first_date = data["일자"].min().date()
    last_date = data["일자"].max().date()
    period = f"분석 대상 기간: {first_date:%Y-%m-%d} ~ {last_date:%Y-%m-%d} / 유효 데이터 {len(data):,}건"
    summary = analysis["summary"]
    overview = (
        f"계획 {summary['계획수량']:,.0f}개, 생산 {summary['생산수량']:,.0f}개, "
        f"양품 {summary['양품수량']:,.0f}개이며 총 설비 정지시간은 {summary['정지시간(분)']:,.0f}분입니다."
    )
    opinions, actions = build_opinions(analysis)
    if issues.empty:
        issue_summary = "데이터 검증에서 발견된 항목이 없습니다."
    else:
        issue_counts = issues["내용"].value_counts().head(8)
        details = "; ".join(f"{message} ({count}건)" for message, count in issue_counts.items())
        issue_summary = f"검증 이슈 {len(issues):,}건: {details}. 상세 내역은 Excel 검증 시트를 확인하십시오."
    kpi_rows = [
        ["계획 생산수량", f"{summary['계획수량']:,.0f}"],
        ["실제 생산수량", f"{summary['생산수량']:,.0f}"],
        ["생산 달성률", f"{summary['달성률(%)']:.2f}%"],
        ["불량수량 / 불량률", f"{summary['불량수량']:,.0f} / {summary['불량률(%)']:.2f}%"],
        ["양품수량", f"{summary['양품수량']:,.0f}"],
        ["누적 설비 정지시간", f"{summary['정지시간(분)']:,.0f}분"],
    ]
    marker_map = {
        "[[REPORT_TITLE]]": ("text", "제조기업 생산실적 분석 보고서"),
        "[[GENERATED_AT]]": ("text", f"작성일: {timestamp:%Y년 %m월 %d일 %H:%M}"),
        "[[PERIOD]]": ("text", period),
        "[[OVERVIEW]]": ("text", overview),
        "[[KPI_TABLE]]": ("table", (["주요 KPI", "분석 결과"], kpi_rows)),
        "[[LINE_TABLE]]": ("table", _doc_rows(analysis["lines"])),
        "[[PRODUCT_TABLE]]": ("table", _doc_rows(analysis["products"])),
        "[[ISSUES]]": ("text", issue_summary),
        "[[OPINION]]": ("text", "\n".join(f"• {opinion}" for opinion in opinions)),
        "[[ACTIONS]]": ("text", "\n".join(f"• {action}" for action in actions)),
        "[[CHART]]": ("chart", None),
    }
    for paragraph in list(document.paragraphs):
        content = paragraph.text.strip()
        if content not in marker_map:
            continue
        kind, value = marker_map[content]
        if kind == "text":
            paragraph.text = str(value)
        elif kind == "table":
            _add_table_after(document, paragraph, value[0], value[1])
        elif kind == "chart":
            paragraph.text = ""
            image_paragraph = document.add_paragraph()
            image_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            image_paragraph.add_run().add_picture(make_chart(analysis), width=Inches(6.4))
            paragraph._p.addnext(image_paragraph._p)
    target = Path(output_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    document.save(target)
    return target


def generate_excel_report(
    analysis: Mapping[str, object],
    issues: pd.DataFrame,
    output_path: str | Path,
    file_results: list[dict[str, object]] | None = None,
) -> Path:
    target = Path(output_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "종합 요약"
    summary_sheet.append(["제조기업 생산실적 분석"])
    summary_sheet.append(["작성일시", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    summary_sheet.append(["분석 기준", f"달성률 목표 {analysis['attainment_target']:.2f}% / 허용 불량률 {analysis['defect_limit']:.2f}%"])
    summary_sheet.append([])
    summary_sheet.append(["지표", "결과"])
    summary = analysis["summary"]
    for label, value, fmt in [
        ("계획 생산수량", summary["계획수량"], "#,##0"),
        ("실제 생산수량", summary["생산수량"], "#,##0"),
        ("생산 달성률(%)", summary["달성률(%)"], "0.00"),
        ("불량수량", summary["불량수량"], "#,##0"),
        ("불량률(%)", summary["불량률(%)"], "0.00"),
        ("양품수량", summary["양품수량"], "#,##0"),
        ("누적 설비 정지시간(분)", summary["정지시간(분)"], "#,##0"),
        ("분석 행수", summary["행수"], "#,##0"),
    ]:
        summary_sheet.append([label, value])
        summary_sheet.cell(summary_sheet.max_row, 2).number_format = fmt
    summary_sheet.append([])
    summary_sheet.append(["처리 파일", "상태", "유효 행수", "시트수"])
    for item in file_results or []:
        summary_sheet.append([item.get("파일", ""), item.get("상태", ""), item.get("행수", 0), item.get("시트수", 0)])

    sheets = [
        ("통합 생산실적", analysis["data"]),
        ("생산라인별 분석", analysis["lines"]),
        ("제품별 분석", analysis["products"]),
        ("날짜별 분석", analysis["daily"]),
        ("이상 항목 및 데이터 검증 결과", issues),
    ]
    for title, frame in sheets:
        worksheet = workbook.create_sheet(title=title)
        for row in [list(frame.columns)] + frame.astype(object).where(pd.notna(frame), "").values.tolist():
            worksheet.append([value.to_pydatetime() if isinstance(value, pd.Timestamp) else value for value in row])

    header_fill = PatternFill("solid", fgColor="0F766E")
    header_font = Font(name="Malgun Gothic", bold=True, color="FFFFFF")
    thin_gray = Side(style="thin", color="D6DEE8")
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2" if worksheet.title != "종합 요약" else "A6"
        worksheet.sheet_view.showGridLines = False
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        if worksheet.title == "종합 요약":
            worksheet["A1"].font = Font(name="Malgun Gothic", size=16, bold=True, color="0F766E")
            for cell in worksheet[5]:
                cell.fill = header_fill
                cell.font = header_font
        for row in worksheet.iter_rows():
            for cell in row:
                cell.border = Border(bottom=thin_gray)
                if cell.is_date:
                    cell.number_format = "yyyy-mm-dd"
                if isinstance(cell.value, (int, float)) and cell.row > 1:
                    column_title = str(worksheet.cell(1, cell.column).value or "")
                    cell.number_format = '0.00"%"' if "%" in column_title else "#,##0.##"
        for col_cells in worksheet.columns:
            letter = get_column_letter(col_cells[0].column)
            width = max((len(str(cell.value or "")) for cell in col_cells), default=10)
            worksheet.column_dimensions[letter].width = min(max(width + 2, 12), 36)
        worksheet.auto_filter.ref = worksheet.dimensions if worksheet.max_row > 1 else "A1"

    for worksheet in [workbook["생산라인별 분석"], workbook["제품별 분석"], workbook["날짜별 분석"]]:
        headers = {cell.value: cell.column for cell in worksheet[1]}
        for row_idx in range(2, worksheet.max_row + 1):
            if headers.get("목표미달") and worksheet.cell(row_idx, headers["목표미달"]).value:
                for cell in worksheet[row_idx]:
                    cell.fill = PatternFill("solid", fgColor="FFF2CC")
            if headers.get("불량률초과") and worksheet.cell(row_idx, headers["불량률초과"]).value:
                for cell in worksheet[row_idx]:
                    cell.fill = PatternFill("solid", fgColor="FCE4D6")
    workbook.save(target)
    return target


def unique_output_path(folder: str | Path, stem: str, suffix: str, now: datetime | None = None) -> Path:
    directory = Path(folder)
    directory.mkdir(parents=True, exist_ok=True)
    stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
    candidate = directory / f"{stem}_{stamp}{suffix}"
    counter = 1
    while candidate.exists():
        candidate = directory / f"{stem}_{stamp}_{counter:02d}{suffix}"
        counter += 1
    return candidate


def apply_filters(
    data: pd.DataFrame,
    start_date: date | datetime,
    end_date: date | datetime,
    lines: list[str] | None = None,
    products: list[str] | None = None,
) -> pd.DataFrame:
    start = pd.Timestamp(start_date)
    end = pd.Timestamp(end_date)
    mask = data["일자"].between(start, end)
    if lines:
        mask &= data["생산라인"].isin(lines)
    if products:
        mask &= data["품목"].isin(products)
    return data.loc[mask].copy().reset_index(drop=True)
