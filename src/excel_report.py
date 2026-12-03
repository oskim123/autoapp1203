"""Openpyxl 기반 6개 시트 생산실적 Excel 분석 자료 자동 생성 모듈."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.analyzer import AnalysisResult
from src.config import STATUS_CRITICAL, STATUS_NORMAL, STATUS_WARNING
from src.data_loader import LoadedDataset
from src.insights import AnalysisInsights

NAVY_FILL = PatternFill(start_color="163C55", end_color="163C55", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="EEF2F6", end_color="EEF2F6", fill_type="solid")
ALT_ROW_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

NORMAL_FILL = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
WARNING_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
CRITICAL_FILL = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

TITLE_FONT = Font(name="맑은 고딕", size=14, bold=True, color="163C55")
SECTION_FONT = Font(name="맑은 고딕", size=11, bold=True, color="163C55")
HEADER_FONT = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="맑은 고딕", size=10, bold=False, color="1E293B")
BOLD_BODY_FONT = Font(name="맑은 고딕", size=10, bold=True, color="1E293B")
NORMAL_FONT = Font(name="맑은 고딕", size=10, bold=True, color="166534")
WARNING_FONT = Font(name="맑은 고딕", size=10, bold=True, color="92400E")
CRITICAL_FONT = Font(name="맑은 고딕", size=10, bold=True, color="991B1B")

THIN_SIDE = Side(style="thin", color="CBD5E1")
NAVY_SIDE = Side(style="medium", color="163C55")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=NAVY_SIDE, bottom=NAVY_SIDE)

STATUS_STYLE: dict[str, tuple[PatternFill, Font]] = {
    STATUS_NORMAL: (NORMAL_FILL, NORMAL_FONT),
    STATUS_WARNING: (WARNING_FILL, WARNING_FONT),
    STATUS_CRITICAL: (CRITICAL_FILL, CRITICAL_FONT),
}


def _display_width(value: Any) -> float:
    """한글/영문 혼용 텍스트의 대략적인 엑셀 표시 폭을 계산합니다."""
    text = str(value or "")
    width = 0.0
    for ch in text:
        width += 1.9 if ord(ch) > 127 else 1.05
    return width


def _auto_fit_columns(ws, min_width: float = 10.0, max_width: float = 48.0) -> None:
    """시트 내 셀 내용 길이에 맞춰 열 너비를 자동 조정합니다."""
    for col_idx in range(1, ws.max_column + 1):
        best = min_width
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            # Title banners in row 1 should not inflate column A excessively
            if row_idx == 1 and ws.merged_cells:
                continue
            line_max = max((_display_width(line) for line in str(val).splitlines()), default=0.0)
            best = max(best, line_max + 3.0)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(best, max_width)


def _write_title_banner(ws, title: str, subtitle: str, col_span: int) -> int:
    """시트 상단에 제목 및 부제 배너를 작성하고 다음 시작 행 번호를 반환합니다."""
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(col_span, 2))
    ws.row_dimensions[1].height = 26

    ws.cell(row=2, column=1, value=subtitle).font = Font(name="맑은 고딕", size=9.5, color="64748B")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(col_span, 2))
    ws.row_dimensions[2].height = 18
    return 4


def _style_header_row(ws, row_idx: int, headers: list[str]) -> None:
    ws.row_dimensions[row_idx].height = 24
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=c_idx, value=h)
        cell.fill = NAVY_FILL
        cell.font = HEADER_FONT
        cell.border = HEADER_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _write_summary_analysis_sheet(
    ws,
    df,
    group_col: str,
    title: str,
    subtitle: str,
    result: AnalysisResult,
) -> None:
    """생산라인별 / 제품별 / 일자별 분석 시트를 공통 규격으로 작성합니다."""
    headers = [
        group_col,
        "건수",
        "계획수량",
        "생산수량",
        "양품수량",
        "불량수량",
        "정지시간(분)",
        "달성률(%)",
        "불량률(%)",
        "목표달성여부",
        "불량률판정",
        "상태",
    ]
    start_row = _write_title_banner(ws, title, subtitle, len(headers))
    _style_header_row(ws, start_row, headers)
    ws.freeze_panes = f"A{start_row + 1}"

    if df.empty:
        ws.cell(row=start_row + 1, column=1, value="표시할 데이터가 없습니다.").font = BODY_FONT
        _auto_fit_columns(ws)
        return

    th = result.thresholds
    cur_row = start_row + 1
    for idx, (_, row) in enumerate(df.iterrows()):
        is_alt = idx % 2 == 1
        row_values = [
            row[group_col].strftime("%Y-%m-%d") if hasattr(row[group_col], "strftime") else row[group_col],
            int(row["건수"]),
            float(row["계획수량"]),
            float(row["생산수량"]),
            float(row["양품수량"]),
            float(row["불량수량"]),
            float(row["정지시간(분)"]),
            float(row["달성률(%)"]),
            float(row["불량률(%)"]),
            str(row["목표달성여부"]),
            str(row["불량률판정"]),
            str(row["상태"]),
        ]
        ws.row_dimensions[cur_row].height = 20
        for c_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=cur_row, column=c_idx, value=val)
            cell.border = CELL_BORDER
            cell.font = BODY_FONT
            if is_alt:
                cell.fill = ALT_ROW_FILL

            if c_idx == 1:
                cell.alignment = Alignment(
                    horizontal="center" if group_col == "일자" else "left",
                    vertical="center",
                )
                if group_col != "일자":
                    cell.font = BOLD_BODY_FONT
            elif c_idx in {2, 3, 4, 5, 6, 7}:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in {8, 9}:
                cell.number_format = '0.00"%"'
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if c_idx == 8 and float(val) < th.target_achievement:
                    cell.fill = CRITICAL_FILL
                    cell.font = CRITICAL_FONT
                elif c_idx == 9 and float(val) > th.max_defect_rate:
                    cell.fill = CRITICAL_FILL
                    cell.font = CRITICAL_FONT
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if c_idx == 10 and val == "미달":
                    cell.fill = WARNING_FILL
                    cell.font = WARNING_FONT
                elif c_idx == 11 and val == "초과":
                    cell.fill = CRITICAL_FILL
                    cell.font = CRITICAL_FONT
                elif c_idx == 12 and val in STATUS_STYLE:
                    fill, font = STATUS_STYLE[val]
                    cell.fill = fill
                    cell.font = font
        cur_row += 1

    # 합계 행 추가
    kpi = result.kpi
    total_row_vals = [
        "합계 / 전체",
        int(kpi.record_count),
        float(kpi.total_plan),
        float(kpi.total_actual),
        float(kpi.total_good),
        float(kpi.total_defect),
        float(kpi.total_downtime_min),
        float(kpi.achievement_rate),
        float(kpi.defect_rate),
        "달성" if kpi.is_achievement_met else "미달",
        "적합" if kpi.is_defect_met else "초과",
        kpi.overall_status,
    ]
    ws.row_dimensions[cur_row].height = 22
    for c_idx, val in enumerate(total_row_vals, start=1):
        cell = ws.cell(row=cur_row, column=c_idx, value=val)
        cell.fill = TOTAL_FILL
        cell.font = BOLD_BODY_FONT
        cell.border = HEADER_BORDER
        if c_idx == 1:
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in {2, 3, 4, 5, 6, 7}:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif c_idx in {8, 9}:
            cell.number_format = '0.00"%"'
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    _auto_fit_columns(ws)


def generate_excel_report_bytes(
    result: AnalysisResult,
    insights: AnalysisInsights,
    dataset: LoadedDataset | None = None,
    generated_at: datetime | None = None,
) -> bytes:
    """6개 시트로 구성된 생산실적 Excel 분석 자료를 바이트로 생성합니다."""
    now_dt = generated_at or datetime.now()
    kpi = result.kpi
    th = result.thresholds
    subtitle = (
        f"생성일시: {now_dt.strftime('%Y-%m-%d %H:%M:%S')} | "
        f"분석기간: {kpi.date_start} ~ {kpi.date_end} | "
        f"기준: 달성률 ≥ {th.target_achievement:.1f}%, 불량률 ≤ {th.max_defect_rate:.2f}%"
    )

    wb = openpyxl.Workbook()

    # ------------------------------------------------------------------
    # Sheet 1: 종합 요약
    # ------------------------------------------------------------------
    ws_summary = wb.active
    ws_summary.title = "종합 요약"
    row_ptr = _write_title_banner(ws_summary, "생산실적 종합 분석 요약", subtitle, 4)

    meta_rows = [
        ("분석 대상 기간", f"{kpi.date_start} ~ {kpi.date_end} (가동 {kpi.operating_days}일 / {kpi.record_count}건)",
         "적용 판정 기준", f"달성률 {th.target_achievement:.1f}% 이상 / 불량률 {th.max_defect_rate:.2f}% 이하"),
        ("선택 생산라인", ", ".join(result.selected_lines) if result.selected_lines else "전체",
         "선택 품목", ", ".join(result.selected_items) if result.selected_items else "전체"),
    ]
    for r_data in meta_rows:
        for idx, val in enumerate(r_data, start=1):
            c = ws_summary.cell(row=row_ptr, column=idx, value=val)
            c.border = CELL_BORDER
            if idx in {1, 3}:
                c.fill = SUBHEADER_FILL
                c.font = BOLD_BODY_FONT
                c.alignment = Alignment(horizontal="left", vertical="center")
            else:
                c.font = BODY_FONT
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws_summary.row_dimensions[row_ptr].height = 20
        row_ptr += 1

    row_ptr += 1
    ws_summary.cell(row=row_ptr, column=1, value="주요 KPI 요약").font = SECTION_FONT
    row_ptr += 1
    _style_header_row(ws_summary, row_ptr, ["KPI 항목", "집계 값", "기준 및 판정", "상태"])
    row_ptr += 1

    kpi_table = [
        ("계획 생산수량", kpi.total_plan, "#,##0", "생산계획 합계", "-"),
        ("실제 생산수량", kpi.total_actual, "#,##0", "불량 포함 생산량 합계", "-"),
        ("생산 달성률(%)", kpi.achievement_rate, '0.00"%"', f"목표 {th.target_achievement:.1f}% 이상", "달성" if kpi.is_achievement_met else "미달"),
        ("양품수량", kpi.total_good, "#,##0", f"양품률 {kpi.good_rate:.2f}%", "-"),
        ("불량수량", kpi.total_defect, "#,##0", "총 불량 발생 수량", "-"),
        ("불량률(%)", kpi.defect_rate, '0.00"%"', f"허용 {th.max_defect_rate:.2f}% 이하", "적합" if kpi.is_defect_met else "초과"),
        ("누적 설비 정지시간(분)", kpi.total_downtime_min, "#,##0", f"환산 {kpi.total_downtime_hr:.1f}시간", "-"),
        ("종합 판정 상태", kpi.overall_status, "@", "달성률·불량률 종합 판정", kpi.overall_status),
    ]
    for label, val, num_fmt, note, flag in kpi_table:
        ws_summary.row_dimensions[row_ptr].height = 20
        c1 = ws_summary.cell(row=row_ptr, column=1, value=label)
        c2 = ws_summary.cell(row=row_ptr, column=2, value=val)
        c3 = ws_summary.cell(row=row_ptr, column=3, value=note)
        c4 = ws_summary.cell(row=row_ptr, column=4, value=flag)
        for c in (c1, c2, c3, c4):
            c.border = CELL_BORDER
            c.font = BODY_FONT
        c1.font = BOLD_BODY_FONT
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.number_format = num_fmt
        c2.alignment = Alignment(horizontal="center" if num_fmt == "@" else "right", vertical="center")
        c3.alignment = Alignment(horizontal="left", vertical="center")
        c4.alignment = Alignment(horizontal="center", vertical="center")
        if flag in {"달성", "적합", STATUS_NORMAL}:
            c4.fill, c4.font = NORMAL_FILL, NORMAL_FONT
        elif flag in {"미달", STATUS_WARNING}:
            c4.fill, c4.font = WARNING_FILL, WARNING_FONT
        elif flag in {"초과", STATUS_CRITICAL}:
            c4.fill, c4.font = CRITICAL_FILL, CRITICAL_FONT
        row_ptr += 1

    row_ptr += 1
    ws_summary.cell(row=row_ptr, column=1, value="자동 분석 의견 및 후속 조치").font = SECTION_FONT
    row_ptr += 1
    _style_header_row(ws_summary, row_ptr, ["구분", "분석 내용 (규칙 기반 자동 생성)", "", ""])
    ws_summary.merge_cells(start_row=row_ptr, start_column=2, end_row=row_ptr, end_column=4)
    row_ptr += 1

    opinion_rows = [
        ("종합 의견", insights.overall_summary),
        ("목표 달성 판정", insights.achievement_assessment),
        ("불량률 판정", insights.defect_assessment),
        ("우수 라인", insights.top_lines_text),
        ("집중 관리 라인", insights.focus_lines_text),
        ("품목 및 정지시간", insights.product_and_downtime_text),
        ("주요 확인 사항", "\n".join(f"• {x}" for x in insights.key_findings)),
        ("추가 확인 필요", "\n".join(f"• {x}" for x in insights.unconfirmed_checks)),
        ("후속 조치 제안", "\n".join(f"{i}. {x}" for i, x in enumerate(insights.action_items, 1))),
        ("산정 기준", insights.methodology_note),
    ]
    for title_lbl, body_txt in opinion_rows:
        ws_summary.merge_cells(start_row=row_ptr, start_column=2, end_row=row_ptr, end_column=4)
        c1 = ws_summary.cell(row=row_ptr, column=1, value=title_lbl)
        c1.fill = SUBHEADER_FILL
        c1.font = BOLD_BODY_FONT
        c1.alignment = Alignment(horizontal="left", vertical="top")
        c2 = ws_summary.cell(row=row_ptr, column=2, value=body_txt)
        c2.font = BODY_FONT
        c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        for col_i in range(1, 5):
            ws_summary.cell(row=row_ptr, column=col_i).border = CELL_BORDER
        line_cnt = max(1, body_txt.count("\n") + 1 + len(body_txt) // 65)
        ws_summary.row_dimensions[row_ptr].height = max(22, line_cnt * 16)
        row_ptr += 1

    ws_summary.column_dimensions["A"].width = 22
    ws_summary.column_dimensions["B"].width = 28
    ws_summary.column_dimensions["C"].width = 26
    ws_summary.column_dimensions["D"].width = 28

    # ------------------------------------------------------------------
    # Sheet 2: 통합 생산실적
    # ------------------------------------------------------------------
    ws_raw = wb.create_sheet("통합 생산실적")
    raw_headers = [
        "일자",
        "생산라인",
        "품목",
        "계획수량",
        "생산수량",
        "양품수량",
        "불량수량",
        "정지시간(분)",
        "행별 달성률(%)",
        "행별 불량률(%)",
        "원본파일",
    ]
    r_start = _write_title_banner(ws_raw, "통합 생산실적 상세 내역", subtitle, len(raw_headers))
    _style_header_row(ws_raw, r_start, raw_headers)
    ws_raw.freeze_panes = f"A{r_start + 1}"

    fdf = result.filtered_df
    if fdf.empty:
        ws_raw.cell(row=r_start + 1, column=1, value="표시할 데이터가 없습니다.").font = BODY_FONT
    else:
        for idx, (_, row) in enumerate(fdf.iterrows()):
            cur = r_start + 1 + idx
            ws_raw.row_dimensions[cur].height = 19
            row_ach = (row["생산수량"] / row["계획수량"] * 100.0) if row["계획수량"] > 0 else 0.0
            row_def = (row["불량수량"] / row["생산수량"] * 100.0) if row["생산수량"] > 0 else 0.0
            vals = [
                row["일자"].to_pydatetime() if hasattr(row["일자"], "to_pydatetime") else row["일자"],
                str(row["생산라인"]),
                str(row["품목"]),
                float(row["계획수량"]),
                float(row["생산수량"]),
                float(row["양품수량"]),
                float(row["불량수량"]),
                float(row["정지시간(분)"]),
                round(float(row_ach), 2),
                round(float(row_def), 2),
                str(row.get("원본파일", "-")),
            ]
            for c_idx, v in enumerate(vals, start=1):
                c = ws_raw.cell(row=cur, column=c_idx, value=v)
                c.border = CELL_BORDER
                c.font = BODY_FONT
                if idx % 2 == 1:
                    c.fill = ALT_ROW_FILL
                if c_idx == 1:
                    c.number_format = "yyyy-mm-dd"
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in {2, 3, 11}:
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx in {4, 5, 6, 7, 8}:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    c.number_format = '0.00"%"'
                    c.alignment = Alignment(horizontal="right", vertical="center")
                    if c_idx == 9 and float(v) < th.target_achievement:
                        c.fill = WARNING_FILL
                        c.font = WARNING_FONT
                    elif c_idx == 10 and float(v) > th.max_defect_rate:
                        c.fill = CRITICAL_FILL
                        c.font = CRITICAL_FONT
    _auto_fit_columns(ws_raw)

    # ------------------------------------------------------------------
    # Sheet 3, 4, 5: 생산라인별 / 제품별 / 일자별 분석
    # ------------------------------------------------------------------
    _write_summary_analysis_sheet(
        wb.create_sheet("생산라인별 분석"),
        result.line_summary,
        "생산라인",
        "생산라인별 실적 및 불량률 분석",
        subtitle,
        result,
    )
    _write_summary_analysis_sheet(
        wb.create_sheet("제품별 분석"),
        result.item_summary,
        "품목",
        "제품(품목)별 실적 및 불량률 분석",
        subtitle,
        result,
    )
    _write_summary_analysis_sheet(
        wb.create_sheet("일자별 분석"),
        result.daily_summary,
        "일자",
        "일자별 생산실적 추이 분석",
        subtitle,
        result,
    )

    # ------------------------------------------------------------------
    # Sheet 6: 이상 항목 및 데이터 검증 결과
    # ------------------------------------------------------------------
    ws_val = wb.create_sheet("이상 항목 및 데이터 검증 결과")
    val_ptr = _write_title_banner(ws_val, "이상 항목 및 데이터 검증 결과", subtitle, 8)

    # 6-1. 파일별 적재 현황
    ws_val.cell(row=val_ptr, column=1, value="1. 파일별 적재 및 검증 현황").font = SECTION_FONT
    val_ptr += 1
    file_headers = ["파일명", "시트명", "상태", "원본행수", "정상행수", "오류행수", "중복제거수", "안내 메시지"]
    _style_header_row(ws_val, val_ptr, file_headers)
    val_ptr += 1

    if dataset is not None and dataset.file_statuses:
        for fs in dataset.file_statuses:
            ws_val.row_dimensions[val_ptr].height = 20
            row_vals = [
                fs.file_name,
                fs.sheet_name,
                fs.status,
                fs.total_rows,
                fs.valid_rows,
                fs.error_rows,
                fs.duplicate_rows,
                fs.message,
            ]
            for c_idx, v in enumerate(row_vals, start=1):
                c = ws_val.cell(row=val_ptr, column=c_idx, value=v)
                c.border = CELL_BORDER
                c.font = BODY_FONT
                if c_idx in {4, 5, 6, 7}:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 3:
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if v == "성공":
                        c.fill, c.font = NORMAL_FILL, NORMAL_FONT
                    elif v in {"부분 성공", "빈 파일"}:
                        c.fill, c.font = WARNING_FILL, WARNING_FONT
                    else:
                        c.fill, c.font = CRITICAL_FILL, CRITICAL_FONT
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center")
            val_ptr += 1
    else:
        ws_val.cell(row=val_ptr, column=1, value="파일 적재 이력이 없습니다.").font = BODY_FONT
        val_ptr += 1

    # 6-2. 기준 미달 및 불량률 초과 항목 요약
    val_ptr += 1
    ws_val.cell(row=val_ptr, column=1, value="2. 목표 달성률 미달 및 허용 불량률 초과 항목").font = SECTION_FONT
    val_ptr += 1
    anom_headers = ["구분", "항목명", "달성률(%)", "불량률(%)", "정지시간(분)", "판정 사유", "상태", "비고"]
    _style_header_row(ws_val, val_ptr, anom_headers)
    val_ptr += 1

    anomaly_rows: list[tuple[str, str, float, float, float, str, str, str]] = []
    for dim_label, df_src, col_name in (
        ("생산라인", result.line_summary, "생산라인"),
        ("품목", result.item_summary, "품목"),
    ):
        for _, r in df_src.iterrows():
            reasons: list[str] = []
            if r["달성률(%)"] < th.target_achievement:
                reasons.append(f"달성률 미달({r['달성률(%)']:.2f}% < {th.target_achievement:.1f}%)")
            if r["불량률(%)"] > th.max_defect_rate:
                reasons.append(f"불량률 초과({r['불량률(%)']:.2f}% > {th.max_defect_rate:.2f}%)")
            if reasons:
                anomaly_rows.append(
                    (
                        dim_label,
                        str(r[col_name]),
                        float(r["달성률(%)"]),
                        float(r["불량률(%)"]),
                        float(r["정지시간(분)"]),
                        " / ".join(reasons),
                        str(r["상태"]),
                        "현장 원인 확인 필요",
                    )
                )

    if anomaly_rows:
        for arow in anomaly_rows:
            ws_val.row_dimensions[val_ptr].height = 20
            for c_idx, v in enumerate(arow, start=1):
                c = ws_val.cell(row=val_ptr, column=c_idx, value=v)
                c.border = CELL_BORDER
                c.font = BODY_FONT
                if c_idx in {3, 4}:
                    c.number_format = '0.00"%"'
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 5:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 7:
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if v in STATUS_STYLE:
                        c.fill, c.font = STATUS_STYLE[v]
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center")
            val_ptr += 1
    else:
        c = ws_val.cell(row=val_ptr, column=1, value="목표 미달 또는 불량률 초과 항목이 없습니다.")
        c.fill, c.font = NORMAL_FILL, NORMAL_FONT
        val_ptr += 1

    # 6-3. 데이터 품질 검증 상세 이슈
    val_ptr += 1
    ws_val.cell(row=val_ptr, column=1, value="3. 데이터 검증 오류·누락·중복·비정상 값 상세").font = SECTION_FONT
    val_ptr += 1
    issue_headers = ["파일명", "행번호", "검증 유형", "심각도", "상세 내용"]
    _style_header_row(ws_val, val_ptr, issue_headers)
    val_ptr += 1

    if dataset is not None and dataset.issues:
        for issue in dataset.issues:
            ws_val.row_dimensions[val_ptr].height = 20
            vals = [
                issue.file_name,
                issue.row_number if issue.row_number is not None else "-",
                issue.issue_type,
                issue.severity,
                issue.detail,
            ]
            for c_idx, v in enumerate(vals, start=1):
                c = ws_val.cell(row=val_ptr, column=c_idx, value=v)
                c.border = CELL_BORDER
                c.font = BODY_FONT
                if c_idx == 2:
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx == 4:
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if v == "오류":
                        c.fill, c.font = CRITICAL_FILL, CRITICAL_FONT
                    else:
                        c.fill, c.font = WARNING_FILL, WARNING_FONT
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center")
            val_ptr += 1
    else:
        c = ws_val.cell(row=val_ptr, column=1, value="검출된 데이터 오류가 없습니다 (전체 정상).")
        c.fill, c.font = NORMAL_FILL, NORMAL_FONT

    _auto_fit_columns(ws_val, max_width=56.0)

    out_buf = BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()
