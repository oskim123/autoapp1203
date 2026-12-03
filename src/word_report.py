"""templates/report_template.docx 양식 기반 Word 보고서 자동 생성 모듈."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

from src.analyzer import AnalysisResult
from src.charts import generate_word_report_charts
from src.config import (
    DEFAULT_COMPANY_INFO,
    DEFAULT_REPORT_TITLE,
    DEFAULT_TEMPLATE_PATH,
    STATUS_CRITICAL,
    STATUS_NORMAL,
    STATUS_WARNING,
)
from src.data_loader import ValidationIssue
from src.insights import AnalysisInsights
from src.template_builder import build_report_template

NAVY_HEX = "163C55"
ALT_ROW_HEX = "F8FAFC"
STATUS_FILL_HEX: dict[str, str] = {
    STATUS_NORMAL: "DCFCE7",
    STATUS_WARNING: "FEF3C7",
    STATUS_CRITICAL: "FEE2E2",
}
STATUS_TEXT_RGB: dict[str, RGBColor] = {
    STATUS_NORMAL: RGBColor(0x16, 0x65, 0x34),
    STATUS_WARNING: RGBColor(0x92, 0x40, 0x0E),
    STATUS_CRITICAL: RGBColor(0x99, 0x1B, 0x1B),
}
TEXT_RGB = RGBColor(0x1E, 0x29, 0x3B)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def _apply_korean_font(
    run,
    font_name: str = "맑은 고딕",
    size_pt: float | None = None,
    bold: bool | None = None,
    color: RGBColor | None = None,
) -> None:
    run.font.name = font_name
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _replace_placeholders_in_paragraph(paragraph, mapping: dict[str, str]) -> bool:
    """단락의 기존 run 서식을 유지하면서 자리표시자를 치환합니다."""
    full_text = paragraph.text
    matched = [k for k in mapping if k in full_text]
    if not matched:
        return False

    new_text = full_text
    for key in matched:
        new_text = new_text.replace(key, mapping[key])

    if paragraph.runs:
        first_run = paragraph.runs[0]
        first_run.text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)
    return True


def _set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:shd"):
            tcPr.remove(child)
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shading)


def _set_cell_margins(cell, top: int = 60, bottom: int = 60, left: int = 90, right: int = 90) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _insert_summary_table_at_placeholder(
    doc: Document,
    placeholder: str,
    df: pd.DataFrame,
    group_col: str,
) -> None:
    """자리표시자 단락 위치에 서식이 갖춰진 실적 표를 삽입합니다."""
    target_p = None
    for p in doc.paragraphs:
        if placeholder in p.text:
            target_p = p
            break
    if target_p is None:
        return

    if df.empty:
        _replace_placeholders_in_paragraph(target_p, {placeholder: "표시할 데이터가 없습니다."})
        return

    headers = [group_col, "계획수량", "생산수량", "양품수량", "불량수량", "정지(분)", "달성률", "불량률", "상태"]
    col_widths = [Cm(2.1), Cm(2.0), Cm(2.0), Cm(2.0), Cm(1.7), Cm(1.7), Cm(1.8), Cm(1.8), Cm(2.3)]

    tbl = doc.add_table(rows=len(df) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl)

    # Header row
    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.width = col_widths[c_idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, NAVY_HEX)
        _set_cell_margins(cell, top=70, bottom=70, left=70, right=70)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        _apply_korean_font(p.add_run(h), size_pt=8.5, bold=True, color=WHITE_RGB)

    # Data rows
    for r_idx, (_, row) in enumerate(df.iterrows(), start=1):
        status_val = str(row["상태"])
        values = [
            (str(row[group_col]), WD_ALIGN_PARAGRAPH.LEFT),
            (f"{row['계획수량']:,.0f}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"{row['생산수량']:,.0f}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"{row['양품수량']:,.0f}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"{row['불량수량']:,.0f}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"{row['정지시간(분)']:,.0f}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"{row['달성률(%)']:.2f}%", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"{row['불량률(%)']:.2f}%", WD_ALIGN_PARAGRAPH.RIGHT),
            (status_val, WD_ALIGN_PARAGRAPH.CENTER),
        ]
        for c_idx, (val, align) in enumerate(values):
            cell = tbl.cell(r_idx, c_idx)
            cell.width = col_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, top=55, bottom=55, left=70, right=70)

            is_status_col = c_idx == len(values) - 1
            if is_status_col and status_val in STATUS_FILL_HEX:
                _set_cell_shading(cell, STATUS_FILL_HEX[status_val])
                txt_color = STATUS_TEXT_RGB[status_val]
                is_bold = True
            else:
                if r_idx % 2 == 0:
                    _set_cell_shading(cell, ALT_ROW_HEX)
                txt_color = TEXT_RGB
                is_bold = c_idx == 0

            p = cell.paragraphs[0]
            p.alignment = align
            p.paragraph_format.space_after = Pt(0)
            _apply_korean_font(p.add_run(val), size_pt=8.5, bold=is_bold, color=txt_color)

    # Move table XML directly before target_p and remove target_p
    target_p._p.addprevious(tbl._tbl)
    target_p._p.getparent().remove(target_p._p)


def _insert_chart_at_placeholder(
    doc: Document,
    placeholder: str,
    png_bytes: bytes | None,
    width_inches: float = 6.2,
) -> None:
    """자리표시자 단락에 Matplotlib PNG 그래프를 삽입합니다."""
    for p in doc.paragraphs:
        if placeholder in p.text:
            if png_bytes:
                for run in p.runs:
                    run.text = ""
                run = p.runs[0] if p.runs else p.add_run()
                run.add_picture(BytesIO(png_bytes), width=Inches(width_inches))
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                _replace_placeholders_in_paragraph(
                    p, {placeholder: "(해당 조건의 차트 데이터가 없습니다.)"}
                )
            break


def generate_word_report_bytes(
    result: AnalysisResult,
    insights: AnalysisInsights,
    validation_issues: list[ValidationIssue] | None = None,
    template_path: Path = DEFAULT_TEMPLATE_PATH,
    generated_at: datetime | None = None,
    company_info: str = DEFAULT_COMPANY_INFO,
    report_title: str = DEFAULT_REPORT_TITLE,
) -> bytes:
    """표준 Word 템플릿에 분석 결과·표·그래프를 채워 DOCX 바이트로 반환합니다."""
    if not template_path.exists():
        build_report_template(template_path)

    doc = Document(str(template_path))
    now_dt = generated_at or datetime.now()
    kpi = result.kpi
    th = result.thresholds
    issues = validation_issues or []

    filter_summary = (
        f"라인: {', '.join(result.selected_lines) if result.selected_lines else '전체'} | "
        f"품목: {', '.join(result.selected_items) if result.selected_items else '전체'}"
    )

    overview_text = (
        f"본 보고서는 {kpi.date_start}부터 {kpi.date_end}까지(가동일 {kpi.operating_days}일, "
        f"총 {kpi.record_count}건)의 통합 생산실적 데이터를 대상으로 계획 대비 달성률, "
        f"품질 불량률 및 설비 정지시간 현황을 자동 집계·분석한 결과입니다."
        if not result.is_empty
        else "선택된 필터 조건에 해당하는 생산실적 데이터가 없습니다."
    )

    key_issues_lines = [f"• {item}" for item in insights.key_findings]
    if insights.unconfirmed_checks:
        key_issues_lines.append("")
        key_issues_lines.append("[추가 확인이 필요한 사항 (데이터 외 원인 단정 금지)]")
        key_issues_lines.extend(f"• {item}" for item in insights.unconfirmed_checks)
    if issues:
        err_cnt = sum(1 for i in issues if i.severity == "오류")
        warn_cnt = len(issues) - err_cnt
        key_issues_lines.append(
            f"• [데이터 검증 요약] 총 {len(issues)}건(오류 {err_cnt}건, 주의 {warn_cnt}건)이 검출되었습니다. 상세 행은 동봉 Excel '이상 항목 및 데이터 검증 결과' 시트를 확인하십시오."
        )

    overall_opinion_text = "\n".join(
        [
            insights.overall_summary,
            insights.achievement_assessment,
            insights.defect_assessment,
        ]
    )

    action_items_text = "\n".join(
        f"{idx}. {item}" for idx, item in enumerate(insights.action_items, start=1)
    )

    mapping: dict[str, str] = {
        "{{REPORT_TITLE}}": report_title,
        "{{COMPANY_INFO}}": company_info,
        "{{REPORT_DATE}}": now_dt.strftime("%Y-%m-%d %H:%M"),
        "{{ANALYSIS_PERIOD}}": f"{kpi.date_start} ~ {kpi.date_end} ({kpi.record_count}건)",
        "{{THRESHOLD_SUMMARY}}": f"달성률 ≥ {th.target_achievement:.1f}% / 불량률 ≤ {th.max_defect_rate:.2f}%",
        "{{FILTER_SUMMARY}}": filter_summary,
        "{{OVERVIEW_TEXT}}": overview_text,
        "{{OVERALL_PERFORMANCE_TEXT}}": insights.overall_summary,
        "{{KPI_PLAN}}": f"{kpi.total_plan:,.0f} 개",
        "{{KPI_ACTUAL}}": f"{kpi.total_actual:,.0f} 개",
        "{{KPI_ACHIEVEMENT}}": f"{kpi.achievement_rate:.2f}% ({'달성' if kpi.is_achievement_met else '미달'})",
        "{{KPI_GOOD}}": f"{kpi.total_good:,.0f} 개 ({kpi.good_rate:.2f}%)",
        "{{KPI_DEFECT}}": f"{kpi.total_defect:,.0f} 개",
        "{{KPI_DEFECT_RATE}}": f"{kpi.defect_rate:.2f}% ({'적합' if kpi.is_defect_met else '초과'})",
        "{{KPI_DOWNTIME}}": f"{kpi.total_downtime_min:,.0f} 분 ({kpi.total_downtime_hr:.1f}시간)",
        "{{KPI_STATUS}}": kpi.overall_status,
        "{{LINE_ANALYSIS_TEXT}}": f"{insights.top_lines_text}\n{insights.focus_lines_text}",
        "{{PRODUCT_ANALYSIS_TEXT}}": insights.product_and_downtime_text,
        "{{KEY_ISSUES_TEXT}}": "\n".join(key_issues_lines),
        "{{OVERALL_OPINION_TEXT}}": overall_opinion_text,
        "{{ACTION_ITEMS_TEXT}}": action_items_text,
        "{{METHODOLOGY_NOTE}}": insights.methodology_note,
    }

    # 1. 본문 단락 치환
    for p in doc.paragraphs:
        _replace_placeholders_in_paragraph(p, mapping)

    # 2. 표 셀 치환 (KPI 표의 상태 셀 색상도 강조)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                had_status = "{{KPI_STATUS}}" in cell.text
                for p in cell.paragraphs:
                    _replace_placeholders_in_paragraph(p, mapping)
                if had_status and kpi.overall_status in STATUS_FILL_HEX:
                    _set_cell_shading(cell, STATUS_FILL_HEX[kpi.overall_status])
                    for p in cell.paragraphs:
                        for run in p.runs:
                            _apply_korean_font(
                                run,
                                size_pt=9.5,
                                bold=True,
                                color=STATUS_TEXT_RGB[kpi.overall_status],
                            )

    # 3. 머리글 / 바닥글 치환
    for section in doc.sections:
        for p in section.header.paragraphs:
            _replace_placeholders_in_paragraph(p, mapping)
        for p in section.footer.paragraphs:
            _replace_placeholders_in_paragraph(p, mapping)

    # 4. 동적 실적 표 삽입
    _insert_summary_table_at_placeholder(doc, "{{LINE_TABLE}}", result.line_summary, "생산라인")
    _insert_summary_table_at_placeholder(doc, "{{PRODUCT_TABLE}}", result.item_summary, "품목")

    # 5. Matplotlib 시각화 차트 삽입
    chart_images = generate_word_report_charts(result)
    _insert_chart_at_placeholder(doc, "{{CHART_DAILY}}", chart_images.get("daily_trend"))
    _insert_chart_at_placeholder(doc, "{{CHART_LINE}}", chart_images.get("line_comparison"))
    _insert_chart_at_placeholder(doc, "{{CHART_PRODUCT}}", chart_images.get("item_and_downtime"))

    out_buf = BytesIO()
    doc.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()
