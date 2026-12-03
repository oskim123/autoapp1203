"""회사 표준 Word 보고서 양식(templates/report_template.docx) 생성 스크립트."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from src.config import DEFAULT_TEMPLATE_PATH

NAVY_HEX = "163C55"
SLATE_HEX = "E2E8F0"
ALT_ROW_HEX = "F8FAFC"
NAVY_RGB = RGBColor(0x16, 0x3C, 0x55)
TEXT_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x64, 0x74, 0x8B)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def _set_run_font(
    run,
    font_name: str = "맑은 고딕",
    size_pt: float = 10.0,
    bold: bool = False,
    color: RGBColor = TEXT_RGB,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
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


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 120, right: int = 120) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color_hex: str = "CBD5E1") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)
    r = p.add_run(title)
    _set_run_font(r, size_pt=12.5, bold=True, color=NAVY_RGB)


def _add_body_paragraph(
    doc: Document,
    text: str,
    size_pt: float = 10.0,
    bold: bool = False,
    color: RGBColor = TEXT_RGB,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.LEFT,
    space_after: float = 4.0,
) -> None:
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25
    r = p.add_run(text)
    _set_run_font(r, size_pt=size_pt, bold=bold, color=color)


def build_report_template(output_path: Path = DEFAULT_TEMPLATE_PATH) -> Path:
    """표준 Word 보고서 양식 파일을 생성하여 templates/ 폴더에 저장합니다."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc = Document()

    # 페이지 여백 설정 (A4 기준)
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)

    # 기본 Normal 스타일 한글 폰트 적용
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "맑은 고딕"
    normal_style.font.size = Pt(10)

    # 머리글 / 바닥글
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("{{COMPANY_INFO}}")
    _set_run_font(hr, size_pt=8.5, color=MUTED_RGB)

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run("생산관리 자동화 보고서 | 작성일: {{REPORT_DATE}} | 내부 업무용")
    _set_run_font(fr, size_pt=8.5, color=MUTED_RGB)

    # 1. 보고서 제목 배너
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_p.paragraph_format.space_before = Pt(0)
    title_p.paragraph_format.space_after = Pt(4)
    tr = title_p.add_run("{{REPORT_TITLE}}")
    _set_run_font(tr, size_pt=20.0, bold=True, color=NAVY_RGB)

    sub_p = doc.add_paragraph()
    sub_p.paragraph_format.space_after = Pt(8)
    sr = sub_p.add_run("{{COMPANY_INFO}}")
    _set_run_font(sr, size_pt=10.0, bold=False, color=MUTED_RGB)

    # 2. 작성일 및 분석 대상 기간 메타 정보 표
    meta_tbl = doc.add_table(rows=2, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(meta_tbl)
    meta_widths = [Cm(3.2), Cm(5.5), Cm(3.2), Cm(5.5)]
    meta_cells = [
        [("작성일시", True), ("{{REPORT_DATE}}", False), ("분석 대상 기간", True), ("{{ANALYSIS_PERIOD}}", False)],
        [("적용 판정 기준", True), ("{{THRESHOLD_SUMMARY}}", False), ("필터 조건", True), ("{{FILTER_SUMMARY}}", False)],
    ]
    for r_idx, row_data in enumerate(meta_cells):
        for c_idx, (txt, is_label) in enumerate(row_data):
            cell = meta_tbl.cell(r_idx, c_idx)
            cell.width = meta_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, top=70, bottom=70, left=100, right=100)
            if is_label:
                _set_cell_shading(cell, SLATE_HEX)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(txt)
            _set_run_font(run, size_pt=9.0, bold=is_label, color=NAVY_RGB if is_label else TEXT_RGB)

    # 3. 분석 개요
    _add_section_heading(doc, "1. 분석 개요")
    _add_body_paragraph(doc, "{{OVERVIEW_TEXT}}")

    # 4. 종합 생산실적
    _add_section_heading(doc, "2. 종합 생산실적")
    _add_body_paragraph(doc, "{{OVERALL_PERFORMANCE_TEXT}}")
    _add_body_paragraph(doc, "{{CHART_DAILY}}", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6.0)

    # 5. 주요 KPI 요약 (서식 보존형 2행/4열 구조 표)
    _add_section_heading(doc, "3. 주요 KPI 요약")
    kpi_tbl = doc.add_table(rows=5, cols=4)
    kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(kpi_tbl)
    kpi_widths = [Cm(4.2), Cm(4.5), Cm(4.2), Cm(4.5)]
    kpi_headers = ["KPI 항목", "집계 실적", "KPI 항목", "집계 실적"]
    for c_idx, h_txt in enumerate(kpi_headers):
        cell = kpi_tbl.cell(0, c_idx)
        cell.width = kpi_widths[c_idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, NAVY_HEX)
        _set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        _set_run_font(p.add_run(h_txt), size_pt=9.5, bold=True, color=WHITE_RGB)

    kpi_rows = [
        ("계획 생산수량", "{{KPI_PLAN}}", "실제 생산수량", "{{KPI_ACTUAL}}"),
        ("생산 달성률", "{{KPI_ACHIEVEMENT}}", "양품수량", "{{KPI_GOOD}}"),
        ("불량수량", "{{KPI_DEFECT}}", "불량률", "{{KPI_DEFECT_RATE}}"),
        ("누적 설비 정지시간", "{{KPI_DOWNTIME}}", "종합 판정 상태", "{{KPI_STATUS}}"),
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(kpi_rows, start=1):
        row_pairs = [(k1, True, WD_ALIGN_PARAGRAPH.LEFT), (v1, False, WD_ALIGN_PARAGRAPH.RIGHT),
                     (k2, True, WD_ALIGN_PARAGRAPH.LEFT), (v2, False, WD_ALIGN_PARAGRAPH.RIGHT)]
        for c_idx, (val, is_key, align) in enumerate(row_pairs):
            cell = kpi_tbl.cell(r_idx, c_idx)
            cell.width = kpi_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, top=70, bottom=70, left=100, right=100)
            if is_key:
                _set_cell_shading(cell, ALT_ROW_HEX)
            p = cell.paragraphs[0]
            p.alignment = align
            p.paragraph_format.space_after = Pt(0)
            _set_run_font(p.add_run(val), size_pt=9.5, bold=is_key or (r_idx == 4 and c_idx == 3), color=TEXT_RGB)

    # 6. 생산라인별 실적 분석
    _add_section_heading(doc, "4. 생산라인별 실적 분석")
    _add_body_paragraph(doc, "{{LINE_ANALYSIS_TEXT}}")
    _add_body_paragraph(doc, "{{LINE_TABLE}}", space_after=6.0)
    _add_body_paragraph(doc, "{{CHART_LINE}}", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6.0)

    # 7. 제품별 실적 분석
    _add_section_heading(doc, "5. 제품별 실적 분석")
    _add_body_paragraph(doc, "{{PRODUCT_ANALYSIS_TEXT}}")
    _add_body_paragraph(doc, "{{PRODUCT_TABLE}}", space_after=6.0)
    _add_body_paragraph(doc, "{{CHART_PRODUCT}}", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6.0)

    # 8. 주요 문제점 및 확인 사항
    _add_section_heading(doc, "6. 주요 문제점 및 확인 사항")
    _add_body_paragraph(doc, "{{KEY_ISSUES_TEXT}}")

    # 9. 종합 분석 의견
    _add_section_heading(doc, "7. 종합 분석 의견")
    _add_body_paragraph(doc, "{{OVERALL_OPINION_TEXT}}")

    # 10. 개선방안 및 후속 조치
    _add_section_heading(doc, "8. 개선방안 및 후속 조치")
    _add_body_paragraph(doc, "{{ACTION_ITEMS_TEXT}}")

    # 산정 기준 안내 각주
    _add_body_paragraph(
        doc,
        "{{METHODOLOGY_NOTE}}",
        size_pt=8.5,
        color=MUTED_RGB,
        space_after=2.0,
    )

    doc.save(str(output_path))
    return output_path


if __name__ == "__main__":
    saved = build_report_template()
    print(f"Word template generated: {saved}")
