from __future__ import annotations

import os
from datetime import date
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from report_engine import (
    EXPECTED_COLUMNS,
    analyze,
    apply_filters,
    build_opinions,
    discover_excel_files,
    generate_excel_report,
    generate_word_report,
    load_github_sample,
    load_sources,
    list_github_repository_files,
    unique_output_path,
)


ROOT = Path(__file__).resolve().parent
TEMPLATE = ROOT / "templates" / "report_template.docx"
LOCAL_MODE = os.environ.get("MANUFACTURING_LOCAL_MODE", "").strip() == "1" and not os.environ.get("STREAMLIT_CLOUD")

st.set_page_config(page_title="생산실적 분석 자동화", page_icon="🏭", layout="wide")
st.markdown(
    """
    <style>
    .stApp { background: #f5f7fa; }
    [data-testid="stMetric"] { background: white; border: 1px solid #e3e8ef; padding: 16px; border-radius: 12px; }
    h1, h2, h3 { color: #123047; }
    </style>
    """,
    unsafe_allow_html=True,
)
st.title("🏭 제조기업 생산실적 분석")
st.caption("엑셀 데이터를 통합·검증하고, 동일한 분석 조건으로 대시보드와 업무 보고서를 생성합니다.")


def _load_inputs() -> None:
    sources: list[tuple[str, object]] = []
    for uploaded in st.session_state.get("uploads", []):
        sources.append((uploaded.name, uploaded.getvalue()))
    folder = st.session_state.get("folder")
    if LOCAL_MODE and folder:
        for path in discover_excel_files(folder):
            sources.append((path.name, path))
    if not sources:
        st.session_state.pop("load_result", None)
        return
    with st.spinner("엑셀 파일을 통합하고 데이터 형식을 검증하고 있습니다..."):
        st.session_state["load_result"] = load_sources(sources)


with st.sidebar:
    st.header("① 데이터 입력")
    st.file_uploader(
        "엑셀 파일 선택 (여러 파일 가능)",
        type=["xlsx", "xlsm", "xls"],
        accept_multiple_files=True,
        key="uploads",
        on_change=_load_inputs,
        help="필수 열: " + ", ".join(EXPECTED_COLUMNS),
    )
    if LOCAL_MODE:
        st.caption("로컬 모드: 사용자가 지정한 폴더의 엑셀만 읽습니다.")
        default_input = str(ROOT / "input")
        folder = st.text_input("분석 대상 폴더 경로", value=st.session_state.get("folder", default_input), key="folder")
        if st.button("폴더에서 엑셀 불러오기", use_container_width=True):
            try:
                _load_inputs()
            except (OSError, ValueError) as exc:
                st.error(f"폴더를 읽을 수 없습니다: {exc}")
    else:
        st.info("클라우드 모드에서는 파일 업로드만 지원합니다. 사용자 PC 폴더에는 접근하지 않습니다.")

    st.divider()
    st.header("② 분석 기준")
    attainment_target = st.number_input("생산 달성률 목표 (%)", min_value=0.0, max_value=500.0, value=100.0, step=1.0)
    defect_limit = st.number_input("허용 불량률 (%)", min_value=0.0, max_value=100.0, value=2.0, step=0.1)


@st.cache_data(ttl=300)
def _github_files() -> list[dict[str, object]]:
    return list_github_repository_files()


st.subheader("GitHub 저장소 파일")
if st.button("파일 목록 새로고침", key="refresh_github_files"):
    _github_files.clear()
try:
    github_files = _github_files()
    if github_files:
        github_table = pd.DataFrame(github_files)
        github_table["크기"] = github_table["크기(bytes)"].map(
            lambda size: f"{size / 1024:.1f} KB" if size >= 1024 else f"{size} B"
        )
        st.dataframe(
            github_table[["파일", "크기", "다운로드"]],
            column_config={
                "다운로드": st.column_config.LinkColumn(
                    "파일 열기 / 다운로드",
                    display_text="열기 / 다운로드",
                )
            },
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("GitHub 저장소에 표시할 파일이 없습니다.")
except (OSError, TimeoutError, ValueError) as exc:
    st.error(f"GitHub 파일 목록을 불러오지 못했습니다: {exc}")

if st.button("GitHub 실습 엑셀 불러오기", type="primary"):
    try:
        with st.spinner("GitHub의 실습용 엑셀을 불러오고 있습니다..."):
            st.session_state["load_result"] = load_github_sample()
    except (OSError, TimeoutError, ValueError) as exc:
        st.error(f"GitHub 실습자료를 불러오지 못했습니다: {exc}")

load_result = st.session_state.get("load_result")
if load_result is None or load_result.data.empty:
    st.info("엑셀 파일을 업로드하거나 ‘GitHub 실습자료 불러오기’를 누르세요.")
    if load_result is not None and not load_result.issues.empty:
        st.subheader("데이터 검증 결과")
        st.dataframe(load_result.issues, use_container_width=True, hide_index=True)
    st.stop()

data = load_result.data
with st.sidebar:
    st.header("③ 분석 범위")
    first_date = data["일자"].min().date()
    last_date = data["일자"].max().date()
    selected_range = st.date_input("분석 기간", value=(first_date, last_date), min_value=first_date, max_value=last_date)
    selected_lines = st.multiselect("생산라인", sorted(data["생산라인"].unique().tolist()))
    selected_products = st.multiselect("제품", sorted(data["품목"].unique().tolist()))

if isinstance(selected_range, tuple) and len(selected_range) == 2:
    start_date, end_date = selected_range
else:
    start_date = end_date = selected_range if isinstance(selected_range, date) else first_date
filtered = apply_filters(data, start_date, end_date, selected_lines, selected_products)
if filtered.empty:
    st.warning("선택한 분석 기간·라인·제품에 해당하는 데이터가 없습니다. 필터를 조정해 주세요.")
    st.stop()

analysis = analyze(filtered, attainment_target, defect_limit)
summary = analysis["summary"]
opinions, actions = build_opinions(analysis)

st.subheader("분석 대상 파일")
file_table = pd.DataFrame(load_result.files)
st.dataframe(file_table, use_container_width=True, hide_index=True)
with st.expander("통합 데이터 미리보기"):
    st.dataframe(filtered, use_container_width=True, hide_index=True)

st.subheader("핵심 생산 KPI")
kpi_columns = st.columns(7)
kpis = [
    ("계획 생산수량", f"{summary['계획수량']:,.0f}"),
    ("실제 생산수량", f"{summary['생산수량']:,.0f}"),
    ("생산 달성률", f"{summary['달성률(%)']:.1f}%", "정상" if summary["목표달성"] else "목표 미달"),
    ("불량수량", f"{summary['불량수량']:,.0f}"),
    ("불량률", f"{summary['불량률(%)']:.2f}%", "기준 초과" if summary["불량률기준초과"] else "정상"),
    ("양품수량", f"{summary['양품수량']:,.0f}"),
    ("누적 정지시간", f"{summary['정지시간(분)']:,.0f}분"),
]
for column, item in zip(kpi_columns, kpis):
    column.metric(item[0], item[1], item[2] if len(item) > 2 else None)

st.subheader("생산 분석")
left, right = st.columns(2)
with left:
    daily = analysis["daily"]
    st.plotly_chart(px.line(daily, x="일자", y=["계획수량", "생산수량"], markers=True, title="일자별 계획 대비 실적"), use_container_width=True)
    st.plotly_chart(px.bar(analysis["lines"], x="생산라인", y=["계획수량", "생산수량"], barmode="group", title="생산라인별 계획 대비 실적"), use_container_width=True)
    st.plotly_chart(px.bar(analysis["products"], x="품목", y="생산수량", title="제품별 생산수량"), use_container_width=True)
with right:
    st.plotly_chart(px.bar(analysis["lines"], x="생산라인", y="불량률(%)", color="불량률초과", title="생산라인별 불량률"), use_container_width=True)
    st.plotly_chart(px.bar(analysis["products"], x="품목", y="불량률(%)", color="불량률초과", title="제품별 불량률"), use_container_width=True)
    st.plotly_chart(px.bar(analysis["lines"], x="생산라인", y="정지시간(분)", title="생산라인별 설비 정지시간"), use_container_width=True)

st.subheader("생산라인별 분석")
st.dataframe(analysis["lines"], use_container_width=True, hide_index=True)
st.subheader("제품별 분석")
st.dataframe(analysis["products"], use_container_width=True, hide_index=True)
st.subheader("자동 분석 의견 및 후속 조치")
for opinion in opinions:
    st.write(f"• {opinion}")
for action in actions:
    st.write(f"→ {action}")
st.subheader("데이터 검증 및 이상 항목")
if load_result.issues.empty:
    st.success("검증 과정에서 발견된 이상 항목이 없습니다.")
else:
    st.warning(f"검증 이슈 {len(load_result.issues):,}건")
    st.dataframe(load_result.issues, use_container_width=True, hide_index=True)

st.subheader("보고서 생성 및 다운로드")
col_word, col_excel = st.columns(2)
if col_word.button("Word 보고서 생성", type="primary", use_container_width=True):
    try:
        word_path = unique_output_path(ROOT / "output", "생산실적_분석보고서", ".docx")
        generate_word_report(analysis, load_result.issues, word_path, TEMPLATE)
        st.session_state["word_bytes"] = word_path.read_bytes()
        st.session_state["word_name"] = word_path.name
        st.session_state["word_saved_path"] = str(word_path) if LOCAL_MODE else ""
    except Exception as exc:
        st.error(f"Word 보고서 생성 중 오류가 발생했습니다: {exc}")
if col_excel.button("Excel 분석 자료 생성", use_container_width=True):
    try:
        excel_path = unique_output_path(ROOT / "output", "생산실적_분석자료", ".xlsx")
        generate_excel_report(analysis, load_result.issues, excel_path, load_result.files)
        st.session_state["excel_bytes"] = excel_path.read_bytes()
        st.session_state["excel_name"] = excel_path.name
        st.session_state["excel_saved_path"] = str(excel_path) if LOCAL_MODE else ""
    except Exception as exc:
        st.error(f"Excel 분석 자료 생성 중 오류가 발생했습니다: {exc}")

with col_word:
    if st.session_state.get("word_bytes"):
        st.download_button("Word 파일 다운로드", st.session_state["word_bytes"], st.session_state["word_name"], "application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        if st.session_state.get("word_saved_path"):
            st.caption(f"로컬 저장 위치: {st.session_state['word_saved_path']}")
with col_excel:
    if st.session_state.get("excel_bytes"):
        st.download_button("Excel 파일 다운로드", st.session_state["excel_bytes"], st.session_state["excel_name"], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        if st.session_state.get("excel_saved_path"):
            st.caption(f"로컬 저장 위치: {st.session_state['excel_saved_path']}")
