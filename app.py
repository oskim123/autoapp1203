"""제조기업 생산실적 분석 및 업무 보고서 자동화 Streamlit 웹앱."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

from src.analyzer import AnalysisResult, AnalysisThresholds, analyze_production
from src.charts import (
    build_daily_trend_chart,
    build_item_defect_chart,
    build_item_production_chart,
    build_line_defect_chart,
    build_line_downtime_chart,
    build_line_plan_actual_chart,
)
from src.config import (
    DEFAULT_INPUT_DIR,
    DEFAULT_MAX_DEFECT_RATE,
    DEFAULT_OUTPUT_DIR,
    DEFAULT_TARGET_ACHIEVEMENT,
    STATUS_CRITICAL,
    STATUS_NORMAL,
    STATUS_WARNING,
    is_cloud_environment,
)
from src.data_loader import LoadedDataset, load_from_folder, load_from_uploaded_files
from src.excel_report import generate_excel_report_bytes
from src.insights import AnalysisInsights, generate_insights
from src.pipeline import build_unique_output_path
from src.word_report import generate_word_report_bytes

st.set_page_config(
    page_title="생산실적 분석 및 보고서 자동화 시스템",
    page_icon=":material/factory:",
    layout="wide",
)

CLOUD_MODE = is_cloud_environment()


def _status_badge(status: str) -> str:
    if status == STATUS_NORMAL:
        return f":green-badge[:material/check_circle: {status}]"
    if status == STATUS_WARNING:
        return f":orange-badge[:material/warning: {status}]"
    return f":red-badge[:material/error: {status}]"


@st.cache_data(show_spinner=False)
def _cached_load_uploaded(
    file_payloads: tuple[tuple[str, bytes], ...],
    deduplicate: bool,
) -> LoadedDataset:
    return load_from_uploaded_files(file_payloads, deduplicate=deduplicate)


@st.cache_data(show_spinner=False)
def _cached_build_reports(
    filtered_df: pd.DataFrame,
    target_achievement: float,
    max_defect_rate: float,
    selected_lines: tuple[str, ...],
    selected_items: tuple[str, ...],
    issues_tuple: tuple[tuple[str, int | None, str, str, str], ...],
    file_statuses_tuple: tuple[tuple[str, str, str, int, int, int, int, str], ...],
) -> tuple[bytes, bytes]:
    """현재 필터 조건에 맞춰 Word/Excel 보고서 바이트를 캐시 생성합니다."""
    from src.data_loader import FileLoadStatus, ValidationIssue

    thresholds = AnalysisThresholds(
        target_achievement=target_achievement,
        max_defect_rate=max_defect_rate,
    )
    date_range = None
    if not filtered_df.empty:
        date_range = (
            filtered_df["일자"].min().date(),
            filtered_df["일자"].max().date(),
        )
    result = analyze_production(
        filtered_df,
        thresholds=thresholds,
        date_range=date_range,
        lines=list(selected_lines),
        items=list(selected_items),
    )
    issues = [
        ValidationIssue(
            file_name=fn,
            row_number=rn,
            issue_type=it,
            severity=sv,
            detail=dt,
        )
        for fn, rn, it, sv, dt in issues_tuple
    ]
    statuses = [
        FileLoadStatus(
            file_name=fn,
            sheet_name=sn,
            status=stt,
            total_rows=tr,
            valid_rows=vr,
            error_rows=er,
            duplicate_rows=dr,
            message=msg,
        )
        for fn, sn, stt, tr, vr, er, dr, msg in file_statuses_tuple
    ]
    dummy_dataset = LoadedDataset(
        df=filtered_df,
        raw_preview_df=filtered_df,
        file_statuses=statuses,
        issues=issues,
    )
    insights = generate_insights(result, validation_issues=issues)
    now_dt = datetime.now()
    word_bytes = generate_word_report_bytes(
        result, insights, validation_issues=issues, generated_at=now_dt
    )
    excel_bytes = generate_excel_report_bytes(
        result, insights, dataset=dummy_dataset, generated_at=now_dt
    )
    return word_bytes, excel_bytes


def _save_to_local_output(payload: bytes, prefix: str, extension: str) -> Path:
    path = build_unique_output_path(DEFAULT_OUTPUT_DIR, prefix, extension)
    path.write_bytes(payload)
    return path


def _render_kpi_cards(result: AnalysisResult) -> None:
    kpi = result.kpi
    daily = result.daily_summary

    plan_spark = daily["계획수량"].tolist() if not daily.empty else None
    actual_spark = daily["생산수량"].tolist() if not daily.empty else None
    defect_spark = daily["불량수량"].tolist() if not daily.empty else None
    downtime_spark = daily["정지시간(분)"].tolist() if not daily.empty else None

    ach_delta = round(kpi.achievement_rate - kpi.target_achievement, 2)
    def_delta = round(kpi.defect_rate - kpi.max_defect_rate, 2)

    grid = st.grid("auto", min_column_width=185, gap="small")
    grid.metric(
        "계획 생산수량",
        f"{kpi.total_plan:,.0f} 개",
        delta=f"가동 {kpi.operating_days}일",
        delta_color="off",
        border=True,
        height="stretch",
        chart_data=plan_spark,
        chart_type="bar",
    )
    grid.metric(
        "실제 생산수량",
        f"{kpi.total_actual:,.0f} 개",
        delta=f"{kpi.total_actual - kpi.total_plan:+,.0f} 개 (계획 대비)",
        delta_color="normal",
        border=True,
        height="stretch",
        chart_data=actual_spark,
        chart_type="area",
    )
    grid.metric(
        "생산 달성률",
        f"{kpi.achievement_rate:.2f}%",
        delta=f"{ach_delta:+.2f}%p ({'목표 달성' if kpi.is_achievement_met else '목표 미달'})",
        delta_color="normal",
        border=True,
        height="stretch",
        help=f"산식: (실제 생산수량 합계 / 계획수량 합계) × 100 | 목표: {kpi.target_achievement:.1f}% 이상",
    )
    grid.metric(
        "양품수량",
        f"{kpi.total_good:,.0f} 개",
        delta=f"양품률 {kpi.good_rate:.2f}%",
        delta_color="off",
        border=True,
        height="stretch",
    )
    grid.metric(
        "불량수량",
        f"{kpi.total_defect:,.0f} 개",
        delta=f"총 {kpi.record_count}건 기준",
        delta_color="off",
        border=True,
        height="stretch",
        chart_data=defect_spark,
        chart_type="bar",
    )
    grid.metric(
        "불량률",
        f"{kpi.defect_rate:.2f}%",
        delta=f"{def_delta:+.2f}%p ({'기준 적합' if kpi.is_defect_met else '기준 초과'})",
        delta_color="inverse",
        border=True,
        height="stretch",
        help=f"산식: (불량수량 합계 / 실제 생산수량 합계) × 100 | 허용: {kpi.max_defect_rate:.2f}% 이하",
    )
    grid.metric(
        "누적 설비 정지시간",
        f"{kpi.total_downtime_min:,.0f} 분",
        delta=f"환산 {kpi.total_downtime_hr:.1f} 시간",
        delta_color="off",
        border=True,
        height="stretch",
        chart_data=downtime_spark,
        chart_type="line",
    )


def _render_dashboard_charts(result: AnalysisResult) -> None:
    with st.container(border=True):
        st.subheader("일자별 생산실적 추이", anchor=False)
        st.caption("계획수량과 실제 생산수량 추이 및 목표 달성률 기준선을 확인합니다.")
        st.plotly_chart(
            build_daily_trend_chart(result),
            width="stretch",
            key="chart_daily_trend",
            alt="일자별 계획수량, 실제 생산수량 및 생산 달성률 추이 차트",
        )

    col_l, col_r = st.columns(2)
    with col_l:
        with st.container(border=True):
            st.subheader("생산라인별 계획 대비 실적", anchor=False)
            st.plotly_chart(
                build_line_plan_actual_chart(result),
                width="stretch",
                key="chart_line_plan_actual",
                alt="생산라인별 계획수량 대비 실제 생산수량 및 달성률 비교 막대 차트",
            )
    with col_r:
        with st.container(border=True):
            st.subheader("생산라인별 불량률 비교", anchor=False)
            st.plotly_chart(
                build_line_defect_chart(result),
                width="stretch",
                key="chart_line_defect",
                alt="생산라인별 불량률 및 허용 불량률 기준선 비교 차트",
            )

    col_p1, col_p2 = st.columns(2)
    with col_p1:
        with st.container(border=True):
            st.subheader("제품별 생산수량 비교", anchor=False)
            st.plotly_chart(
                build_item_production_chart(result),
                width="stretch",
                key="chart_item_production",
                alt="제품별 계획수량, 양품수량, 불량수량 비교 막대 차트",
            )
    with col_p2:
        with st.container(border=True):
            st.subheader("제품별 불량률 비교", anchor=False)
            st.plotly_chart(
                build_item_defect_chart(result),
                width="stretch",
                key="chart_item_defect",
                alt="제품별 불량률 및 허용 불량률 기준선 비교 차트",
            )

    with st.container(border=True):
        st.subheader("생산라인별 설비 정지시간 비교", anchor=False)
        st.plotly_chart(
            build_line_downtime_chart(result),
            width="stretch",
            key="chart_line_downtime",
            alt="생산라인별 누적 설비 정지시간 및 평균 정지시간 비교 차트",
        )


def _summary_column_config(first_col_label: str) -> dict[str, Any]:
    return {
        first_col_label: st.column_config.TextColumn(first_col_label, pinned=True),
        "건수": st.column_config.NumberColumn("건수", format="%d"),
        "계획수량": st.column_config.NumberColumn("계획수량", format="%,.0f"),
        "생산수량": st.column_config.NumberColumn("생산수량", format="%,.0f"),
        "양품수량": st.column_config.NumberColumn("양품수량", format="%,.0f"),
        "불량수량": st.column_config.NumberColumn("불량수량", format="%,.0f"),
        "정지시간(분)": st.column_config.NumberColumn("정지시간(분)", format="%,.0f"),
        "달성률(%)": st.column_config.NumberColumn("달성률(%)", format="%.2f%%"),
        "불량률(%)": st.column_config.NumberColumn("불량률(%)", format="%.2f%%"),
    }


def _render_analysis_tables(result: AnalysisResult) -> None:
    st.subheader("목표 미달 및 불량률 초과 자동 추출 항목", anchor=False)
    col_a, col_b = st.columns(2)
    with col_a:
        with st.container(border=True):
            st.markdown(f"**목표 달성률 미달 ({result.thresholds.target_achievement:.1f}% 미만)**")
            if result.underachieved_lines.empty and result.underachieved_items.empty:
                st.success("달성률 기준 미달 생산라인 및 품목이 없습니다.", icon=":material/check_circle:")
            else:
                if not result.underachieved_lines.empty:
                    st.caption("생산라인 기준 미달")
                    st.dataframe(
                        result.underachieved_lines,
                        column_config=_summary_column_config("생산라인"),
                        hide_index=True,
                        alt="목표 달성률 미달 생산라인 목록",
                    )
                if not result.underachieved_items.empty:
                    st.caption("품목 기준 미달")
                    st.dataframe(
                        result.underachieved_items,
                        column_config=_summary_column_config("품목"),
                        hide_index=True,
                        alt="목표 달성률 미달 품목 목록",
                    )
    with col_b:
        with st.container(border=True):
            st.markdown(f"**허용 불량률 초과 ({result.thresholds.max_defect_rate:.2f}% 초과)**")
            if result.excess_defect_lines.empty and result.excess_defect_items.empty:
                st.success("허용 불량률 기준 초과 생산라인 및 품목이 없습니다.", icon=":material/check_circle:")
            else:
                if not result.excess_defect_lines.empty:
                    st.caption("생산라인 불량률 초과")
                    st.dataframe(
                        result.excess_defect_lines,
                        column_config=_summary_column_config("생산라인"),
                        hide_index=True,
                        alt="허용 불량률 초과 생산라인 목록",
                    )
                if not result.excess_defect_items.empty:
                    st.caption("품목 불량률 초과")
                    st.dataframe(
                        result.excess_defect_items,
                        column_config=_summary_column_config("품목"),
                        hide_index=True,
                        alt="허용 불량률 초과 품목 목록",
                    )

    with st.container(border=True):
        st.subheader("생산라인별 집계표", anchor=False)
        st.dataframe(
            result.line_summary,
            column_config=_summary_column_config("생산라인"),
            hide_index=True,
            alt="생산라인별 계획, 생산, 양품, 불량, 달성률, 불량률 집계표",
        )

    with st.container(border=True):
        st.subheader("제품별 집계표", anchor=False)
        st.dataframe(
            result.item_summary,
            column_config=_summary_column_config("품목"),
            hide_index=True,
            alt="제품별 계획, 생산, 양품, 불량, 달성률, 불량률 집계표",
        )

    with st.container(border=True):
        st.subheader("일자별 추이 집계표", anchor=False)
        daily_disp = result.daily_summary.copy()
        if not daily_disp.empty:
            daily_disp["일자"] = daily_disp["일자"].dt.strftime("%Y-%m-%d")
        st.dataframe(
            daily_disp,
            column_config=_summary_column_config("일자"),
            hide_index=True,
            alt="일자별 생산실적 및 달성률, 불량률 집계표",
        )


def _render_insights_view(insights: AnalysisInsights) -> None:
    st.info(insights.overall_summary, title="전체 생산실적 종합 의견", icon=":material/analytics:")

    c1, c2 = st.columns(2)
    with c1:
        with st.container(border=True):
            st.markdown("**목표 달성 여부 및 우수 라인**")
            st.write(insights.achievement_assessment)
            st.write(insights.top_lines_text)
    with c2:
        with st.container(border=True):
            st.markdown("**불량률 판정 및 집중 관리 라인**")
            st.write(insights.defect_assessment)
            st.write(insights.focus_lines_text)

    with st.container(border=True):
        st.markdown("**품목 및 설비 정지시간 요약**")
        st.write(insights.product_and_downtime_text)

    col_f, col_u = st.columns(2)
    with col_f:
        with st.container(border=True):
            st.markdown("**주요 확인 사항 (데이터 관측 사실)**")
            for item in insights.key_findings:
                st.markdown(f"- {item}")
    with col_u:
        with st.container(border=True):
            st.markdown("**추가 확인 필요 사항 (원인 임의 단정 금지)**")
            for item in insights.unconfirmed_checks:
                st.markdown(f"- {item}")

    with st.container(border=True):
        st.markdown("**후속 조치 및 개선방안 제안**")
        for idx, item in enumerate(insights.action_items, start=1):
            st.markdown(f"{idx}. {item}")
        st.caption(insights.methodology_note)


def _render_data_validation_view(dataset: LoadedDataset, result: AnalysisResult) -> None:
    with st.container(border=True):
        st.subheader("분석 대상 파일 적재 현황", anchor=False)
        st.dataframe(
            dataset.file_statuses_to_dataframe(),
            hide_index=True,
            alt="분석 대상 엑셀 파일별 적재 및 검증 상태 요약표",
        )

    with st.container(border=True):
        st.subheader("데이터 품질 검증 상세 (누락 · 형식 오류 · 중복 · 비정상 수량)", anchor=False)
        issues_df = dataset.issues_to_dataframe()
        if issues_df.empty:
            st.success("검출된 데이터 오류나 이상 항목이 없습니다.", icon=":material/verified:")
        else:
            st.dataframe(
                issues_df,
                hide_index=True,
                alt="데이터 검증 단계에서 검출된 오류 및 주의 항목 상세표",
            )

    with st.container(border=True):
        st.subheader("필터 적용 통합 데이터 미리보기", anchor=False)
        preview_df = result.filtered_df.copy()
        if not preview_df.empty:
            preview_df["일자"] = preview_df["일자"].dt.strftime("%Y-%m-%d")
        st.dataframe(
            preview_df,
            hide_index=True,
            alt="현재 필터 조건이 반영된 통합 생산실적 원본 데이터 미리보기",
        )


def _render_report_export_bar(
    dataset: LoadedDataset,
    result: AnalysisResult,
    thresholds: AnalysisThresholds,
    auto_save_local: bool,
) -> None:
    with st.container(border=True):
        with st.container(horizontal=True, vertical_alignment="center"):
            with st.container(gap=None):
                st.markdown("**업무 보고서 및 분석 자료 자동 생성**")
                st.caption(
                    f"현재 필터 조건({result.kpi.date_start} ~ {result.kpi.date_end}, "
                    f"{result.kpi.record_count}건, 목표 {thresholds.target_achievement:.1f}%, "
                    f"허용 불량률 {thresholds.max_defect_rate:.2f}%)이 Word와 Excel에 동일하게 반영됩니다."
                )

        if result.is_empty:
            st.warning(
                "필터 결과가 0건이므로 보고서를 생성할 수 없습니다. 필터 조건을 조정해 주세요.",
                title="보고서 생성 불가",
            )
            return

        issues_tuple = tuple(
            (i.file_name, i.row_number, i.issue_type, i.severity, i.detail)
            for i in dataset.issues
        )
        statuses_tuple = tuple(
            (
                s.file_name,
                s.sheet_name,
                s.status,
                s.total_rows,
                s.valid_rows,
                s.error_rows,
                s.duplicate_rows,
                s.message,
            )
            for s in dataset.file_statuses
        )

        word_bytes, excel_bytes = _cached_build_reports(
            result.filtered_df,
            thresholds.target_achievement,
            thresholds.max_defect_rate,
            tuple(result.selected_lines),
            tuple(result.selected_items),
            issues_tuple,
            statuses_tuple,
        )

        ts_tag = datetime.now().strftime("%Y%m%d_%H%M%S")
        word_name = f"생산실적_분석보고서_{ts_tag}.docx"
        excel_name = f"생산실적_분석자료_{ts_tag}.xlsx"

        def _on_download_word() -> None:
            if not CLOUD_MODE and auto_save_local:
                saved = _save_to_local_output(word_bytes, "생산실적_분석보고서", ".docx")
                st.session_state["last_saved_msg"] = f"로컬 저장 완료: {saved}"

        def _on_download_excel() -> None:
            if not CLOUD_MODE and auto_save_local:
                saved = _save_to_local_output(excel_bytes, "생산실적_분석자료", ".xlsx")
                st.session_state["last_saved_msg"] = f"로컬 저장 완료: {saved}"

        cols = st.columns(3 if not CLOUD_MODE else 2)
        with cols[0]:
            st.download_button(
                "Word 보고서 다운로드 (.docx)",
                data=word_bytes,
                file_name=word_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                icon=":material/description:",
                width="stretch",
                key="btn_download_word",
                on_click=_on_download_word,
            )
        with cols[1]:
            st.download_button(
                "Excel 분석 자료 다운로드 (.xlsx)",
                data=excel_bytes,
                file_name=excel_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                icon=":material/table_view:",
                width="stretch",
                key="btn_download_excel",
                on_click=_on_download_excel,
            )
        if not CLOUD_MODE:
            with cols[2]:
                if st.button(
                    "output 폴더에 일괄 저장",
                    icon=":material/save:",
                    width="stretch",
                    key="btn_save_local_both",
                ):
                    w_path = _save_to_local_output(word_bytes, "생산실적_분석보고서", ".docx")
                    e_path = _save_to_local_output(excel_bytes, "생산실적_분석자료", ".xlsx")
                    st.session_state["last_saved_msg"] = (
                        f"로컬 output 폴더에 저장되었습니다: `{w_path.name}`, `{e_path.name}`"
                    )

        if st.session_state.get("last_saved_msg"):
            st.success(st.session_state["last_saved_msg"], icon=":material/folder_open:")


def main() -> None:
    st.session_state.setdefault("last_saved_msg", "")

    # ------------------------------------------------------------------
    # 사이드바: 데이터 입력 및 분석 조건
    # ------------------------------------------------------------------
    dataset: LoadedDataset | None = None
    auto_save_local = True

    with st.sidebar:
        st.header("데이터 입력 및 분석 설정", anchor=False)
        env_badge = (
            ":blue-badge[:material/cloud: 클라우드 실행 모드]"
            if CLOUD_MODE
            else ":green-badge[:material/computer: 로컬 실행 모드]"
        )
        st.markdown(env_badge)

        if CLOUD_MODE:
            st.caption(
                "클라우드 배포 환경에서는 보안상 서버 로컬 폴더 접근이 제한되며, "
                "파일 업로드 및 다운로드 방식으로 동작합니다."
            )
            input_mode = "파일 업로드"
        else:
            input_mode = st.segmented_control(
                "데이터 입력 방식",
                options=["로컬 폴더 지정", "파일 업로드"],
                default="로컬 폴더 지정",
                required=True,
                key="input_mode",
            )

        deduplicate = st.checkbox(
            "완전 중복 행 자동 제거",
            value=True,
            key="deduplicate_rows",
            help="모든 열 값이 완전히 동일한 중복 행을 1건만 남기고 자동 제거합니다.",
        )

        if input_mode == "로컬 폴더 지정" and not CLOUD_MODE:
            folder_input = st.text_input(
                "분석 대상 폴더 경로",
                value=str(DEFAULT_INPUT_DIR),
                key="local_folder_path",
                help="예: input 또는 C:\\data\\production",
            )
            auto_save_local = st.checkbox(
                "다운로드 시 output 폴더 자동 저장",
                value=True,
                key="auto_save_local",
                help="기존 파일과 겹치지 않도록 날짜·시간을 붙여 output 폴더에 저장합니다.",
            )
            if folder_input.strip():
                try:
                    with st.spinner("폴더 내 엑셀 파일을 탐색하고 검증하는 중입니다..."):
                        dataset = load_from_folder(
                            Path(folder_input.strip()), deduplicate=deduplicate
                        )
                except (FileNotFoundError, NotADirectoryError) as exc:
                    st.error(str(exc), title="폴더 경로 오류")
                except Exception as exc:
                    st.error(f"폴더 데이터 처리 중 오류가 발생했습니다: {exc}", title="데이터 로드 오류")
            else:
                st.warning("분석 대상 폴더 경로를 입력해 주세요.", title="경로 필요")
        else:
            uploaded_files = st.file_uploader(
                "생산실적 엑셀 파일 업로드 (다중 선택 가능)",
                type=["xlsx", "xlsm"],
                accept_multiple_files=True,
                key="excel_uploader",
            )
            if not CLOUD_MODE:
                auto_save_local = st.checkbox(
                    "다운로드 시 output 폴더 자동 저장",
                    value=True,
                    key="auto_save_local_upload",
                )
            if uploaded_files:
                payloads = tuple((f.name, f.getvalue()) for f in uploaded_files)
                with st.spinner("업로드된 엑셀 파일을 통합·검증하는 중입니다..."):
                    dataset = _cached_load_uploaded(payloads, deduplicate=deduplicate)

        st.divider()
        st.subheader("분석 필터 및 판정 기준", anchor=False)

        target_achievement = st.number_input(
            "생산 달성률 목표 기준(%)",
            min_value=0.0,
            max_value=200.0,
            value=DEFAULT_TARGET_ACHIEVEMENT,
            step=0.5,
            format="%.1f",
            key="target_achievement",
        )
        max_defect_rate = st.number_input(
            "불량률 허용 기준(%)",
            min_value=0.0,
            max_value=100.0,
            value=DEFAULT_MAX_DEFECT_RATE,
            step=0.1,
            format="%.2f",
            key="max_defect_rate",
        )

        selected_date_range: tuple[Any, Any] | None = None
        selected_lines: list[str] = []
        selected_items: list[str] = []

        if dataset is not None and dataset.has_valid_data:
            min_d = dataset.df["일자"].min().date()
            max_d = dataset.df["일자"].max().date()
            date_val = st.date_input(
                "분석 기간",
                value=(min_d, max_d),
                min_value=min_d,
                max_value=max_d,
                key="filter_date_range",
            )
            if isinstance(date_val, tuple) and len(date_val) == 2:
                selected_date_range = date_val
            elif isinstance(date_val, tuple) and len(date_val) == 1:
                selected_date_range = (date_val[0], date_val[0])
            else:
                selected_date_range = (date_val, date_val)

            all_lines = sorted(dataset.df["생산라인"].unique().tolist())
            selected_lines = st.multiselect(
                "생산라인",
                options=all_lines,
                default=all_lines,
                key="filter_lines",
                placeholder="생산라인 선택 (미선택 시 전체)",
            )

            all_items = sorted(dataset.df["품목"].unique().tolist())
            selected_items = st.multiselect(
                "품목",
                options=all_items,
                default=all_items,
                key="filter_items",
                placeholder="품목 선택 (미선택 시 전체)",
            )

    # ------------------------------------------------------------------
    # 메인 헤더
    # ------------------------------------------------------------------
    st.title("제조 생산실적 분석 및 업무 보고서 자동화", anchor=False)

    if dataset is None:
        st.info(
            "좌측 사이드바에서 생산실적 엑셀 파일을 업로드하거나(또는 로컬 폴더 경로를 지정해) "
            "데이터를 불러오시면 KPI 대시보드, 규칙 기반 분석 의견, Word·Excel 보고서가 자동 생성됩니다.",
            title="데이터 입력 대기 중",
            icon=":material/upload_file:",
        )
        with st.container(border=True):
            st.markdown("**표준 입력 엑셀 열 구조 안내**")
            st.caption(
                "필수 열: `일자`, `생산라인`, `품목`, `계획수량`, `생산수량`, `불량수량`, `정지시간(분)`"
            )
        return

    if not dataset.has_valid_data:
        st.error(
            "유효한 생산실적 데이터를 불러오지 못했습니다. 아래 파일 검증 결과를 확인해 주세요.",
            title="데이터 적재 실패",
        )
        _render_data_validation_view(
            dataset,
            analyze_production(dataset.df, thresholds=AnalysisThresholds(target_achievement, max_defect_rate)),
        )
        return

    thresholds = AnalysisThresholds(
        target_achievement=float(target_achievement),
        max_defect_rate=float(max_defect_rate),
    )
    result = analyze_production(
        dataset.df,
        thresholds=thresholds,
        date_range=selected_date_range,
        lines=selected_lines,
        items=selected_items,
    )
    insights = generate_insights(result, validation_issues=dataset.issues)

    # 상단 요약 및 상태 배지
    with st.container(horizontal=True, vertical_alignment="center"):
        st.markdown(f"종합 판정: {_status_badge(result.kpi.overall_status)}")
        st.caption(
            f"분석기간: {result.kpi.date_start} ~ {result.kpi.date_end} | "
            f"정상 데이터: {result.kpi.record_count}건 (전체 적재 {dataset.valid_rows}건) | "
            f"목표 달성률 ≥ {thresholds.target_achievement:.1f}% | 허용 불량률 ≤ {thresholds.max_defect_rate:.2f}%"
        )

    # 데이터 검증 경고 배너 (오류/주의 건이 있는 경우)
    err_cnt = sum(1 for i in dataset.issues if i.severity == "오류")
    warn_cnt = sum(1 for i in dataset.issues if i.severity != "오류")
    if err_cnt > 0:
        st.warning(
            f"입력 데이터 검증 중 오류 {err_cnt}건(집계 제외) 및 주의 {warn_cnt}건이 확인되었습니다. "
            "'데이터 검증 · 미리보기' 화면에서 상세 내역을 확인하세요.",
            title="데이터 이상 항목 감지",
            icon=":material/warning:",
        )
    elif warn_cnt > 0:
        st.info(
            f"데이터 검증 중 주의 사항 {warn_cnt}건(중복 제거 등)이 처리되었습니다.",
            title="데이터 검증 안내",
            icon=":material/info:",
        )

    # KPI 카드 7종
    _render_kpi_cards(result)

    # 보고서 생성 및 다운로드 바
    _render_report_export_bar(dataset, result, thresholds, auto_save_local)

    # 메인 콘텐츠 뷰 전환
    active_view = st.segmented_control(
        "분석 화면 선택",
        options=[
            ":material/bar_chart: 시각화 대시보드",
            ":material/table_chart: 상세 분석표 · 이상 항목",
            ":material/article: 자동 분석 의견",
            ":material/fact_check: 데이터 검증 · 미리보기",
        ],
        default=":material/bar_chart: 시각화 대시보드",
        required=True,
        key="main_view_selector",
        label_visibility="collapsed",
    )

    if active_view == ":material/bar_chart: 시각화 대시보드":
        if result.is_empty:
            st.warning("선택한 필터 조건에 해당하는 데이터가 없습니다.", title="데이터 없음")
        else:
            _render_dashboard_charts(result)
    elif active_view == ":material/table_chart: 상세 분석표 · 이상 항목":
        _render_analysis_tables(result)
    elif active_view == ":material/article: 자동 분석 의견":
        _render_insights_view(insights)
    else:
        _render_data_validation_view(dataset, result)


main()
