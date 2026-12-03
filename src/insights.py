"""규칙 기반 생산실적 자동 분석 의견 생성 모듈 (외부 AI API 미사용)."""

from __future__ import annotations

from dataclasses import dataclass, field

from src.analyzer import AnalysisResult
from src.config import STATUS_CRITICAL, STATUS_NORMAL, STATUS_WARNING
from src.data_loader import ValidationIssue


@dataclass
class AnalysisInsights:
    """규칙 기반 분석 의견 및 후속 조치 구조체."""

    overall_summary: str
    achievement_assessment: str
    defect_assessment: str
    top_lines_text: str
    focus_lines_text: str
    product_and_downtime_text: str
    key_findings: list[str] = field(default_factory=list)
    unconfirmed_checks: list[str] = field(default_factory=list)
    action_items: list[str] = field(default_factory=list)
    full_narrative: str = ""
    methodology_note: str = ""


def _fmt_int(val: float) -> str:
    return f"{val:,.0f}"


def generate_insights(
    result: AnalysisResult,
    validation_issues: list[ValidationIssue] | None = None,
) -> AnalysisInsights:
    """분석 결과와 검증 이슈를 바탕으로 규칙 기반 업무 보고 의견을 작성합니다."""
    issues = validation_issues or []
    methodology_note = (
        "산정 기준: 생산 달성률 = (실제 생산수량 합계 / 계획수량 합계) × 100, "
        "불량률 = (불량수량 합계 / 실제 생산수량 합계) × 100, "
        "양품수량 = 실제 생산수량 - 불량수량 (실제 생산수량은 불량 포함 기준, 분모 0은 0.00% 처리). "
        "데이터에 기록되지 않은 현장·설비·자재·작업자 원인은 단정하지 않고 추가 확인 사항으로 구분했습니다."
    )

    if result.is_empty:
        msg = "선택한 필터 조건에 해당하는 생산실적 데이터가 없어 분석 의견을 생성할 수 없습니다."
        return AnalysisInsights(
            overall_summary=msg,
            achievement_assessment="필터 조건(기간·생산라인·품목)을 다시 선택해 주세요.",
            defect_assessment="-",
            top_lines_text="-",
            focus_lines_text="-",
            product_and_downtime_text="-",
            key_findings=[msg],
            unconfirmed_checks=["선택된 조건에 해당하는 원본 실적 데이터 존재 여부 확인 필요"],
            action_items=["사이드바 필터를 초기화하거나 데이터 파일을 다시 불러오십시오."],
            full_narrative=msg,
            methodology_note=methodology_note,
        )

    kpi = result.kpi
    th = result.thresholds
    line_df = result.line_summary
    item_df = result.item_summary
    daily_df = result.daily_summary

    # 1. 목표 달성 여부 및 불량률 기준 판정 문장
    ach_gap = round(kpi.achievement_rate - th.target_achievement, 2)
    def_gap = round(kpi.defect_rate - th.max_defect_rate, 2)

    if kpi.is_achievement_met:
        ach_status_word = "목표 달성"
        ach_detail = (
            f"목표 기준({th.target_achievement:.1f}%) 대비 {ach_gap:+.2f}%p 상회하여 "
            f"생산계획 목표를 달성했습니다."
        )
    else:
        ach_status_word = "목표 미달"
        ach_detail = (
            f"목표 기준({th.target_achievement:.1f}%) 대비 {abs(ach_gap):.2f}%p 미달하여 "
            f"계획 대비 생산 차질({_fmt_int(max(0.0, kpi.total_plan - kpi.total_actual))}개 부족)이 발생했습니다."
        )

    if kpi.is_defect_met:
        def_status_word = "기준 충족"
        def_detail = (
            f"허용 기준({th.max_defect_rate:.2f}%) 이내로 관리되고 있습니다"
            f"(여유폭 {abs(def_gap):.2f}%p)."
        )
    else:
        def_status_word = "기준 초과"
        def_detail = (
            f"허용 기준({th.max_defect_rate:.2f}%)을 {def_gap:.2f}%p 초과하여 "
            f"품질 손실 관리가 필요합니다."
        )

    achievement_assessment = (
        f"[{ach_status_word}] 전체 계획 {_fmt_int(kpi.total_plan)}개 대비 "
        f"실제 생산 {_fmt_int(kpi.total_actual)}개(달성률 {kpi.achievement_rate:.2f}%)로 {ach_detail}"
    )
    defect_assessment = (
        f"[{def_status_word}] 전체 불량 {_fmt_int(kpi.total_defect)}개(불량률 {kpi.defect_rate:.2f}%), "
        f"양품 {_fmt_int(kpi.total_good)}개(양품률 {kpi.good_rate:.2f}%)로 {def_detail}"
    )

    # 2. 전체 종합 의견
    overall_summary = (
        f"분석 기간({kpi.date_start} ~ {kpi.date_end}, 가동 {kpi.operating_days}일, 총 {kpi.record_count}건) 동안 "
        f"계획수량 {_fmt_int(kpi.total_plan)}개 대비 실제 생산 {_fmt_int(kpi.total_actual)}개"
        f"(달성률 {kpi.achievement_rate:.2f}%), 양품수량 {_fmt_int(kpi.total_good)}개, "
        f"불량수량 {_fmt_int(kpi.total_defect)}개(불량률 {kpi.defect_rate:.2f}%), "
        f"누적 설비 정지시간 {_fmt_int(kpi.total_downtime_min)}분({kpi.total_downtime_hr:.1f}시간)을 기록했습니다. "
        f"설정 기준(달성률 {th.target_achievement:.1f}% 이상, 불량률 {th.max_defect_rate:.2f}% 이하) 기준 "
        f"전체 종합 상태는 '{kpi.overall_status}'입니다."
    )

    # 3. 우수 생산라인 vs 집중 관리 필요 생산라인
    normal_lines = line_df.loc[line_df["상태"] == STATUS_NORMAL].copy()
    if not normal_lines.empty:
        normal_sorted = normal_lines.sort_values(
            by=["달성률(%)", "불량률(%)"], ascending=[False, True]
        )
        top_desc = [
            (
                f"{r['생산라인']}(달성률 {r['달성률(%)']:.2f}%, 불량률 {r['불량률(%)']:.2f}%, "
                f"양품 {_fmt_int(r['양품수량'])}개, 정지 {_fmt_int(r['정지시간(분)'])}분)"
            )
            for _, r in normal_sorted.iterrows()
        ]
        top_lines_text = (
            f"목표 달성률 및 허용 불량률 기준을 모두 충족한 우수·안정 라인은 {', '.join(top_desc)}입니다."
        )
    else:
        best_row = line_df.sort_values(
            by=["달성률(%)", "불량률(%)"], ascending=[False, True]
        ).iloc[0]
        top_lines_text = (
            f"설정된 두 기준을 동시에 충족한 라인은 없으며, 상대적으로 실적이 양호한 라인은 "
            f"{best_row['생산라인']}(달성률 {best_row['달성률(%)']:.2f}%, 불량률 {best_row['불량률(%)']:.2f}%)입니다."
        )

    problem_lines = line_df.loc[line_df["상태"] != STATUS_NORMAL].copy()
    if not problem_lines.empty:
        problem_sorted = problem_lines.sort_values(
            by=["불량률(%)", "달성률(%)"], ascending=[False, True]
        )
        focus_parts: list[str] = []
        for _, r in problem_sorted.iterrows():
            reasons: list[str] = []
            if r["달성률(%)"] < th.target_achievement:
                reasons.append(
                    f"달성률 {r['달성률(%)']:.2f}%(목표 대비 {r['달성률(%)'] - th.target_achievement:.2f}%p)"
                )
            if r["불량률(%)"] > th.max_defect_rate:
                reasons.append(
                    f"불량률 {r['불량률(%)']:.2f}%(허용 대비 +{r['불량률(%)'] - th.max_defect_rate:.2f}%p)"
                )
            focus_parts.append(
                f"{r['생산라인']}[{r['상태']}]: {', '.join(reasons)}, 정지 {_fmt_int(r['정지시간(분)'])}분"
            )
        focus_lines_text = "집중 관리가 필요한 생산라인은 " + " / ".join(focus_parts) + " 입니다."
    else:
        max_dt_line = line_df.sort_values(by="정지시간(분)", ascending=False).iloc[0]
        focus_lines_text = (
            f"모든 생산라인이 목표 달성률 및 허용 불량률 기준을 충족했습니다. "
            f"다만 정지시간 기준으로는 {max_dt_line['생산라인']}이 "
            f"{_fmt_int(max_dt_line['정지시간(분)'])}분으로 가장 높아 설비 가동률 추이를 참고할 필요가 있습니다."
        )

    # 4. 품목별 실적 및 설비 정지시간 분석
    top_prod_item = item_df.sort_values(by="생산수량", ascending=False).iloc[0]
    worst_def_item = item_df.sort_values(by="불량률(%)", ascending=False).iloc[0]
    max_dt_line = line_df.sort_values(by="정지시간(분)", ascending=False).iloc[0]
    max_dt_day = daily_df.sort_values(by="정지시간(분)", ascending=False).iloc[0]
    worst_day_ach = daily_df.sort_values(by="달성률(%)", ascending=True).iloc[0]
    worst_day_def = daily_df.sort_values(by="불량률(%)", ascending=False).iloc[0]

    product_and_downtime_text = (
        f"품목별로는 '{top_prod_item['품목']}'의 생산수량이 {_fmt_int(top_prod_item['생산수량'])}개로 가장 많았고, "
        f"'{worst_def_item['품목']}'의 불량률이 {worst_def_item['불량률(%)']:.2f}%로 가장 높았습니다. "
        f"설비 정지시간은 {max_dt_line['생산라인']}이 {_fmt_int(max_dt_line['정지시간(분)'])}분"
        f"(전체 정지시간의 {max_dt_line['정지시간(분)'] / kpi.total_downtime_min * 100:.1f}% 차지)으로 최다였으며, "
        if kpi.total_downtime_min > 0
        else (
            f"품목별로는 '{top_prod_item['품목']}'의 생산수량이 {_fmt_int(top_prod_item['생산수량'])}개로 가장 많았고, "
            f"'{worst_def_item['품목']}'의 불량률이 {worst_def_item['불량률(%)']:.2f}%로 가장 높았습니다. "
            f"누적 설비 정지시간은 0분입니다."
        )
    )
    if kpi.total_downtime_min > 0:
        product_and_downtime_text += (
            f"일자 기준 최대 정지시간 발생일은 {max_dt_day['일자'].strftime('%Y-%m-%d')}"
            f"({_fmt_int(max_dt_day['정지시간(분)'])}분)입니다."
        )

    # 5. 주요 확인 사항 & 추가 확인 필요 사항 (원인 임의 단정 금지)
    key_findings: list[str] = []
    unconfirmed_checks: list[str] = []
    action_items: list[str] = []

    if not result.underachieved_lines.empty:
        for _, r in result.underachieved_lines.iterrows():
            shortage = max(0.0, float(r["계획수량"] - r["생산수량"]))
            key_findings.append(
                f"{r['생산라인']}: 계획 {_fmt_int(r['계획수량'])}개 대비 생산 {_fmt_int(r['생산수량'])}개"
                f"(달성률 {r['달성률(%)']:.2f}%, 목표 {th.target_achievement:.1f}% 미달, 차이 -{_fmt_int(shortage)}개)"
            )
            unconfirmed_checks.append(
                f"[추가 확인 필요] {r['생산라인']}의 생산 미달({_fmt_int(shortage)}개)에 대해 "
                "계획 과다 편성, 자재 투입 지연, 작업 인력 변동, 설비 비가동 중 실제 원인이 무엇인지 현장 일지 대조 필요"
            )

    if not result.excess_defect_lines.empty:
        for _, r in result.excess_defect_lines.iterrows():
            key_findings.append(
                f"{r['생산라인']}: 불량 {_fmt_int(r['불량수량'])}개 / 생산 {_fmt_int(r['생산수량'])}개"
                f"(불량률 {r['불량률(%)']:.2f}%, 허용 기준 {th.max_defect_rate:.2f}% 초과)"
            )
            unconfirmed_checks.append(
                f"[추가 확인 필요] {r['생산라인']}의 불량률({r['불량률(%)']:.2f}%) 초과와 관련해 "
                "실적 파일에는 불량 사유·공정 단계·원자재 로트 정보가 없으므로 품질검사 이력 및 공정 불량 유형 확인 필요"
            )

    if not result.underachieved_items.empty or not result.excess_defect_items.empty:
        under_item_names = result.underachieved_items["품목"].tolist()
        over_def_item_names = result.excess_defect_items["품목"].tolist()
        if under_item_names:
            key_findings.append(f"목표 달성률 미달 품목: {', '.join(under_item_names)}")
        if over_def_item_names:
            key_findings.append(f"허용 불량률 초과 품목: {', '.join(over_def_item_names)}")

    # 일자별 이상 구간 요약
    if not result.underachieved_daily.empty or not result.excess_defect_daily.empty:
        key_findings.append(
            f"일자 기준 달성률 최저일은 {worst_day_ach['일자'].strftime('%Y-%m-%d')}"
            f"({worst_day_ach['달성률(%)']:.2f}%), 불량률 최고일은 "
            f"{worst_day_def['일자'].strftime('%Y-%m-%d')}({worst_day_def['불량률(%)']:.2f}%)입니다."
        )
        unconfirmed_checks.append(
            f"[추가 확인 필요] 일자별 실적 변동일({worst_day_ach['일자'].strftime('%Y-%m-%d')}, "
            f"{worst_day_def['일자'].strftime('%Y-%m-%d')})의 작업 교대, 금형/치공구 교체, "
            "원자재 로트 변경 등 현장 특이사항 존재 여부 확인 필요"
        )

    # 정지시간과 달성률 간 단순 사실 비교 (상관관계 단정 금지)
    if kpi.total_downtime_min > 0 and len(line_df) >= 2:
        key_findings.append(
            f"설비 정지시간 최다 라인은 {max_dt_line['생산라인']}"
            f"({_fmt_int(max_dt_line['정지시간(분)'])}분)이며, 세부 정지 사유(고장/예방보전/대기/교체)는 "
            "현재 데이터에 포함되어 있지 않습니다."
        )
        unconfirmed_checks.append(
            f"[추가 확인 필요] 각 라인의 정지시간({_fmt_int(kpi.total_downtime_min)}분) 중 "
            "계획 정지(모델 교체·점검)와 돌발 정지(설비 고장·자재 대기) 비중을 설비 보전 이력표에서 구분 확인 필요"
        )

    # 데이터 검증 이슈 반영
    error_issues = [i for i in issues if i.severity == "오류"]
    warn_issues = [i for i in issues if i.severity != "오류"]
    if error_issues or warn_issues:
        key_findings.append(
            f"입력 데이터 검증 결과 오류 {len(error_issues)}건(집계 제외), 주의 {len(warn_issues)}건이 검출되었습니다."
        )
        unconfirmed_checks.append(
            "[추가 확인 필요] 데이터 검증 단계에서 검출된 오류·중복·누락 항목에 대해 원본 엑셀 파일 정합성 확인 필요"
        )

    if not key_findings:
        key_findings.append(
            "전 생산라인·품목이 목표 달성률 및 허용 불량률 기준을 모두 충족하며, 데이터 검증 이상 항목도 없습니다."
        )
        unconfirmed_checks.append(
            "수치상 기준 미달 항목은 없으나, 정지시간 절감 여지 확인을 위해 정기 설비 점검 기록의 일상적 모니터링을 권장합니다."
        )

    # 6. 후속 조치 및 개선방안 제안
    if not result.underachieved_lines.empty or not result.excess_defect_lines.empty:
        target_names = sorted(
            set(result.underachieved_lines["생산라인"].tolist())
            | set(result.excess_defect_lines["생산라인"].tolist())
        )
        action_items.append(
            f"집중 관리 라인({', '.join(target_names)})의 일자별 생산·불량 내역을 현장 작업일보 및 검사 성적서와 대조하여 구체적 원인을 파악하십시오."
        )
    if not result.excess_defect_items.empty:
        item_names = ", ".join(result.excess_defect_items["품목"].tolist())
        action_items.append(
            f"허용 불량률 초과 품목({item_names})에 대해 공정별 불량 유형(외관/치수/가공 등)을 분류 집계하고 초·중·종물 검사 주기를 점검하십시오."
        )
    if kpi.total_downtime_min > 0:
        action_items.append(
            f"정지시간이 가장 높은 {max_dt_line['생산라인']}({_fmt_int(max_dt_line['정지시간(분)'])}분)을 포함해 "
            "설비 보전 이력과 비가동 사유 코드를 대조하고 반복 정지 항목을 선별하십시오."
        )
    if error_issues or warn_issues:
        action_items.append(
            "엑셀 '이상 항목 및 데이터 검증 결과' 시트에 기록된 누락·오류·중복 행을 현업 담당자와 확인해 원본 기록을 보완하십시오."
        )
    action_items.append(
        "현장 원인 확인 완료 후 생산관리·품질·설비 보전 부서 합동으로 개선 과제와 재발 방지 일정(목표 달성률/불량률 재설정 포함)을 확정하십시오."
    )

    full_narrative = "\n\n".join(
        [
            overall_summary,
            achievement_assessment,
            defect_assessment,
            top_lines_text,
            focus_lines_text,
            product_and_downtime_text,
        ]
    )

    return AnalysisInsights(
        overall_summary=overall_summary,
        achievement_assessment=achievement_assessment,
        defect_assessment=defect_assessment,
        top_lines_text=top_lines_text,
        focus_lines_text=focus_lines_text,
        product_and_downtime_text=product_and_downtime_text,
        key_findings=key_findings,
        unconfirmed_checks=unconfirmed_checks,
        action_items=action_items,
        full_narrative=full_narrative,
        methodology_note=methodology_note,
    )
