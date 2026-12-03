"""생산실적 데이터 필터링, KPI 계산 및 다차원 집계 분석 모듈."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Sequence

import pandas as pd

from src.config import (
    DEFAULT_MAX_DEFECT_RATE,
    DEFAULT_TARGET_ACHIEVEMENT,
    STATUS_CRITICAL,
    STATUS_NORMAL,
    STATUS_WARNING,
)


@dataclass(frozen=True)
class AnalysisThresholds:
    """생산실적 판정 기준."""

    target_achievement: float = DEFAULT_TARGET_ACHIEVEMENT
    max_defect_rate: float = DEFAULT_MAX_DEFECT_RATE


@dataclass
class KPISummary:
    """전체 생산실적 주요 KPI 요약."""

    record_count: int
    date_start: str
    date_end: str
    operating_days: int
    total_plan: float
    total_actual: float
    total_defect: float
    total_good: float
    total_downtime_min: float
    total_downtime_hr: float
    achievement_rate: float
    defect_rate: float
    good_rate: float
    target_achievement: float
    max_defect_rate: float
    is_achievement_met: bool
    is_defect_met: bool
    overall_status: str


@dataclass
class AnalysisResult:
    """필터 조건이 반영된 전체 분석 결과 집합."""

    filtered_df: pd.DataFrame
    thresholds: AnalysisThresholds
    kpi: KPISummary
    line_summary: pd.DataFrame
    item_summary: pd.DataFrame
    daily_summary: pd.DataFrame
    underachieved_lines: pd.DataFrame
    excess_defect_lines: pd.DataFrame
    underachieved_items: pd.DataFrame
    excess_defect_items: pd.DataFrame
    underachieved_daily: pd.DataFrame
    excess_defect_daily: pd.DataFrame
    selected_lines: list[str]
    selected_items: list[str]

    @property
    def is_empty(self) -> bool:
        """필터링된 데이터가 비어 있는지 여부를 반환합니다."""
        return self.filtered_df.empty


def safe_rate(numerator: float, denominator: float, digits: int = 2) -> float:
    """분모가 0 이하일 때 0.0을 반환하는 안전한 백분율 계산 함수."""
    if denominator <= 0:
        return 0.0
    return round((float(numerator) / float(denominator)) * 100.0, digits)


def classify_status(
    achievement_rate: float,
    defect_rate: float,
    thresholds: AnalysisThresholds,
    total_plan: float = 1.0,
    total_actual: float = 1.0,
) -> str:
    """달성률과 불량률을 기준으로 정상 / 주의 / 기준 초과 상태를 판정합니다."""
    if total_plan <= 0 and total_actual <= 0:
        return STATUS_WARNING

    ach_ok = achievement_rate >= thresholds.target_achievement
    def_ok = defect_rate <= thresholds.max_defect_rate

    if ach_ok and def_ok:
        return STATUS_NORMAL

    severe_ach = achievement_rate < (thresholds.target_achievement - 5.0)
    severe_def = (
        defect_rate > (thresholds.max_defect_rate * 1.5)
        if thresholds.max_defect_rate > 0
        else defect_rate > 0
    )
    if (not ach_ok and not def_ok) or severe_ach or severe_def:
        return STATUS_CRITICAL

    return STATUS_WARNING


def apply_filters(
    df: pd.DataFrame,
    date_range: tuple[date | pd.Timestamp, date | pd.Timestamp] | None = None,
    lines: Sequence[str] | None = None,
    items: Sequence[str] | None = None,
) -> pd.DataFrame:
    """분석 기간, 생산라인, 품목 조건으로 데이터를 필터링합니다."""
    if df.empty:
        return df.copy()

    mask = pd.Series(True, index=df.index)

    if date_range is not None and len(date_range) == 2:
        start_ts = pd.Timestamp(date_range[0]).normalize()
        end_ts = pd.Timestamp(date_range[1]).normalize()
        if start_ts > end_ts:
            start_ts, end_ts = end_ts, start_ts
        mask &= (df["일자"] >= start_ts) & (df["일자"] <= end_ts)

    if lines:
        line_set = set(lines)
        mask &= df["생산라인"].isin(line_set)

    if items:
        item_set = set(items)
        mask &= df["품목"].isin(item_set)

    return df.loc[mask].copy().reset_index(drop=True)


def _aggregate_group(
    df: pd.DataFrame,
    group_col: str,
    thresholds: AnalysisThresholds,
    sort_by: str | None = None,
) -> pd.DataFrame:
    """수량 합계를 기준으로 그룹별 달성률, 불량률 및 상태 판정을 계산합니다."""
    columns = [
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
    if df.empty:
        return pd.DataFrame(columns=columns)

    grouped = (
        df.groupby(group_col, as_index=False)
        .agg(
            건수=("일자", "count"),
            계획수량=("계획수량", "sum"),
            생산수량=("생산수량", "sum"),
            불량수량=("불량수량", "sum"),
            정지시간분=("정지시간(분)", "sum"),
        )
        .rename(columns={"정지시간분": "정지시간(분)"})
    )
    grouped["양품수량"] = grouped["생산수량"] - grouped["불량수량"]
    grouped["달성률(%)"] = [
        safe_rate(actual, plan)
        for actual, plan in zip(grouped["생산수량"], grouped["계획수량"])
    ]
    grouped["불량률(%)"] = [
        safe_rate(defect, actual)
        for defect, actual in zip(grouped["불량수량"], grouped["생산수량"])
    ]
    grouped["목표달성여부"] = [
        "달성" if ach >= thresholds.target_achievement else "미달"
        for ach in grouped["달성률(%)"]
    ]
    grouped["불량률판정"] = [
        "적합" if dr <= thresholds.max_defect_rate else "초과"
        for dr in grouped["불량률(%)"]
    ]
    grouped["상태"] = [
        classify_status(ach, dr, thresholds, plan, actual)
        for ach, dr, plan, actual in zip(
            grouped["달성률(%)"],
            grouped["불량률(%)"],
            grouped["계획수량"],
            grouped["생산수량"],
        )
    ]

    if sort_by and sort_by in grouped.columns:
        grouped = grouped.sort_values(by=sort_by, kind="mergesort").reset_index(
            drop=True
        )
    return grouped[columns]


def analyze_production(
    df: pd.DataFrame,
    thresholds: AnalysisThresholds | None = None,
    date_range: tuple[date | pd.Timestamp, date | pd.Timestamp] | None = None,
    lines: Sequence[str] | None = None,
    items: Sequence[str] | None = None,
) -> AnalysisResult:
    """필터링된 생산실적 데이터에 대한 KPI 및 다차원 분석을 수행합니다."""
    th = thresholds or AnalysisThresholds()
    filtered = apply_filters(df, date_range=date_range, lines=lines, items=items)

    if filtered.empty:
        empty_kpi = KPISummary(
            record_count=0,
            date_start="-",
            date_end="-",
            operating_days=0,
            total_plan=0.0,
            total_actual=0.0,
            total_defect=0.0,
            total_good=0.0,
            total_downtime_min=0.0,
            total_downtime_hr=0.0,
            achievement_rate=0.0,
            defect_rate=0.0,
            good_rate=0.0,
            target_achievement=th.target_achievement,
            max_defect_rate=th.max_defect_rate,
            is_achievement_met=False,
            is_defect_met=True,
            overall_status=STATUS_WARNING,
        )
        empty_line = _aggregate_group(filtered, "생산라인", th)
        empty_item = _aggregate_group(filtered, "품목", th)
        empty_daily = _aggregate_group(filtered, "일자", th)
        return AnalysisResult(
            filtered_df=filtered,
            thresholds=th,
            kpi=empty_kpi,
            line_summary=empty_line,
            item_summary=empty_item,
            daily_summary=empty_daily,
            underachieved_lines=empty_line,
            excess_defect_lines=empty_line,
            underachieved_items=empty_item,
            excess_defect_items=empty_item,
            underachieved_daily=empty_daily,
            excess_defect_daily=empty_daily,
            selected_lines=list(lines) if lines else [],
            selected_items=list(items) if items else [],
        )

    total_plan = float(filtered["계획수량"].sum())
    total_actual = float(filtered["생산수량"].sum())
    total_defect = float(filtered["불량수량"].sum())
    total_good = float(total_actual - total_defect)
    total_downtime_min = float(filtered["정지시간(분)"].sum())
    total_downtime_hr = round(total_downtime_min / 60.0, 2)

    achievement_rate = safe_rate(total_actual, total_plan)
    defect_rate = safe_rate(total_defect, total_actual)
    good_rate = safe_rate(total_good, total_actual)

    is_ach_met = achievement_rate >= th.target_achievement
    is_def_met = defect_rate <= th.max_defect_rate
    overall_status = classify_status(
        achievement_rate, defect_rate, th, total_plan, total_actual
    )

    date_start = filtered["일자"].min().strftime("%Y-%m-%d")
    date_end = filtered["일자"].max().strftime("%Y-%m-%d")
    operating_days = int(filtered["일자"].nunique())

    kpi = KPISummary(
        record_count=len(filtered),
        date_start=date_start,
        date_end=date_end,
        operating_days=operating_days,
        total_plan=total_plan,
        total_actual=total_actual,
        total_defect=total_defect,
        total_good=total_good,
        total_downtime_min=total_downtime_min,
        total_downtime_hr=total_downtime_hr,
        achievement_rate=achievement_rate,
        defect_rate=defect_rate,
        good_rate=good_rate,
        target_achievement=th.target_achievement,
        max_defect_rate=th.max_defect_rate,
        is_achievement_met=is_ach_met,
        is_defect_met=is_def_met,
        overall_status=overall_status,
    )

    line_summary = _aggregate_group(filtered, "생산라인", th, sort_by="생산라인")
    item_summary = _aggregate_group(filtered, "품목", th, sort_by="품목")
    daily_summary = _aggregate_group(filtered, "일자", th, sort_by="일자")

    underachieved_lines = line_summary.loc[
        line_summary["달성률(%)"] < th.target_achievement
    ].reset_index(drop=True)
    excess_defect_lines = line_summary.loc[
        line_summary["불량률(%)"] > th.max_defect_rate
    ].reset_index(drop=True)

    underachieved_items = item_summary.loc[
        item_summary["달성률(%)"] < th.target_achievement
    ].reset_index(drop=True)
    excess_defect_items = item_summary.loc[
        item_summary["불량률(%)"] > th.max_defect_rate
    ].reset_index(drop=True)

    underachieved_daily = daily_summary.loc[
        daily_summary["달성률(%)"] < th.target_achievement
    ].reset_index(drop=True)
    excess_defect_daily = daily_summary.loc[
        daily_summary["불량률(%)"] > th.max_defect_rate
    ].reset_index(drop=True)

    return AnalysisResult(
        filtered_df=filtered,
        thresholds=th,
        kpi=kpi,
        line_summary=line_summary,
        item_summary=item_summary,
        daily_summary=daily_summary,
        underachieved_lines=underachieved_lines,
        excess_defect_lines=excess_defect_lines,
        underachieved_items=underachieved_items,
        excess_defect_items=excess_defect_items,
        underachieved_daily=underachieved_daily,
        excess_defect_daily=excess_defect_daily,
        selected_lines=list(lines) if lines else sorted(filtered["생산라인"].unique().tolist()),
        selected_items=list(items) if items else sorted(filtered["품목"].unique().tolist()),
    )
