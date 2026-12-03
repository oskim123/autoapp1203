"""대시보드용 Plotly 시각화 및 Word 보고서용 Matplotlib 그래프 생성 모듈."""

from __future__ import annotations

from io import BytesIO

import matplotlib
matplotlib.use("Agg")
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import numpy as np
import plotly.graph_objects as go
from plotly.subplots import make_subplots

from src.analyzer import AnalysisResult
from src.config import STATUS_CRITICAL, STATUS_NORMAL, STATUS_WARNING

STATUS_COLOR_MAP: dict[str, str] = {
    STATUS_NORMAL: "#059669",
    STATUS_WARNING: "#D97706",
    STATUS_CRITICAL: "#DC2626",
}

FONT_CANDIDATES: tuple[str, ...] = (
    "Malgun Gothic",
    "NanumGothic",
    "NanumBarunGothic",
    "Noto Sans CJK KR",
    "AppleGothic",
    "DejaVu Sans",
)


def configure_korean_font() -> str:
    """시스템에 설치된 한글 폰트를 탐지해 Matplotlib 기본 폰트로 설정합니다."""
    available = {f.name for f in fm.fontManager.ttflist}
    chosen = "DejaVu Sans"
    for candidate in FONT_CANDIDATES:
        if candidate in available:
            chosen = candidate
            break
    plt.rcParams["font.family"] = chosen
    plt.rcParams["axes.unicode_minus"] = False
    return chosen


def _base_plotly_layout(fig: go.Figure, height: int = 360) -> go.Figure:
    """대시보드 테마와 조화로운 공통 Plotly 레이아웃을 적용합니다."""
    fig.update_layout(
        height=height,
        margin=dict(l=20, r=20, t=36, b=24),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            xanchor="right",
            x=1.0,
        ),
        hovermode="x unified",
    )
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(showgrid=True, gridcolor="rgba(148, 163, 184, 0.25)")
    return fig


def build_daily_trend_chart(result: AnalysisResult) -> go.Figure:
    """1. 일자별 생산실적 추이 차트 (계획 vs 생산 + 달성률)."""
    df = result.daily_summary.copy()
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    if df.empty:
        return _base_plotly_layout(fig, height=370)

    dates = df["일자"].dt.strftime("%Y-%m-%d")
    fig.add_trace(
        go.Bar(
            x=dates,
            y=df["생산수량"],
            name="실제 생산수량",
            marker_color="#1D4ED8",
            opacity=0.85,
            hovertemplate="생산수량: %{y:,.0f}개<extra></extra>",
        ),
        secondary_y=False,
    )
    fig.add_trace(
        go.Scatter(
            x=dates,
            y=df["계획수량"],
            name="계획수량",
            mode="lines+markers",
            line=dict(color="#64748B", width=2, dash="dash"),
            marker=dict(size=5),
            hovertemplate="계획수량: %{y:,.0f}개<extra></extra>",
        ),
        secondary_y=False,
    )
    fig.add_trace(
        go.Scatter(
            x=dates,
            y=df["달성률(%)"],
            name="달성률(%)",
            mode="lines+markers",
            line=dict(color="#059669", width=2.5),
            marker=dict(size=6),
            hovertemplate="달성률: %{y:.2f}%<extra></extra>",
        ),
        secondary_y=True,
    )
    fig.add_hline(
        y=result.thresholds.target_achievement,
        line_dash="dot",
        line_color="#D97706",
        annotation_text=f"목표 {result.thresholds.target_achievement:.1f}%",
        annotation_position="top left",
        secondary_y=True,
    )
    fig.update_yaxes(title_text="수량(개)", secondary_y=False)
    fig.update_yaxes(
        title_text="달성률(%)",
        secondary_y=True,
        showgrid=False,
        rangemode="tozero",
    )
    return _base_plotly_layout(fig, height=370)


def build_line_plan_actual_chart(result: AnalysisResult) -> go.Figure:
    """2. 생산라인별 계획 대비 실적 비교 차트."""
    df = result.line_summary
    fig = go.Figure()
    if df.empty:
        return _base_plotly_layout(fig)

    fig.add_trace(
        go.Bar(
            x=df["생산라인"],
            y=df["계획수량"],
            name="계획수량",
            marker_color="#94A3B8",
            text=[f"{v:,.0f}" for v in df["계획수량"]],
            textposition="outside",
        )
    )
    fig.add_trace(
        go.Bar(
            x=df["생산라인"],
            y=df["생산수량"],
            name="실제 생산수량",
            marker_color="#1D4ED8",
            text=[
                f"{qty:,.0f}<br>({ach:.1f}%)"
                for qty, ach in zip(df["생산수량"], df["달성률(%)"])
            ],
            textposition="outside",
        )
    )
    fig.update_layout(barmode="group", yaxis_title="수량(개)")
    max_y = max(float(df["계획수량"].max()), float(df["생산수량"].max()), 1.0)
    fig.update_yaxes(range=[0, max_y * 1.22])
    return _base_plotly_layout(fig)


def build_line_defect_chart(result: AnalysisResult) -> go.Figure:
    """3. 생산라인별 불량률 비교 차트."""
    df = result.line_summary
    fig = go.Figure()
    if df.empty:
        return _base_plotly_layout(fig)

    colors = [
        "#DC2626" if dr > result.thresholds.max_defect_rate else "#059669"
        for dr in df["불량률(%)"]
    ]
    fig.add_trace(
        go.Bar(
            x=df["생산라인"],
            y=df["불량률(%)"],
            name="불량률(%)",
            marker_color=colors,
            text=[f"{v:.2f}%" for v in df["불량률(%)"]],
            textposition="outside",
            customdata=df[["불량수량", "생산수량", "상태"]],
            hovertemplate=(
                "%{x}<br>불량률: %{y:.2f}%<br>"
                "불량수량: %{customdata[0]:,.0f}개 / 생산 %{customdata[1]:,.0f}개<br>"
                "상태: %{customdata[2]}<extra></extra>"
            ),
        )
    )
    fig.add_hline(
        y=result.thresholds.max_defect_rate,
        line_dash="dash",
        line_color="#DC2626",
        annotation_text=f"허용 기준 {result.thresholds.max_defect_rate:.2f}%",
        annotation_position="top right",
    )
    max_y = max(float(df["불량률(%)"].max()), result.thresholds.max_defect_rate, 0.5)
    fig.update_yaxes(title_text="불량률(%)", range=[0, max_y * 1.28])
    return _base_plotly_layout(fig)


def build_item_production_chart(result: AnalysisResult) -> go.Figure:
    """4. 제품별 생산수량 비교 차트."""
    df = result.item_summary
    fig = go.Figure()
    if df.empty:
        return _base_plotly_layout(fig)

    fig.add_trace(
        go.Bar(
            x=df["품목"],
            y=df["계획수량"],
            name="계획수량",
            marker_color="#94A3B8",
            text=[f"{v:,.0f}" for v in df["계획수량"]],
            textposition="outside",
        )
    )
    fig.add_trace(
        go.Bar(
            x=df["품목"],
            y=df["양품수량"],
            name="양품수량",
            marker_color="#059669",
            text=[f"{v:,.0f}" for v in df["양품수량"]],
            textposition="outside",
        )
    )
    fig.add_trace(
        go.Bar(
            x=df["품목"],
            y=df["불량수량"],
            name="불량수량",
            marker_color="#DC2626",
            text=[f"{v:,.0f}" for v in df["불량수량"]],
            textposition="outside",
        )
    )
    fig.update_layout(barmode="group", yaxis_title="수량(개)")
    max_y = max(float(df["계획수량"].max()), float(df["생산수량"].max()), 1.0)
    fig.update_yaxes(range=[0, max_y * 1.22])
    return _base_plotly_layout(fig)


def build_item_defect_chart(result: AnalysisResult) -> go.Figure:
    """5. 제품별 불량률 비교 차트."""
    df = result.item_summary
    fig = go.Figure()
    if df.empty:
        return _base_plotly_layout(fig)

    colors = [
        "#DC2626" if dr > result.thresholds.max_defect_rate else "#0284C7"
        for dr in df["불량률(%)"]
    ]
    fig.add_trace(
        go.Bar(
            x=df["품목"],
            y=df["불량률(%)"],
            name="품목별 불량률(%)",
            marker_color=colors,
            text=[f"{v:.2f}%" for v in df["불량률(%)"]],
            textposition="outside",
            customdata=df[["불량수량", "생산수량", "상태"]],
            hovertemplate=(
                "%{x}<br>불량률: %{y:.2f}%<br>"
                "불량수량: %{customdata[0]:,.0f}개 / 생산 %{customdata[1]:,.0f}개<br>"
                "상태: %{customdata[2]}<extra></extra>"
            ),
        )
    )
    fig.add_hline(
        y=result.thresholds.max_defect_rate,
        line_dash="dash",
        line_color="#DC2626",
        annotation_text=f"허용 기준 {result.thresholds.max_defect_rate:.2f}%",
        annotation_position="top right",
    )
    max_y = max(float(df["불량률(%)"].max()), result.thresholds.max_defect_rate, 0.5)
    fig.update_yaxes(title_text="불량률(%)", range=[0, max_y * 1.28])
    return _base_plotly_layout(fig)


def build_line_downtime_chart(result: AnalysisResult) -> go.Figure:
    """6. 생산라인별 설비 정지시간 비교 차트."""
    df = result.line_summary
    fig = go.Figure()
    if df.empty:
        return _base_plotly_layout(fig)

    avg_dt = float(df["정지시간(분)"].mean())
    fig.add_trace(
        go.Bar(
            x=df["생산라인"],
            y=df["정지시간(분)"],
            name="설비 정지시간(분)",
            marker_color="#D97706",
            text=[f"{v:,.0f}분<br>({v/60:.1f}h)" for v in df["정지시간(분)"]],
            textposition="outside",
            hovertemplate="%{x}<br>정지시간: %{y:,.0f}분<extra></extra>",
        )
    )
    fig.add_hline(
        y=avg_dt,
        line_dash="dot",
        line_color="#475569",
        annotation_text=f"평균 {avg_dt:,.0f}분",
        annotation_position="top right",
    )
    max_y = max(float(df["정지시간(분)"].max()), 1.0)
    fig.update_yaxes(title_text="정지시간(분)", range=[0, max_y * 1.24])
    return _base_plotly_layout(fig)


def _fig_to_png_bytes(fig: plt.Figure) -> bytes:
    """Matplotlib Figure를 고해상도 PNG 바이트로 변환하고 리소스를 해제합니다."""
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def generate_word_report_charts(result: AnalysisResult) -> dict[str, bytes]:
    """Word 보고서 삽입용 Matplotlib 한글 PNG 차트 3종을 생성합니다."""
    if result.is_empty:
        return {}

    configure_korean_font()
    charts: dict[str, bytes] = {}
    th = result.thresholds

    # Chart 1: 일자별 생산실적 추이
    daily = result.daily_summary.copy()
    fig1, ax1 = plt.subplots(figsize=(8.6, 3.6))
    x_idx = np.arange(len(daily))
    date_labels = daily["일자"].dt.strftime("%m-%d").tolist()

    ax1.bar(x_idx, daily["생산수량"], color="#1D4ED8", alpha=0.82, width=0.6, label="실제 생산수량")
    ax1.plot(x_idx, daily["계획수량"], color="#475569", linestyle="--", marker="o", markersize=3.5, linewidth=1.6, label="계획수량")
    ax1.set_title("일자별 생산실적 추이 (계획 대비 실적)", fontsize=11, fontweight="bold", pad=10)
    ax1.set_ylabel("수량(개)", fontsize=9)
    step = max(1, len(date_labels) // 10)
    ax1.set_xticks(x_idx[::step])
    ax1.set_xticklabels(date_labels[::step], fontsize=8, rotation=25)
    ax1.grid(axis="y", linestyle=":", alpha=0.5)
    ax1.spines["top"].set_visible(False)

    ax1_r = ax1.twinx()
    ax1_r.plot(x_idx, daily["달성률(%)"], color="#059669", linewidth=1.8, marker=".", label="달성률(%)")
    ax1_r.axhline(th.target_achievement, color="#D97706", linestyle=":", linewidth=1.2, label=f"목표({th.target_achievement:.1f}%)")
    ax1_r.set_ylabel("달성률(%)", fontsize=9)
    ax1_r.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1_r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, ncol=4, frameon=False)
    fig1.tight_layout()
    charts["daily_trend"] = _fig_to_png_bytes(fig1)

    # Chart 2: 생산라인별 계획 대비 실적 + 불량률
    line_df = result.line_summary
    fig2, (ax2a, ax2b) = plt.subplots(1, 2, figsize=(8.8, 3.6))
    lx = np.arange(len(line_df))
    w = 0.35

    ax2a.bar(lx - w / 2, line_df["계획수량"], width=w, color="#94A3B8", label="계획수량")
    bars_act = ax2a.bar(lx + w / 2, line_df["생산수량"], width=w, color="#1D4ED8", label="실제 생산수량")
    for bar, ach in zip(bars_act, line_df["달성률(%)"]):
        ax2a.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height(),
            f"{ach:.1f}%",
            ha="center",
            va="bottom",
            fontsize=8,
            fontweight="bold",
        )
    ax2a.set_title("생산라인별 계획 대비 실적", fontsize=10.5, fontweight="bold", pad=8)
    ax2a.set_xticks(lx)
    ax2a.set_xticklabels(line_df["생산라인"], fontsize=9)
    ax2a.set_ylabel("수량(개)", fontsize=9)
    ax2a.set_ylim(0, max(float(line_df["계획수량"].max()), float(line_df["생산수량"].max()), 1.0) * 1.18)
    ax2a.grid(axis="y", linestyle=":", alpha=0.5)
    ax2a.spines["top"].set_visible(False)
    ax2a.spines["right"].set_visible(False)
    ax2a.legend(fontsize=8, frameon=False)

    def_colors = [
        "#DC2626" if dr > th.max_defect_rate else "#059669"
        for dr in line_df["불량률(%)"]
    ]
    bars_def = ax2b.bar(lx, line_df["불량률(%)"], width=0.45, color=def_colors)
    ax2b.axhline(th.max_defect_rate, color="#DC2626", linestyle="--", linewidth=1.3, label=f"허용 기준({th.max_defect_rate:.2f}%)")
    for bar, dr in zip(bars_def, line_df["불량률(%)"]):
        ax2b.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height(),
            f"{dr:.2f}%",
            ha="center",
            va="bottom",
            fontsize=8,
            fontweight="bold",
        )
    ax2b.set_title("생산라인별 불량률 비교", fontsize=10.5, fontweight="bold", pad=8)
    ax2b.set_xticks(lx)
    ax2b.set_xticklabels(line_df["생산라인"], fontsize=9)
    ax2b.set_ylabel("불량률(%)", fontsize=9)
    ax2b.set_ylim(0, max(float(line_df["불량률(%)"].max()), th.max_defect_rate, 0.5) * 1.25)
    ax2b.grid(axis="y", linestyle=":", alpha=0.5)
    ax2b.spines["top"].set_visible(False)
    ax2b.spines["right"].set_visible(False)
    ax2b.legend(fontsize=8, frameon=False)

    fig2.tight_layout()
    charts["line_comparison"] = _fig_to_png_bytes(fig2)

    # Chart 3: 제품별 불량률 + 생산라인별 설비 정지시간
    item_df = result.item_summary
    fig3, (ax3a, ax3b) = plt.subplots(1, 2, figsize=(8.8, 3.6))
    ix = np.arange(len(item_df))
    item_colors = [
        "#DC2626" if dr > th.max_defect_rate else "#0284C7"
        for dr in item_df["불량률(%)"]
    ]
    bars_item = ax3a.bar(ix, item_df["불량률(%)"], width=0.45, color=item_colors)
    ax3a.axhline(th.max_defect_rate, color="#DC2626", linestyle="--", linewidth=1.3, label=f"허용 기준({th.max_defect_rate:.2f}%)")
    for bar, dr in zip(bars_item, item_df["불량률(%)"]):
        ax3a.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height(),
            f"{dr:.2f}%",
            ha="center",
            va="bottom",
            fontsize=8,
            fontweight="bold",
        )
    ax3a.set_title("제품별 불량률 비교", fontsize=10.5, fontweight="bold", pad=8)
    ax3a.set_xticks(ix)
    ax3a.set_xticklabels(item_df["품목"], fontsize=9)
    ax3a.set_ylabel("불량률(%)", fontsize=9)
    ax3a.set_ylim(0, max(float(item_df["불량률(%)"].max()), th.max_defect_rate, 0.5) * 1.25)
    ax3a.grid(axis="y", linestyle=":", alpha=0.5)
    ax3a.spines["top"].set_visible(False)
    ax3a.spines["right"].set_visible(False)
    ax3a.legend(fontsize=8, frameon=False)

    bars_dt = ax3b.bar(lx, line_df["정지시간(분)"], width=0.45, color="#D97706")
    for bar, dt in zip(bars_dt, line_df["정지시간(분)"]):
        ax3b.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height(),
            f"{dt:,.0f}분",
            ha="center",
            va="bottom",
            fontsize=8,
            fontweight="bold",
        )
    ax3b.set_title("생산라인별 설비 정지시간", fontsize=10.5, fontweight="bold", pad=8)
    ax3b.set_xticks(lx)
    ax3b.set_xticklabels(line_df["생산라인"], fontsize=9)
    ax3b.set_ylabel("정지시간(분)", fontsize=9)
    ax3b.set_ylim(0, max(float(line_df["정지시간(분)"].max()), 1.0) * 1.2)
    ax3b.grid(axis="y", linestyle=":", alpha=0.5)
    ax3b.spines["top"].set_visible(False)
    ax3b.spines["right"].set_visible(False)

    fig3.tight_layout()
    charts["item_and_downtime"] = _fig_to_png_bytes(fig3)

    return charts
