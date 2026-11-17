"""Streamlit FDD Databook for the Monthly_TB, GL_Transactions and Debt_Schedule sheets."""

from hashlib import sha256
from io import BytesIO
from pathlib import Path
import re
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st


TITLE = "FDD Databook Analytics: QoE & NWC Simulator"
SAMPLE = Path(__file__).with_name("sample_fdd_data.xlsx")
NAVY, SLATE, GREEN, RED = "#00338D", "#4A5568", "#10B981", "#EF4444"
DISPLAY_FONT = "Inter, Arial, sans-serif"
UNIT = "백만원"
WON_PER_UNIT = 1_000_000
MONEY = "금액(백만원)"
DESCRIPTION = "적요(Description)"
DIRECTION = "구분(수익/비용)"
APPROVED = "조정 반영 여부"
OUTSIDE = "별도 검토 사유"
IMPACT = "EBITDA 조정액"
PEG_WINDOWS = {"LTM": 12, "L6M": 6, "L3M": 3}
OPERATING_ASSETS = ["매출채권", "재고자산", "선급비용"]
OPERATING_LIABILITIES = ["매입채무", "미지급비용", "선수수익"]
BALANCE_LINES = [
    "현금및현금성자산", *OPERATING_ASSETS, *OPERATING_LIABILITIES,
    "단기차입금", "장기차입금", "리스부채",
]
EXTRA_BALANCE_LINES = ["미지급법인세", "퇴직급여충당부채(미적립분)"]
PNL_SIGNS = {
    "매출액": 1, "매출원가": -1, "판관비": -1, "감가상각비": -1,
    "기타영업수익": 1, "영업외수익": 1,
}
EBITDA_ACCOUNTS = {"매출액", "매출원가", "판관비", "기타영업수익"}
CORE_DEBT = {"단기차입금": "단기차입금", "장기차입금": "장기차입금", "운용리스부채": "리스부채"}
RULES = [
    ("소송·합의", r"소송|합의금|법적\s*분쟁"),
    ("자산 처분", r"처분(?:손익|이익|손실)|부지.{0,8}처분|매각(?:손익|이익|손실)"),
    ("개인성 경비", r"사적|개인성|대표이사.{0,10}가족"),
    ("재해·보험", r"태풍|재해|수해|화재|보험금"),
    ("전기 귀속", r"전기\s*(?:과소|과대|오류|누락|귀속)|퇴직급여.{0,10}일시"),
    ("보조금", r"보조금|일회성\s*지원금"),
    ("기타 일회성", r"일회성|비경상|비반복|일시\s*반영|특별퇴직\s*위로금"),
]
STYLE = """
<style>
:root { color-scheme: light; }
[data-testid="stAppViewContainer"] { background: #fff; color: #16243A; }
[data-testid="stHeader"] { background: rgba(255,255,255,.96); }
[data-testid="stSidebar"] { background: #F3F6FB; border-right: 1px solid #DFE7F1; color: #16243A; }
[data-testid="stMainBlockContainer"] { padding: 2.05rem 2.65rem 3rem; max-width: 1520px; }
[data-testid="stAppViewContainer"] h1, [data-testid="stAppViewContainer"] h2,
[data-testid="stAppViewContainer"] h3, .fdd-hero { font-family: Inter, "Noto Sans KR", Arial, sans-serif; }
.fdd-hero {
  padding: 1.20rem 1.45rem 1.22rem; border-radius: 12px;
  background: linear-gradient(108deg, #00338D 8%, #16489C 100%);
  color: #fff; margin: 0 0 .12rem;
}
[data-testid="stAppViewContainer"] .fdd-hero h1 {
  color: #fff; margin: 0; padding: 0; font-size: clamp(1.48rem, 3vw, 2.3rem);
  line-height: 1.24; letter-spacing: -.035em;
}
.fdd-hero p { margin: .45rem 0 0; color: #E0EBFF; font-size: .9rem; }
[data-testid="stMetric"] {
  border: 1px solid #DFE7F1; border-top: 3px solid #00338D;
  background: #fff; border-radius: 9px; padding: .85rem .9rem; min-height: 7.75rem;
}
[data-testid="stMetricLabel"] p { color: #4A5568; font-size: .84rem; font-weight: 650; }
[data-testid="stMetricValue"] { color: #00338D; font-size: clamp(1.28rem, 2.1vw, 2rem); }
[data-testid="stAppViewContainer"] h3 { color: #16243A; font-size: 1.18rem; letter-spacing: -.025em; }
[data-testid="stTabs"] button[role="tab"] { color: #4A5568; }
[data-testid="stTabs"] button[role="tab"][aria-selected="true"] { color: #00338D; font-weight: 700; }
[data-testid="stTabs"] [data-baseweb="tab-highlight"] { background-color: #00338D; }
@media (max-width: 768px) {
  [data-testid="stMainBlockContainer"] { padding: 2rem 1rem; }
  .fdd-hero { padding: 1rem; }
}
</style>
"""


class InputError(ValueError):
    """A workbook does not match the dashboard's input contract."""


def require_columns(frame, sheet, columns):
    missing = [column for column in columns if column not in frame]
    if missing:
        raise InputError(f"{sheet} 시트의 필수 열이 없습니다. {', '.join(missing)}")


def numbers(series, sheet, nonnegative=False):
    text = series.astype("string").str.strip().str.replace(",", "", regex=False)
    values = pd.to_numeric(text, errors="coerce").to_numpy(dtype=float, na_value=np.nan)
    won = values * WON_PER_UNIT
    invalid = ~np.isfinite(won) | (np.abs(won) > 100_000_000_000_000)
    invalid |= ~np.isclose(won, np.rint(won), rtol=0, atol=0.02)
    if nonnegative:
        invalid |= values < 0
    if invalid.any():
        row = int(np.flatnonzero(invalid)[0]) + 2
        raise InputError(f"{sheet} {row}행의 '{series.name}' 금액을 확인하세요. 단위는 백만원이며 값은 원 단위까지 입력할 수 있습니다.")
    if np.abs(won).sum() > np.iinfo(np.int64).max // 8:
        raise InputError(f"{sheet}의 '{series.name}' 금액 합계가 원 단위 처리 범위를 초과합니다.")
    return np.rint(won) / WON_PER_UNIT


def dates(series, sheet):
    values = pd.to_datetime(series.astype("string"), format="mixed", errors="coerce")
    if values.isna().any():
        row = int(np.flatnonzero(values.isna())[0]) + 2
        raise InputError(f"{sheet} {row}행의 '{series.name}' 날짜를 확인하세요.")
    return values.dt.normalize()


def read_workbook(payload):
    sheets = ["Monthly_TB", "GL_Transactions", "Debt_Schedule"]
    try:
        with pd.ExcelFile(BytesIO(payload), engine="openpyxl") as excel:
            missing = [sheet for sheet in sheets if sheet not in excel.sheet_names]
            if missing:
                raise InputError(f"필수 시트가 없습니다. {', '.join(missing)}")
            tb, gl, debt = pd.read_excel(excel, sheet_name=sheets).values()
    except InputError:
        raise
    except (OSError, ValueError, KeyError, BadZipFile, ParseError) as error:
        raise InputError("Excel을 읽을 수 없습니다. 비밀번호가 없는 .xlsx 파일을 확인하세요.") from error

    require_columns(tb, sheets[0], ["월", *PNL_SIGNS, *BALANCE_LINES])
    require_columns(gl, sheets[1], ["전표일자", "계정과목", MONEY, DESCRIPTION, "부서", DIRECTION])
    require_columns(debt, sheets[2], ["기준일", "항목", MONEY, "실사 분류", "장부 반영", "비고"])
    if tb.empty or debt.empty:
        raise InputError("Monthly_TB와 Debt_Schedule에 데이터가 필요합니다.")

    tb["월"] = dates(tb["월"], sheets[0]).dt.to_period("M")
    if tb["월"].duplicated().any():
        raise InputError("Monthly_TB에 같은 월이 중복됩니다. 회사 한 곳의 월별 행 하나씩을 입력하세요.")
    if "회사명" in tb and tb["회사명"].dropna().astype(str).str.strip().nunique() > 1:
        raise InputError("Monthly_TB에 두 회사 이상의 데이터가 들어 있습니다.")
    for column in [*PNL_SIGNS, *BALANCE_LINES, *(x for x in EXTRA_BALANCE_LINES if x in tb)]:
        tb[column] = numbers(tb[column], sheets[0], column in {"매출원가", "판관비", "감가상각비"})
    tb = tb.sort_values("월", ignore_index=True)
    tb["재계산 EBITDA"] = tb["매출액"] - tb["매출원가"] - tb["판관비"] + tb["기타영업수익"]
    tb["재계산 영업이익"] = tb["재계산 EBITDA"] - tb["감가상각비"]
    tb["NWC"] = tb[OPERATING_ASSETS].sum(axis=1) - tb[OPERATING_LIABILITIES].sum(axis=1)

    gl["전표일자"] = dates(gl["전표일자"], sheets[1])
    gl[MONEY] = numbers(gl[MONEY], sheets[1], nonnegative=True)
    for column in ("계정과목", DESCRIPTION, "부서", DIRECTION):
        gl[column] = gl[column].fillna("").astype(str).str.strip()
    if not gl[DIRECTION].isin(["수익", "비용"]).all() or gl["계정과목"].eq("").any():
        raise InputError("GL_Transactions의 계정과목과 구분(수익/비용)을 확인하세요.")

    debt["기준일"] = dates(debt["기준일"], sheets[2])
    debt[MONEY] = numbers(debt[MONEY], sheets[2], nonnegative=True)
    for column in ("항목", "실사 분류", "장부 반영", "비고"):
        debt[column] = debt[column].fillna("").astype(str).str.strip()
    if not debt["기준일"].eq(tb["월"].iloc[-1].end_time.normalize()).all():
        raise InputError("Debt_Schedule의 기준일은 Monthly_TB의 마지막 달 말일과 같아야 합니다.")
    if debt["항목"].eq("").any() or debt["항목"].duplicated().any():
        raise InputError("Debt_Schedule의 항목명은 비어 있거나 중복될 수 없습니다.")
    if not debt["실사 분류"].isin(["순차입금", "Debt-like 검토"]).all() or not debt["장부 반영"].isin(["반영", "미반영"]).all():
        raise InputError("Debt_Schedule의 실사 분류(순차입금 / Debt-like 검토)와 장부 반영(반영 / 미반영)을 확인하세요.")
    return tb, gl, debt


def amount(value):
    if value is None or pd.isna(value):
        return "—"
    return f"{value:,.1f}".removesuffix(".0")


def chart_layout(fig, height=330):
    fig.update_layout(
        height=height, paper_bgcolor="white", plot_bgcolor="white", hovermode="closest",
        margin=dict(l=8, r=14, t=30, b=18),
        font=dict(family=DISPLAY_FONT, color=SLATE, size=12),
        legend=dict(orientation="h", y=1.10, x=0),
    )
    fig.update_xaxes(showgrid=False, automargin=True)
    fig.update_yaxes(showgrid=True, gridcolor="#E8EEF6", zerolinecolor="#D8E0EB", automargin=True)
    return fig


def waterfall(labels, kinds, values, displayed):
    fig = go.Figure(go.Waterfall(
        x=labels, measure=kinds, y=values, customdata=displayed,
        text=[amount(value) for value in displayed], textposition="outside", cliponaxis=False,
        connector=dict(line=dict(color="#99A9BD", width=1, dash="dot")),
        increasing=dict(marker=dict(color=GREEN)), decreasing=dict(marker=dict(color=RED)),
        totals=dict(marker=dict(color=NAVY)),
        hovertemplate=f"%{{x}}<br>%{{customdata:,.1f}} {UNIT}<extra></extra>",
    ))
    fig.update_yaxes(title=UNIT, tickformat=",.0f")
    return chart_layout(fig, 360)


def reconcile(tb, gl):
    accounts = list(PNL_SIGNS)
    tb_won = pd.DataFrame(
        np.rint(tb[accounts].to_numpy() * WON_PER_UNIT).astype("int64"),
        index=pd.PeriodIndex(tb["월"]), columns=accounts,
    ).mul(PNL_SIGNS).rename_axis(index="월", columns="계정과목").stack().rename("TB (원)")
    gl_month = gl["전표일자"].dt.to_period("M")
    covered = gl["계정과목"].isin(accounts) & gl_month.isin(tb["월"])
    gl_won = np.rint(gl.loc[covered, MONEY] * WON_PER_UNIT).astype("int64")
    gl_won *= gl.loc[covered, DIRECTION].map({"수익": 1, "비용": -1})
    gl_won = gl_won.groupby([gl_month[covered], gl.loc[covered, "계정과목"]]).sum()
    gl_won.index.names = tb_won.index.names
    detail = tb_won.to_frame()
    detail["GL (원)"] = gl_won.reindex(detail.index, fill_value=0)
    detail["차이 (원)"] = detail["GL (원)"] - detail["TB (원)"]
    return detail, gl.loc[~covered]


def financial_summary(tb, gl, debt, is_sample, full_gl):
    detail, excluded = reconcile(tb, gl)
    different = int(detail["차이 (원)"].ne(0).sum())
    abs_variance = sum(abs(int(value)) for value in detail["차이 (원)"])
    if full_gl and different == 0 and excluded.empty and not gl.empty:
        st.success("Variance: 0 KRW - Tie-out Verified")
    elif is_sample:
        st.warning(f"주요 전표 표본 · 전수 대사 미검증 | 차이 절댓값 합계 {abs_variance:,}원")
    elif not full_gl:
        st.info(f"GL 전수 여부 미확인 | 차이 절댓값 합계 {abs_variance:,}원")
    else:
        st.error(f"대사 예외 | 차이 {different:,}개 월·계정 · 대사 범위 밖 GL {len(excluded):,}건")

    years = sorted(tb["월"].dt.year.unique())[-2:]
    pnl_columns = [*PNL_SIGNS, "재계산 영업이익", "재계산 EBITDA"]
    pnl = tb.groupby(tb["월"].dt.year)[pnl_columns].sum().loc[years].T
    pnl = pnl.rename(index={"재계산 영업이익": "영업이익", "재계산 EBITDA": "Reported EBITDA"})
    pnl.columns = [f"{year}년" for year in years]
    last_by_year = tb[tb["월"].dt.year.isin(years)].groupby(tb["월"].dt.year).tail(1)
    balance_columns = [*BALANCE_LINES, *(column for column in EXTRA_BALANCE_LINES if column in tb), "NWC"]
    balances = last_by_year.set_index("월")[balance_columns].T
    balances.columns = balances.columns.astype(str)
    workbook_cols = {
        column: st.column_config.NumberColumn(format="localized") for column in [*pnl.columns, *balances.columns]
    }
    left, right = st.columns(2)
    with left:
        st.subheader("요약 손익계산서")
        st.caption("연도별 월 손익 합계 (백만원) · " + " / ".join(
            f"{year}년 {int((tb['월'].dt.year == year).sum())}/12개월" for year in years
        ))
        st.dataframe(pnl, column_config=workbook_cols, height="auto")
    with right:
        st.subheader("요약 재무상태표")
        st.caption("각 연도 마지막 확보 월의 잔액 (백만원)")
        st.dataframe(balances, column_config=workbook_cols, height="auto")

    st.subheader("GL ↔ TB 손익 계정 대사")
    st.caption("TB 수익은 +, 비용은 −. GL도 거래 방향을 반영했습니다. 검증 배지는 업로드한 전수 GL이 모든 비교 대상 월·손익계정에서 일치할 때 표시됩니다.")
    by_account = detail.groupby(level="계정과목").sum().reindex(PNL_SIGNS)
    by_account["불일치 월 수"] = detail["차이 (원)"].ne(0).groupby(level="계정과목").sum().reindex(PNL_SIGNS)
    st.dataframe(by_account, height="auto")
    with st.expander("월·계정별 대사 상세"):
        display = detail.reset_index()
        display["월"] = display["월"].astype(str)
        st.dataframe(display, hide_index=True)
        if not excluded.empty:
            st.caption("TB 월 또는 비교 대상 손익 계정에 매핑되지 않은 GL")
            st.dataframe(excluded, hide_index=True)

    if "Reported EBITDA" in tb:
        stored = pd.to_numeric(tb["Reported EBITDA"], errors="coerce")
        bad = stored.notna() & stored.sub(tb["재계산 EBITDA"]).abs().gt(0.0000005)
        if bad.any():
            st.warning(f"입력 Reported EBITDA와 손익계정 재계산 금액이 {int(bad.sum())}개월에서 다릅니다. 분석에는 손익계정에서 재계산한 금액을 적용했습니다.")

    with st.expander("월말 차입금·리스부채 대사"):
        schedule = debt.set_index("항목")[MONEY].rename("Debt Schedule (백만원)")
        check = pd.Series({name: tb.iloc[-1][column] for name, column in CORE_DEBT.items()}, name="TB (백만원)").to_frame()
        check = check.join(schedule)
        check["차이 (백만원)"] = check["Debt Schedule (백만원)"] - check["TB (백만원)"]
        st.dataframe(check, height="auto")


def detect_candidates(gl, tb):
    groups = gl.groupby(["계정과목", DIRECTION])[MONEY]
    q1 = groups.transform("quantile", 0.25)
    q3 = groups.transform("quantile", 0.75)
    high = (groups.transform("size") >= 8) & gl[MONEY].gt(q3 + 1.5 * (q3 - q1))
    labels = pd.Series("", index=gl.index)
    for label, pattern in RULES:
        found = gl[DESCRIPTION].str.contains(pattern, flags=re.IGNORECASE, regex=True)
        labels.loc[found & labels.eq("")] = label
    reasons = labels.map(lambda label: f"키워드 · {label}" if label else "")
    reasons = reasons + np.where(high, np.where(labels.eq(""), "금액 이상치 · IQR", " + 금액 이상치 · IQR"), "")
    candidates = gl.loc[reasons.ne("")].copy()
    candidates["탐지 근거"] = reasons
    candidates[IMPACT] = candidates[MONEY] * candidates[DIRECTION].map({"수익": -1, "비용": 1})
    candidates[OUTSIDE] = np.select(
        [
            candidates["계정과목"].eq("영업외수익"),
            candidates["계정과목"].eq("감가상각비"),
            ~candidates["계정과목"].isin(EBITDA_ACCOUNTS),
            ~candidates["전표일자"].dt.to_period("M").isin(tb["월"]),
        ],
        ["영업외수익 · Reported EBITDA에 미포함", "D&A · Reported EBITDA에 미포함",
         "Reported EBITDA 구성 계정 외", "해당 월 시산표 누락"],
        default="",
    )
    return candidates.sort_values(["전표일자", "계정과목", DESCRIPTION]).reset_index(drop=True)


def qoe_panel(tb, gl, year, reported, key):
    st.subheader(f"{year}년 EBITDA Bridge")
    st.caption("후보의 증빙과 반복 여부를 검토한 뒤 조정 반영 여부를 체크하세요. 다른 연도의 후보는 사이드바에서 확인할 수 있습니다.")
    all_candidates = detect_candidates(gl, tb)
    candidates = all_candidates[all_candidates["전표일자"].dt.year.eq(year)]
    columns = ["전표일자", "계정과목", DESCRIPTION, "부서", MONEY, DIRECTION, "탐지 근거"]
    outside = candidates[candidates[OUTSIDE].ne("")]
    eligible = candidates[candidates[OUTSIDE].eq("")][columns + [IMPACT]].reset_index(drop=True)
    cost, income = 0.0, 0.0
    if eligible.empty:
        st.info("선택할 수 있는 QoE 후보가 없습니다.")
    else:
        eligible.insert(0, APPROVED, False)
        edited = st.data_editor(
            eligible, key=f"qoe-{key}-{year}", hide_index=True,
            disabled=columns + [IMPACT], num_rows="fixed",
            column_config={
                APPROVED: st.column_config.CheckboxColumn(APPROVED, default=False),
                "전표일자": st.column_config.DateColumn(format="YYYY-MM-DD"),
                MONEY: st.column_config.NumberColumn(format="localized"),
                IMPACT: st.column_config.NumberColumn("조정액 (백만원)", format="localized"),
                DESCRIPTION: st.column_config.TextColumn(width="large"),
            },
        )
        selected = edited[edited[APPROVED]]
        costs = selected[DIRECTION].eq("비용")
        cost = float(selected.loc[costs, MONEY].sum())
        income = float(selected.loc[~costs, MONEY].sum())
        st.caption(f"선택 {len(selected)} / {len(eligible)}건 · 계정·거래방향별 표본 8건 이상에서 Q3 + 1.5 × IQR 초과를 금액 이상치로 탐지합니다.")
    if not outside.empty:
        with st.expander(f"EBITDA 범위 외·자료 미비 후보 {len(outside)}건", expanded=True):
            st.dataframe(outside[columns + [OUTSIDE]], hide_index=True)

    if reported is None:
        st.warning("해당 연도 12개월 시산표가 필요합니다. 연간 EBITDA와 가격 시뮬레이션을 보류합니다.")
        return None
    adjusted = reported + cost - income
    st.plotly_chart(waterfall(
        ["Reported EBITDA", "일회성 비용 가산", "일회성 수익 차감", "Adjusted EBITDA"],
        ["absolute", "relative", "relative", "total"],
        [reported, cost, -income, 0], [reported, cost, -income, adjusted],
    ), theme=None, key="qoe-waterfall")
    return adjusted


def nwc_series(tb):
    periods = pd.period_range(end=tb["월"].iloc[-1], periods=24, freq="M")
    monthly = tb.set_index("월")[["NWC", "매출액"]].reindex(periods)
    pegs = {}
    for label, months in PEG_WINDOWS.items():
        window = monthly["NWC"].tail(months)
        pegs[label] = float(window.mean()) if window.notna().all() else None
    monthly.index = monthly.index.to_timestamp() + pd.offsets.MonthEnd(0)
    monthly["NWC % of Revenue"] = (monthly["NWC"] / monthly["매출액"].where(monthly["매출액"].ne(0))) * 100
    return monthly, pegs


def copy_peg(source, target):
    st.session_state[target] = st.session_state[source]


def show_nwc(monthly, pegs, options, radio_key, slider_key):
    st.subheader("월별 순운전자본 및 기준 Peg")
    st.caption("매출채권 + 재고자산 + 선급비용 − 매입채무 − 미지급비용 − 선수수익 · 단위 백만원")
    for col, (label, peg) in zip(st.columns(3), pegs.items()):
        col.metric(f"{label} 평균 NWC Peg", amount(peg))
    if options:
        selected = st.radio(
            "차트에 표시할 NWC Peg", options, horizontal=True, key=radio_key,
            on_change=copy_peg, args=(radio_key, slider_key),
        )
    else:
        selected = None
    if any(value is None for value in pegs.values()):
        st.caption("해당 기간의 월말 잔액이 모두 확인된 Peg만 선택할 수 있습니다.")

    trend = go.Figure()
    trend.add_bar(
        x=monthly.index, y=monthly["NWC"], name="월말 NWC", marker_color=NAVY,
        hovertemplate="%{x|%Y-%m}<br>월말 NWC %{y:,.1f}<extra></extra>",
    )
    trend.add_scatter(
        x=monthly.index, y=monthly["NWC"].rolling(3, min_periods=3).mean(),
        mode="lines+markers", name="3개월 이동평균", line=dict(color=GREEN, width=3),
        hovertemplate="%{x|%Y-%m}<br>3개월 이동평균 %{y:,.1f}<extra></extra>",
    )
    if selected:
        trend.add_hline(y=pegs[selected], line_dash="dot", line_color=SLATE, annotation_text=f"{selected} Peg")
    trend.update_xaxes(tickformat="%y.%m", dtick="M2")
    trend.update_yaxes(title=UNIT, tickformat=",.0f")
    st.plotly_chart(chart_layout(trend), theme=None, key="nwc-trend")

    st.subheader("매출액 대비 NWC")
    st.caption("월말 NWC ÷ 같은 달 매출액. 매출액이 0이거나 월 자료가 누락되면 공란으로 표시합니다.")
    ratio = go.Figure(go.Scatter(
        x=monthly.index, y=monthly["NWC % of Revenue"], mode="lines+markers",
        line=dict(color=NAVY, width=2.5), marker=dict(size=5),
        hovertemplate="%{x|%Y-%m}<br>NWC / 매출액 %{y:,.1f}%<extra></extra>",
    ))
    ratio.update_xaxes(tickformat="%y.%m", dtick="M2")
    ratio.update_yaxes(ticksuffix="%", tickformat=",.0f")
    st.plotly_chart(chart_layout(ratio, 270), theme=None, key="nwc-percent")


def show_deal(tb, debt, year, adjusted, monthly, pegs, options, radio_key, slider_key, key):
    st.subheader("매매대금 조정 시뮬레이션")
    st.caption("기준 지분가치 = Adjusted EBITDA × 멀티플 − Adjusted Net Debt · 최종 지분가치 = 기준 지분가치 + 클로징 NWC − Target Peg")
    latest_cash = float(tb["현금및현금성자산"].iloc[-1])
    baseline = debt[debt["실사 분류"].eq("순차입금")]
    review = debt[debt["실사 분류"].eq("Debt-like 검토")]
    with st.expander("조정 순차입금에 반영할 항목"):
        chosen = st.multiselect(
            "추가 반영할 Debt-like 항목", review["항목"].tolist(), key=f"debt-{key}",
            help="순차입금 분류는 기본 반영합니다. 추가 항목은 매매계약의 정의를 확인한 뒤 선택하세요.",
        )
        used = debt.assign(반영여부=debt["실사 분류"].eq("순차입금") | debt["항목"].isin(chosen))
        st.dataframe(used.drop(columns="기준일"), hide_index=True, column_config={
            "반영여부": st.column_config.CheckboxColumn("반영 여부"),
            MONEY: st.column_config.NumberColumn(format="localized"),
        })
        st.caption(f"차감하는 최신 월말 현금및현금성자산 {amount(latest_cash)}백만원")
        actual = baseline.set_index("항목")[MONEY]
        differences = [
            name for name, account in CORE_DEBT.items()
            if abs(actual.get(name, 0) - tb[account].iloc[-1]) > 0.0000005
        ]
        if differences:
            st.warning(f"TB와 Debt Schedule의 순차입금 잔액 차이를 확인하세요. 계산에는 Debt Schedule을 적용합니다. {', '.join(differences)}")
    included = baseline[MONEY].sum() + review.loc[review["항목"].isin(chosen), MONEY].sum()
    net_debt = float(included - latest_cash)

    multiple_col, peg_col, closing_col = st.columns(3)
    multiple = multiple_col.slider("EV / EBITDA 멀티플", 6.0, 12.0, 8.5, 0.1, format="%.1fx", key=f"multiple-{key}")
    if not options:
        peg_col.warning("계산 가능한 NWC Peg가 없습니다.")
        return net_debt
    if len(options) == 1:
        chosen_peg = options[0]
        peg_col.select_slider("기준 NWC Peg 선택", options, disabled=True, key=slider_key)
    else:
        chosen_peg = peg_col.select_slider(
            "기준 NWC Peg 선택", options, key=slider_key,
            on_change=copy_peg, args=(slider_key, radio_key),
        )
    latest_nwc = float(monthly["NWC"].iloc[-1])
    limit = float(max(100, np.ceil((monthly["NWC"].abs().max() * 2) / 100) * 100))
    closing = closing_col.slider(
        "클로징 예상 NWC (백만원)", -limit, limit, latest_nwc, 1.0,
        format="%.1f", key=f"closing-{key}",
    )
    if adjusted is None:
        st.warning("연간 Adjusted EBITDA가 확보되면 매매대금을 계산할 수 있습니다.")
        return net_debt

    ev = adjusted * multiple
    base = ev - net_debt
    peg = pegs[chosen_peg]
    adjustment = closing - peg
    equity = base + adjustment
    first, second, third = st.columns(3)
    first.metric("기준 지분가치 (백만원)", amount(base))
    second.metric("NWC 정산 (백만원)", f"{adjustment:+,.1f}" if adjustment else "0")
    third.metric("최종 지분가치 (백만원)", amount(equity), f"{adjustment:+,.1f} {UNIT}")
    st.caption(f"{year}년 EBITDA 적용 · {chosen_peg} Peg {amount(peg)}백만원 · 예상 클로징 NWC {amount(closing)}백만원")
    st.plotly_chart(waterfall(
        ["Enterprise Value", "순차입금 차감", "기준 지분가치", "NWC 정산", "최종 지분가치"],
        ["absolute", "relative", "total", "relative", "total"],
        [ev, -net_debt, 0, adjustment, 0], [ev, -net_debt, base, adjustment, equity],
    ), theme=None, key="deal-waterfall")
    return net_debt


def main():
    st.set_page_config(page_title=TITLE, page_icon="📊", layout="wide")
    st.markdown(STYLE, unsafe_allow_html=True)
    st.markdown(
        f'<div class="fdd-hero"><h1>{TITLE}</h1>'
        '<p>재무제표 대사 · 정상화 EBITDA · 순운전자본 · 매매대금 조정</p></div>',
        unsafe_allow_html=True,
    )
    with st.sidebar:
        st.header("분석 데이터")
        upload = st.file_uploader(
            "Excel 통합문서", type="xlsx",
            help="Monthly_TB, GL_Transactions, Debt_Schedule 시트를 포함하세요. 금액은 백만원 기준입니다.",
        )
        try:
            sample_payload = SAMPLE.read_bytes() if SAMPLE.is_file() else None
            if upload is None and sample_payload is None:
                st.info("app.py와 같은 폴더에 sample_fdd_data.xlsx를 두거나 위에서 Excel을 업로드하세요.")
                st.stop()
            payload = upload.getvalue() if upload is not None else sample_payload
            is_sample = upload is None or payload == sample_payload
            fingerprint = sha256(payload).hexdigest()
            cached = st.session_state.get("fdd_data")
            if cached is None or cached[0] != fingerprint:
                st.session_state["fdd_data"] = (fingerprint, read_workbook(payload))
            tb, gl, debt = st.session_state["fdd_data"][1]
        except InputError as error:
            st.error(str(error))
            st.stop()
        except OSError:
            st.error("샘플 파일을 읽을 수 없습니다. Excel 파일을 직접 선택하세요.")
            st.stop()

        st.caption("기본 샘플 · GL 주요 전표 표본" if is_sample else f"업로드 파일 · {upload.name}")
        st.caption(f"TB {len(tb):,}개월 · GL {len(gl):,}건 · Debt {len(debt):,}항목")
        report_years = sorted(int(year) for year in tb["월"].dt.year.unique())
        year = st.selectbox("QoE 기준 연도", report_years, index=len(report_years) - 1, key=f"year-{fingerprint}")
        full_gl = False if is_sample else st.checkbox(
            "GL이 전수 손익 원장임을 확인", key=f"full-gl-{fingerprint}",
            help="TB 기간의 손익 전표를 모두 포함한 원장일 때 선택하세요.",
        )

    company = tb["회사명"].dropna() if "회사명" in tb else pd.Series(dtype=str)
    name = str(company.iloc[0]).strip() if not company.empty else None
    period = f"{tb['월'].iloc[0]} ~ {tb['월'].iloc[-1]} · 금액 단위 백만원"
    st.caption(f"{name} · {period}" if name else period)
    kpis = st.container()
    tabs = st.tabs(["Data Tie-out", "QoE Bridge", "NWC & Peg", "Deal Price Adjustment"])
    report = tb[tb["월"].dt.year.eq(year)]
    reported = float(report["재계산 EBITDA"].sum()) if len(report) == 12 else None
    monthly, pegs = nwc_series(tb)
    options = [label for label, value in pegs.items() if value is not None]
    radio_key, slider_key = f"peg-radio-{fingerprint}", f"peg-slider-{fingerprint}"
    if options:
        for widget in (radio_key, slider_key):
            if st.session_state.get(widget) not in options:
                st.session_state[widget] = options[0]

    with tabs[0]:
        financial_summary(tb, gl, debt, is_sample, full_gl)
    with tabs[1]:
        adjusted = qoe_panel(tb, gl, year, reported, fingerprint)
    with tabs[2]:
        show_nwc(monthly, pegs, options, radio_key, slider_key)
    with tabs[3]:
        net_debt = show_deal(tb, debt, year, adjusted, monthly, pegs, options, radio_key, slider_key, fingerprint)

    delta = None if adjusted is None or not reported else (adjusted - reported) / abs(reported)
    with kpis:
        one, two, three, four = st.columns(4)
        one.metric(f"{year}년 Reported EBITDA", amount(reported))
        change = None if delta is None else f"{delta:+.2%}" if delta else "0.00%"
        two.metric("Adjusted EBITDA", amount(adjusted), change, delta_color="normal" if delta else "off")
        three.metric("LTM 평균 NWC Peg", amount(pegs["LTM"]))
        four.metric("Adjusted Net Debt", amount(net_debt))


if __name__ == "__main__":
    main()
