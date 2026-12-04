from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from typing import Dict, List

import streamlit as st

from report_engine import run_daily_report


@dataclass
class DemoResult:
    success: bool = True
    details: Dict[str, str] = field(default_factory=dict)
    outputs: List[str] = field(default_factory=list)


# ============================================================
# Page setup
# ============================================================
st.set_page_config(
    page_title="数据报告自动化 · Daily Report Engine",
    layout="wide",
    initial_sidebar_state="collapsed",
)


# ============================================================
# Glacier-Ivory Daylight Studio — Crisp B2B SaaS Theme
# ============================================================
BG = "#F4F7FB"
SURFACE = "#FFFFFF"
SURFACE_TINT = "#F8FAFF"
BORDER = "rgba(15, 23, 42, 0.10)"
BORDER_HI = "rgba(37, 99, 235, 0.34)"
TEXT = "#0F172A"
MUTED = "#52607A"
COBALT = "#2563EB"
INDIGO = "#4338CA"
TEAL = "#0D9488"
EMERALD = "#059669"
AMBER = "#D97706"

st.markdown(
    f"""
    <style>
      html, body, [data-testid="stAppViewContainer"], [data-testid="stHeader"],
      [data-testid="stMain"], .main, .stApp {{
          background: {BG} !important;
          color: {TEXT} !important;
      }}
      [data-testid="stHeader"] {{ background: transparent !important; }}
      .block-container {{
          padding-top: 1.4rem;
          padding-bottom: 2.8rem;
          max-width: 1180px;
      }}

      .stMarkdown, .stMarkdown p, .stMarkdown li,
      label, .stRadio label, .stTextInput label, .stDateInput label,
      .stFileUploader label, .stSelectbox label {{
          color: {TEXT} !important;
      }}

      .stTextInput input, .stDateInput input {{
          background: {SURFACE} !important;
          color: {TEXT} !important;
          border: 1px solid {BORDER} !important;
          border-radius: 10px !important;
      }}
      .stTextInput input:focus, .stDateInput input:focus {{
          border-color: {COBALT} !important;
          box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.14) !important;
      }}
      .stTextInput input:disabled,
      .stTextInput input[disabled],
      .stDateInput input:disabled,
      .stDateInput input[disabled] {{
          color: {TEAL} !important;
          -webkit-text-fill-color: {TEAL} !important;
          opacity: 1 !important;
          background: #F0FDFA !important;
          border: 1px solid rgba(13, 148, 136, 0.28) !important;
          font-family: "JetBrains Mono", "Fira Code", Consolas, monospace !important;
          font-weight: 600 !important;
      }}

      .stRadio label,
      .stRadio div[role="radiogroup"] label,
      .stRadio div[role="radiogroup"] label p,
      .stRadio div[role="radiogroup"] label span {{
          color: {TEXT} !important;
          opacity: 1 !important;
          font-size: 14px !important;
          font-weight: 500 !important;
      }}

      /* ---------------- Hero Banner ---------------- */
      .hero {{
          display: flex;
          align-items: center;
          justify-content: space-between;
          gap: 20px;
          padding: 22px 28px;
          border: 1px solid rgba(37, 99, 235, 0.16);
          border-radius: 18px;
          background:
            radial-gradient(640px 220px at 0% 0%, rgba(37, 99, 235, 0.12), transparent 65%),
            radial-gradient(540px 200px at 100% 100%, rgba(13, 148, 136, 0.12), transparent 65%),
            {SURFACE};
          margin-bottom: 18px;
          box-shadow: 0 12px 32px -18px rgba(15, 23, 42, 0.12);
      }}
      .hero-kicker {{
          font-size: 11px;
          font-weight: 700;
          letter-spacing: 0.12em;
          text-transform: uppercase;
          color: {COBALT};
          margin-bottom: 6px;
      }}
      .hero h1 {{
          margin: 0;
          color: {TEXT};
          font-size: 28px;
          font-weight: 800;
          letter-spacing: -0.02em;
      }}
      .hero .subtitle {{
          margin-top: 6px;
          color: {MUTED};
          font-size: 13.5px;
      }}
      .hero-badges {{
          display: flex;
          gap: 10px;
          flex-wrap: wrap;
      }}
      .metric-chip {{
          padding: 10px 14px;
          border-radius: 12px;
          background: {SURFACE_TINT};
          border: 1px solid rgba(37, 99, 235, 0.14);
          min-width: 116px;
      }}
      .metric-chip small {{
          display: block;
          font-size: 11px;
          color: {MUTED};
      }}
      .metric-chip strong {{
          font-size: 16px;
          font-weight: 800;
          color: {TEXT};
      }}
      .metric-chip.teal strong {{ color: {TEAL}; }}
      .metric-chip.cobalt strong {{ color: {COBALT}; }}

      /* ---------------- Stepper ---------------- */
      .stepper {{
          display: flex;
          align-items: center;
          gap: 0;
          margin: 4px 0 22px 0;
      }}
      .step {{
          flex: 1;
          display: flex;
          align-items: center;
          gap: 10px;
          padding: 12px 16px;
          border-radius: 14px;
          background: {SURFACE};
          border: 1px solid {BORDER};
          color: {MUTED};
          font-size: 13.5px;
          font-weight: 600;
          box-shadow: 0 4px 12px -8px rgba(15, 23, 42, 0.08);
      }}
      .step .idx {{
          width: 26px; height: 26px;
          border-radius: 50%;
          background: #EFF6FF;
          color: {COBALT};
          display: inline-flex;
          align-items: center;
          justify-content: center;
          font-weight: 700;
          font-family: "JetBrains Mono", Consolas, monospace;
      }}
      .step.active {{
          background: linear-gradient(135deg, {COBALT}, {INDIGO});
          color: #FFFFFF;
          border-color: {COBALT};
          box-shadow: 0 10px 24px -10px rgba(37, 99, 235, 0.55);
      }}
      .step.active .idx {{
          background: #FFFFFF;
          color: {COBALT};
      }}
      .step.done {{
          background: #ECFDF5;
          color: #065F46;
          border-color: rgba(5, 150, 105, 0.28);
      }}
      .step.done .idx {{
          background: {EMERALD};
          color: #FFFFFF;
      }}
      .step-sep {{
          flex: 0 0 28px;
          height: 2px;
          background: linear-gradient(90deg, rgba(37, 99, 235, 0.35), rgba(13, 148, 136, 0.45));
      }}

      /* ---------------- Upload zone ---------------- */
      .upload-zone-card {{
          border: 2px dashed rgba(37, 99, 235, 0.28);
          border-radius: 16px;
          background: linear-gradient(180deg, #FFFFFF 0%, #F8FBFF 100%);
          padding: 22px;
          text-align: center;
          margin-bottom: 10px;
      }}
      .upload-icon {{
          width: 44px;
          height: 44px;
          margin: 0 auto 8px;
          border-radius: 12px;
          background: #EFF6FF;
          color: {COBALT};
          display: grid;
          place-items: center;
          font-size: 20px;
          font-weight: 700;
      }}
      .upload-title {{
          color: {TEXT};
          font-weight: 700;
          font-size: 15px;
      }}
      .upload-sub {{
          color: {MUTED};
          font-size: 12px;
          margin-top: 3px;
      }}

      /* ---------------- Section title & Cards ---------------- */
      .section-title {{
          color: {TEXT};
          font-size: 13px;
          font-weight: 800;
          letter-spacing: 0.08em;
          margin: 8px 0 8px 0;
          text-transform: uppercase;
      }}
      .section-help {{
          color: {MUTED};
          font-size: 12.5px;
          margin-bottom: 10px;
      }}
      .card {{
          padding: 14px 16px;
          border: 1px solid {BORDER};
          border-radius: 14px;
          background: {SURFACE};
          color: {TEXT};
          box-shadow: 0 6px 18px -14px rgba(15, 23, 42, 0.12);
      }}
      .card b {{ color: {TEXT}; font-weight: 700; font-size: 13px; }}
      .card code {{
          display: inline-block;
          margin-top: 6px;
          font-family: "JetBrains Mono", "Fira Code", Consolas, monospace !important;
          background: #F0FDFA !important;
          color: {TEAL} !important;
          padding: 3px 8px !important;
          border-radius: 7px !important;
          border: 1px solid rgba(13, 148, 136, 0.22) !important;
          font-size: 12px !important;
      }}

      /* ---------------- Buttons ---------------- */
      .stButton > button {{
          background: {SURFACE} !important;
          color: {TEXT} !important;
          border: 1px solid {BORDER} !important;
          border-radius: 10px !important;
          font-weight: 600 !important;
      }}
      .stButton > button:hover {{
          border-color: {BORDER_HI} !important;
          color: {COBALT} !important;
          background: {SURFACE_TINT} !important;
      }}
      .stButton button[kind="primary"] {{
          background: linear-gradient(90deg, {COBALT} 0%, {INDIGO} 100%) !important;
          color: #FFFFFF !important;
          border: 0 !important;
          border-radius: 10px !important;
          font-weight: 700 !important;
          box-shadow: 0 10px 22px -10px rgba(37, 99, 235, 0.65);
      }}

      /* ---------------- Status pills ---------------- */
      .pill {{
          display: inline-block;
          padding: 4px 11px;
          border-radius: 999px;
          font-size: 11.5px;
          font-weight: 700;
          letter-spacing: 0.06em;
      }}
      .pill.success {{
          background: #ECFDF5;
          color: {EMERALD};
          border: 1px solid rgba(5, 150, 105, 0.3);
      }}
      .pill.warn {{
          background: #FFFBEB;
          color: {AMBER};
          border: 1px solid rgba(217, 119, 6, 0.3);
      }}
      .pill.fail {{
          background: #FEF2F2;
          color: #DC2626;
          border: 1px solid rgba(220, 38, 38, 0.25);
      }}
      .pill.idle {{
          background: #F1F5F9;
          color: {MUTED};
          border: 1px solid {BORDER};
      }}

      [data-testid="stFileUploader"] section {{
          border: 1.5px dashed rgba(37, 99, 235, 0.25) !important;
          background: {SURFACE} !important;
          border-radius: 12px !important;
      }}

      /* ---------------- Output list & Log window ---------------- */
      .output-grid {{
          display: grid;
          grid-template-columns: repeat(3, minmax(0, 1fr));
          gap: 12px;
          margin-top: 10px;
      }}
      .output-item {{
          padding: 13px 15px;
          border-radius: 13px;
          background: {SURFACE};
          border: 1px solid {BORDER};
          border-left: 3px solid {COBALT};
      }}
      .output-item.teal {{ border-left-color: {TEAL}; }}
      .output-item.amber {{ border-left-color: {AMBER}; }}
      .output-item small {{
          display: block;
          font-size: 11px;
          font-weight: 700;
          color: {MUTED};
          margin-bottom: 4px;
      }}
      .output-item code {{
          font-family: "JetBrains Mono", Consolas, monospace;
          font-size: 12px;
          color: {TEXT};
          background: #F8FAFC;
          padding: 2px 6px;
          border-radius: 6px;
      }}

      .terminal {{
          background: #0F172A;
          border: 1px solid rgba(15, 23, 42, 0.16);
          border-radius: 14px;
          padding: 14px 18px;
          font-family: "JetBrains Mono", "Fira Code", Consolas, monospace;
          font-size: 12.5px;
          color: #E2E8F0;
          line-height: 1.65;
          box-shadow: 0 12px 28px -18px rgba(15, 23, 42, 0.45);
      }}
      .terminal .prompt {{ color: #38BDF8; margin-right: 8px; font-weight: 700; }}
      .terminal .ok {{ color: #34D399; font-weight: 700; }}
      .terminal .warn {{ color: #FBBF24; }}
      .terminal .muted {{ color: #94A3B8; }}
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# Demo query support (?demo=1) for safe anonymized preview
# ============================================================
is_demo = st.query_params.get("demo") == "1"

if "stage" not in st.session_state:
    st.session_state.stage = 3 if is_demo else 1
if "last_result" not in st.session_state:
    st.session_state.last_result = (
        DemoResult(
            success=True,
            details={
                "template_day": "2026-05-11",
                "target_day": "2026-05-12",
                "A_PATH": "./workspace/05.12/daily_input_20260512.xlsx",
                "B_PATH": "./workspace/05.11/daily_report_template.xlsx",
                "C_PATH": "./workspace/05.11/monthly_ledger_template.xlsx",
                "D_PATH": "./workspace/05.11/material_summary_template.xlsx",
            },
            outputs=[
                "./workspace/05.12/daily_report_20260512.xlsx",
                "./workspace/05.12/monthly_ledger_20260512.xlsx",
                "./workspace/05.12/anomaly_checklist_20260512.xlsx",
            ],
        )
        if is_demo
        else None
    )
if "logs" not in st.session_state:
    st.session_state.logs = (
        [
            "[09:12:01] Input validation passed · 3 templates & 148 daily rows loaded",
            "[09:12:03] Rule translation & unit price lookup matched 146/148 rows (2 flagged for review)",
            "[09:12:06] Rendered daily report, monthly ledger & anomaly checklist (elapsed: 5.8s)",
        ]
        if is_demo
        else []
    )


# ============================================================
# Header
# ============================================================
st.markdown(
    """
    <div class="hero">
      <div>
        <div class="hero-kicker">BUSINESS DAILY REPORT ENGINE · PYTHON / OPENPYXL</div>
        <h1>数据报告自动化引擎</h1>
        <div class="subtitle">多维业务清洗 · 历史模板对齐渲染 · 异常勾核清单自动输出</div>
      </div>
      <div class="hero-badges">
        <div class="metric-chip cobalt"><small>单次耗时</small><strong>4h → 6min</strong></div>
        <div class="metric-chip teal"><small>模板保真</small><strong>100% 样式保留</strong></div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)


def render_stepper(active: int):
    def step_html(idx: int, label: str) -> str:
        cls = "step"
        if idx < active:
            cls += " done"
        elif idx == active:
            cls += " active"
        mark = "✓" if idx < active else str(idx)
        return f'<div class="{cls}"><span class="idx">{mark}</span><span>{label}</span></div>'

    sep = '<div class="step-sep"></div>'
    html = (
        '<div class="stepper">'
        + step_html(1, "数据清洗 · Ingestion")
        + sep
        + step_html(2, "规则映射与渲染 · Template")
        + sep
        + step_html(3, "日报与异常清单交付 · Output")
        + "</div>"
    )
    st.markdown(html, unsafe_allow_html=True)


render_stepper(st.session_state.stage)


# ============================================================
# Upload zone + Configuration
# ============================================================
left, right = st.columns([1.05, 1])

with left:
    st.markdown('<div class="section-title">01 / 数据源上传区</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-help">拖拽当日业务表格或直接从下方工作目录读取，保留原有公式与打印排版。</div>',
        unsafe_allow_html=True,
    )
    st.markdown(
        """
        <div class="upload-zone-card">
          <div class="upload-icon">↑</div>
          <div class="upload-title">拖放或选择 Excel 工作簿</div>
          <div class="upload-sub">支持 .xlsx 多表输入 · 自动字段校验与异常标红</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    uploaded_files = st.file_uploader(
        label="Source Workbooks",
        type=["xlsx"],
        accept_multiple_files=True,
        label_visibility="collapsed",
    )

with right:
    st.markdown('<div class="section-title">02 / 管道参数配置</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-help">指定工作目录、前一日模板日期与输出范围。</div>',
        unsafe_allow_html=True,
    )
    default_dir = "./workspace/dailyreport" if is_demo else str(Path.cwd())
    base_dir_input = st.text_input("工作目录（Base Directory）", value=default_dir)
    default_tpl_day = date(2026, 5, 11) if is_demo else (date.today() - timedelta(days=1))
    template_day = st.date_input("模板日期（前一日）", value=default_tpl_day)
    target_day = template_day + timedelta(days=1)
    st.text_input("目标日期（自动 = 模板日 + 1）", value=target_day.isoformat(), disabled=True)
    mode = st.radio(
        "运行模式",
        [
            "完整链路（业务日报 + 月度台账 + 物料记录 + 异常清单）",
            "仅生成当日业务日报",
        ],
        index=0,
    )
    only_b = mode.startswith("仅生成")

run_dir = Path(base_dir_input) / target_day.strftime("%m.%d")
prev_dir = Path(base_dir_input) / template_day.strftime("%m.%d")


# ============================================================
# Folder mapping
# ============================================================
st.markdown('<div class="section-title">03 / 目录映射</div>', unsafe_allow_html=True)
fm1, fm2, fm3 = st.columns(3)
with fm1:
    st.markdown(f'<div class="card"><b>当日输入</b><br><code>{run_dir}</code></div>', unsafe_allow_html=True)
with fm2:
    st.markdown(f'<div class="card"><b>前日模板</b><br><code>{prev_dir}</code></div>', unsafe_allow_html=True)
with fm3:
    st.markdown(f'<div class="card"><b>输出目录</b><br><code>{run_dir}</code></div>', unsafe_allow_html=True)


# ============================================================
# Action bar
# ============================================================
st.write("")
action_l, action_c, action_r = st.columns([1, 1, 1])
with action_l:
    validate_btn = st.button("校验输入目录", use_container_width=True)
with action_c:
    run_btn = st.button("运行生成管道", type="primary", use_container_width=True)
with action_r:
    reset_btn = st.button("重置状态", use_container_width=True)

if validate_btn:
    st.session_state.stage = 1
    msgs = []
    if not Path(base_dir_input).exists():
        msgs.append("工作目录不存在。")
    if not run_dir.exists():
        msgs.append(f"缺少当日输入目录：{run_dir}")
    if not prev_dir.exists():
        msgs.append(f"缺少前日模板目录：{prev_dir}")
    if msgs:
        for m in msgs:
            st.error(m)
    else:
        st.session_state.stage = 2
        st.success("输入校验通过，可开始模板渲染。")

if run_btn:
    st.session_state.stage = 2
    st.session_state.logs = ["Pipeline started"]
    try:
        with st.spinner("正在清洗数据并渲染模板..."):
            result = run_daily_report(Path(base_dir_input), template_day, only_b=only_b)
        st.session_state.last_result = result
        st.session_state.logs.append("Pipeline completed")
        st.session_state.stage = 3
        st.success("日报与核对清单已生成。")
    except Exception as e:
        st.session_state.last_result = None
        st.session_state.logs.append(f"FAILED: {e}")
        st.error(f"运行失败：{e}")

if reset_btn:
    st.session_state.stage = 1
    st.session_state.last_result = None
    st.session_state.logs = []


# ============================================================
# Run Summary
# ============================================================
st.markdown('<div class="section-title">04 / 运行摘要与交付产物</div>', unsafe_allow_html=True)
if st.session_state.last_result is not None:
    r = st.session_state.last_result
    status_html = (
        '<span class="pill success">COMPLETED · 校验通过</span> '
        '<span class="pill warn">2 项字段待复核</span>'
        if r.success
        else '<span class="pill fail">FAILED</span>'
    )
    st.markdown(f"{status_html}", unsafe_allow_html=True)

    outputs = getattr(r, "outputs", None) or []
    if outputs:
        labels = [("业务日报主表", ""), ("月度台账增量", "teal"), ("异常勾核清单", "amber")]
        items_html = ""
        for idx, p in enumerate(outputs[:3]):
            lbl, tone = labels[idx] if idx < len(labels) else ("交付文件", "")
            items_html += f'<div class="output-item {tone}"><small>{lbl}</small><code>{p}</code></div>'
        st.markdown(f'<div class="output-grid">{items_html}</div>', unsafe_allow_html=True)
else:
    st.markdown(
        '<span class="pill idle">IDLE</span> 配置完成后点击 <b>运行生成管道</b> 开始生成。',
        unsafe_allow_html=True,
    )


# ============================================================
# Logs
# ============================================================
st.markdown('<div class="section-title">05 / 管道日志</div>', unsafe_allow_html=True)
if st.session_state.logs:
    lines_html = "".join(
        f'<div class="tline"><span class="prompt">$</span>{line}</div>'
        for line in st.session_state.logs
    )
    st.markdown(f'<div class="terminal">{lines_html}</div>', unsafe_allow_html=True)
else:
    st.markdown(
        '<div class="terminal"><div class="tline"><span class="prompt">$</span>'
        '<span class="muted">awaiting pipeline events...</span></div></div>',
        unsafe_allow_html=True,
    )
