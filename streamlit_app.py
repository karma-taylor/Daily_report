from datetime import date, timedelta

from pathlib import Path



import streamlit as st



from report_engine import run_daily_report





st.set_page_config(page_title="Daily Report Generator", layout="wide")

title_l, title_c, title_r = st.columns([1, 2, 1])

with title_c:

    st.markdown(

        "<h1 style='text-align:center; margin-bottom:0.25rem;'>营地维护每日报告生成器</h1>",

        unsafe_allow_html=True,

    )



base_dir_default = Path(r"E:\ai\dailyreport")



top_l, top_r = st.columns([5, 2])

with top_r:

    show_details = st.toggle("Details", value=True)



main_l, main_c, main_r = st.columns([1, 2, 1])

with main_c:

    st.subheader("Main Configuration")

    base_dir_input = st.text_input("Base Directory", value=str(base_dir_default))

    template_day = st.date_input("Template Day (Previous Day)", value=date.today() - timedelta(days=1))

    target_day = template_day + timedelta(days=1)

    st.text_input("Target Day (Auto = Template + 1)", value=target_day.isoformat(), disabled=True)



    mode = st.radio(

        "Run Mode",

        ["Full Run (Maintenance Daily Report + Monthly Maintenance Record + Material Record)", "Maintenance Daily Report only"],

        index=0,

    )

    only_b = mode.startswith("Maintenance Daily Report only")



    run_dir = Path(base_dir_input) / target_day.strftime("%m.%d")

    prev_dir = Path(base_dir_input) / template_day.strftime("%m.%d")



    st.markdown("**Folder Mapping (auto)**")

    st.write(f"- Input A (Daily Input Workbook): `{run_dir}`")

    st.write(f"- Template Reports (from previous day): `{prev_dir}`")

    st.write(f"- Output Folder: `{run_dir}`")



if "last_result" not in st.session_state:

    st.session_state.last_result = None

if "logs" not in st.session_state:

    st.session_state.logs = []



c1, c2, c3 = st.columns([1, 1, 1])

validate_btn = c1.button("Validate Inputs")

btn_l, btn_c, btn_r = c2.columns([1, 3, 1])

run_btn = btn_c.button("工作！！！", type="primary", use_container_width=True)



if validate_btn:

    msgs = []

    if not Path(base_dir_input).exists():

        msgs.append("Base directory does not exist.")

    if not run_dir.exists():

        msgs.append(f"Target folder missing: {run_dir}")

    if not prev_dir.exists():

        msgs.append(f"Template folder missing: {prev_dir}")

    if msgs:

        for m in msgs:

            st.error(m)

    else:

        st.success("Input validation passed.")



if run_btn:

    st.session_state.logs = []

    st.session_state.logs.append("Validation started")

    try:

        with st.spinner("Running..."):

            result = run_daily_report(Path(base_dir_input), template_day, only_b=only_b)

        st.session_state.last_result = result

        st.session_state.logs.append("Generation completed")

        st.success("Generation complete.")

        for p in result.outputs:

            st.write(f"- `{p}`")

    except Exception as e:

        st.session_state.last_result = None

        st.session_state.logs.append(f"FAILED: {e}")

        st.error(f"Generation failed: {e}")



if show_details:

    st.divider()

    st.subheader("Run Summary")

    if st.session_state.last_result:

        r = st.session_state.last_result

        st.write(f"- Status: {'SUCCESS' if r.success else 'FAILED'}")

        if r.details:

            st.write(f"- Template Day: `{r.details.get('template_day','')}`")

            st.write(f"- Target Day: `{r.details.get('target_day','')}`")

            st.write(f"- A Source: `{r.details.get('A_PATH','')}`")

            st.write(f"- B Template: `{r.details.get('B_PATH','')}`")

            st.write(f"- C Template: `{r.details.get('C_PATH','')}`")

            st.write(f"- D Template: `{r.details.get('D_PATH','')}`")

    else:

        st.write("No run yet.")



    st.subheader("Logs")

    if st.session_state.logs:

        for line in st.session_state.logs:

            st.write(f"- {line}")

    else:

        st.write("No logs.")

