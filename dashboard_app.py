import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from datetime import datetime
from io import BytesIO
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
import os
from pandas.util import hash_pandas_object
from auth_helper import login, signup, logout, get_current_user, verify_token


# ============================================================
# CSS (MUST BE DEFINED BEFORE ANY CALLS)
# ============================================================

def inject_css():
    st.markdown(
        """
        <style>
        body, .stApp {
            background-color: #050811;
            color: #E5E7EB;
        }
        .main > div {
            padding-top: 0rem;
        }
        .fiq-navbar {
            background-color: #020617;
            padding: 0.75rem 1.25rem;
            border-bottom: 1px solid #111827;
            display: flex;
            justify-content: space-between;
            align-items: center;
            position: sticky;
            top: 0;
            z-index: 999;
        }
        .fiq-navbar-left {
            display: flex;
            align-items: center;
            gap: 0.5rem;
        }
        .fiq-logo-badge {
            width: 32px;
            height: 32px;
            border-radius: 8px;
            background: linear-gradient(135deg, #2563EB, #38BDF8);
            display: flex;
            align-items: center;
            justify-content: center;
            color: #FFFFFF;
            font-weight: 700;
            font-size: 16px;
        }
        .fiq-title {
            font-size: 20px;
            font-weight: 700;
            color: #F9FAFB;
        }
        .fiq-subtitle {
            font-size: 12px;
            color: #9CA3AF;
        }
        .fiq-navbar-right {
            display: flex;
            gap: 0.6rem;
            align-items: center;
        }
        .fiq-badge {
            padding: 4px 10px;
            border-radius: 999px;
            font-size: 11px;
            border: 1px solid #1F2937;
            background-color: #020617;
            color: #E5E7EB;
        }
        .fiq-kpi-card {
            background-color: #020617;
            padding: 0.85rem 1rem;
            border-radius: 10px;
            box-shadow: 0 8px 24px rgba(0,0,0,0.55);
            border: 1px solid #111827;
        }
        .fiq-kpi-label {
            font-size: 11px;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: #9CA3AF;
            margin-bottom: 0.15rem;
        }
        .fiq-kpi-value {
            font-size: 20px;
            font-weight: 700;
            color: #F9FAFB;
        }
        .fiq-kpi-sub {
            font-size: 11px;
            color: #6B7280;
        }
        .fiq-card {
            background-color: #020617;
            padding: 1rem;
            border-radius: 10px;
            box-shadow: 0 8px 24px rgba(0,0,0,0.55);
            border: 1px solid #111827;
        }
        .fiq-section-title {
            font-size: 16px;
            font-weight: 600;
            color: #F9FAFB;
            margin-bottom: 0.25rem;
        }
        .fiq-section-subtitle {
            font-size: 12px;
            color: #9CA3AF;
            margin-bottom: 0.5rem;
        }
        .fiq-kpi-container {
            animation: fadein 0.5s ease-out;
        }
        @keyframes fadein {
            from { opacity: 0; transform: translateY(4px); }
            to { opacity: 1; transform: translateY(0); }
        }
        .fiq-date-pill {
            background-color: #020617;
            padding: 6px 12px;
            border-radius: 6px;
            color: #9CA3AF;
            font-size: 12px;
            text-align: right;
            border: 1px solid #111827;
        }
        .stPlotlyChart {
            background-color: transparent !important;
        }
        ::-webkit-scrollbar {
            width: 8px;
        }
        ::-webkit-scrollbar-track {
            background: #020617;
        }
        ::-webkit-scrollbar-thumb {
            background: #111827;
        }
        ::-webkit-scrollbar-thumb:hover {
            background: #1F2937;
        }
        </style>
        """,
        unsafe_allow_html=True
    )


# ============================================================
# AUTH GATE
# ============================================================

def auth_gate():
    """Return user dict if logged in, otherwise show login/signup UI."""
    user = get_current_user()
    if user:
        return user

    inject_css()

    def success_popup(message: str):
     st.markdown(f"""
        <style>
            @keyframes slideDown {{
                0% {{ transform: translateY(-20px); opacity: 0; }}
                100% {{ transform: translateY(0px); opacity: 1; }}
            }}

            .popup-success {{
                background: linear-gradient(135deg, #22c55e, #16a34a);
                padding: 14px 22px;
                border-radius: 10px;
                margin: 10px 0 25px 0;
                color: white;
                font-weight: 600;
                box-shadow: 0 10px 28px rgba(0,0,0,0.6);
                animation: slideDown 0.35s ease-out forwards;
                border: 1px solid rgba(255,255,255,0.15);
                font-size: 14px;
            }}
        </style>

        <div class="popup-success">{message}</div>
    """, unsafe_allow_html=True)


    # NAVBAR (login screen)
    st.markdown(
        """
        <div class="fiq-navbar">
            <div class="fiq-navbar-left">
                <div class="fiq-logo-badge">FQ</div>
                <div>
                    <div class="fiq-title">Factory IQ</div>
                    <div class="fiq-subtitle">Secure Login</div>
                </div>
            </div>
            <div class="fiq-navbar-right">
                <div class="fiq-badge">Access restricted</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### Welcome")
    st.write("Log in or create an account to access Factory IQ.")

    tab_login, tab_signup = st.tabs(["Login", "Create Account"])

    # LOGIN
    with tab_login:
        with st.form("login_form"):
            email = st.text_input("Work Email")
            password = st.text_input("Password", type="password")
            token = st.text_input("Access Token", type="password")
            submitted = st.form_submit_button("Log in")

        if submitted:
            resp, err = login(email, password, token)
            if resp:
                st.success("Logged in. Loading dashboard…")
                st.rerun()
            else:
                st.error(err or "Login failed.")

    # SIGNUP
    with tab_signup:
        with st.form("signup_form"):
            email_s = st.text_input("Email")
            password_s = st.text_input("Password", type="password")
            company = st.text_input("Factory / Company name")
            role = st.text_input("Your role")
            token_s = st.text_input("Access Token")
            submitted_s = st.form_submit_button("Sign up")

        if submitted_s:
            if not email_s or not password_s or not token_s:
                st.error("All fields are required for signup.")
            else:
                ok, err = verify_token(email_s, token_s)
                if not ok:
                    st.error(err)
                else:
                    ok2, err2 = signup(email_s, password_s, company, role, token_s)
                    if ok2:
                        st.success(
                            "Account created successfully. "
                            "Check your email inbox for the verification link, "
                            "then return here and log in from the Login tab."
                        )
                        # IMPORTANT: no st.rerun() here, so you actually see the message
                    else:
                        st.error(err2 or "Signup failed.")



# ============================================================
# MAIN DASHBOARD ENTRY
# ============================================================

def show_dashboard():
    # hide Streamlit's detailed traceback UI
    st.set_option("client.showErrorDetails", False)

    user = auth_gate()
    if not user:
        st.stop()
    _show_dashboard(user)


# ============================================================
# INTERNAL DASHBOARD FUNCTION
# ============================================================

def _show_dashboard(user):
    inject_css()

    # ---------- SESSION / LOGOUT IN SIDEBAR ----------
    st.sidebar.markdown("### Session")
    st.sidebar.caption(f"Signed in as: {user.get('email')}")

    if st.sidebar.button("Logout", key="logout_click_sidebar"):
        st.session_state.show_sidebar_logout_confirm = True

    if st.session_state.get("show_sidebar_logout_confirm", False):
        st.sidebar.warning("Are you sure you want to logout?")

        colA, colB = st.sidebar.columns(2)
        if colA.button("Yes", key="sidebar_logout_yes"):
            st.session_state.clear()
            logout()
            st.session_state.show_sidebar_logout_confirm = False
            st.rerun()

        if colB.button("No", key="sidebar_logout_no"):
            st.session_state.show_sidebar_logout_confirm = False

    # --------------------------------------
    # SIDEBAR: DATA MODE, UPLOAD, TEMPLATE, NAV
    # --------------------------------------
    st.sidebar.markdown("### Factory IQ Controls")

    mode = st.sidebar.radio(
        "Data Mode",
        ["Upload File", "Enter Data Manually"],
        key="data_mode_radio_main",   # avoid duplicate key issues
    )

    uploaded_file = None
    if mode == "Upload File":
        uploaded_file = st.sidebar.file_uploader("Upload Excel / CSV", type=["csv", "xlsx"])
    else:
        st.sidebar.info("Use the editable table in the main panel to enter data manually.")

    st.sidebar.markdown("---")
    st.sidebar.markdown("### Tools")

    st.sidebar.download_button(
        label="⬇ Download Excel Template (Manufacturing)",
        data=generate_dropdown_excel_template(),
        file_name="FactoryIQ_Template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    page = st.sidebar.radio(
        "Navigation",
        [
            "Executive Overview", "Production Efficiency", "Quality & Rework",
            "Downtime & Maintenance", "Cost & Energy", "AI Recommendations",
            "Data Library", "Comparison Dashboard"
        ],
        key="nav_selector"
    )

    # --------------------------------------
    # LOAD DATA (UPLOAD OR MANUAL)
    # --------------------------------------
    if mode == "Upload File":
        if uploaded_file:
            if uploaded_file.name.endswith(".csv"):
                df = pd.read_csv(uploaded_file)
            else:
                df = pd.read_excel(uploaded_file)
            st.toast("File uploaded successfully.", icon="✅")
        else:
            # still show navbar with user + logout but no data
            ## render_navbar("Upload File", pd.DataFrame(), None, user)
            st.info("Upload a file from the left to begin.")
            st.stop()
    else:
        if "manual_df" not in st.session_state:
            st.session_state.manual_df = create_empty_dataframe()

        render_navbar("Manual Entry", st.session_state.manual_df, "Date", user)

        st.subheader("Enter Factory Data Manually")
        edited_df = st.data_editor(
            st.session_state.manual_df,
            num_rows="dynamic",
            use_container_width=True,
            height=480,
            column_config={
                "Shift": st.column_config.SelectboxColumn(
                    "Shift", options=["A", "B", "C"], required=False
                ),
                "DowntimeReason": st.column_config.SelectboxColumn(
                    "DowntimeReason",
                    options=[
                        "Mechanical", "Electrical", "Power Failure",
                        "Material Shortage", "Operator Error", "Planned Maintenance"
                    ],
                    required=False
                )
            }
        )

        if st.button("Save & Analyze", type="primary"):
            st.session_state.manual_df = edited_df
            df = edited_df
            st.success("Manual data saved. Analytics loaded below.")
        else:
            st.info("Edit the table and click 'Save & Analyze' to run analytics.")
            st.stop()

    # From here: df is active (upload or manual)

    # --------------------------------------
    # AUTO MAPPING + ROLE CONFIG PANEL
    # --------------------------------------
    auto_mapping = auto_map_columns(df)

    st.sidebar.markdown("---")
    st.sidebar.subheader("Column Role Configuration")

    all_cols = list(df.columns)

    def pick_with_default(label, key_name, auto_key=None):
        pre = None
        if auto_key and auto_mapping.get(auto_key) in all_cols:
            pre = auto_mapping[auto_key]
        options = ["(None)"] + all_cols
        if pre and pre in all_cols:
            index = options.index(pre)
        else:
            index = 0
        selected = st.sidebar.selectbox(label, options=options, index=index, key=key_name)
        return None if selected == "(None)" else selected

    ROLE_MAP = {
        "date": pick_with_default("Date Column", "role_date", "date"),
        "units": pick_with_default("Units / Output Column", "role_units", "units"),
        "defects": pick_with_default("Defects / Scrap Column", "role_defects", "defects"),
        "downtime": pick_with_default("Downtime (mins) Column", "role_downtime", "downtime"),
        "cost": pick_with_default("Cost per Unit Column", "role_cost", "costperunit"),
        "energy": pick_with_default("Energy (kWh) Column", "role_energy", "energy"),
        "line": pick_with_default("Line / Zone Column (optional)", "role_line", "line"),
        "machine": pick_with_default("Machine Column (optional)", "role_machine", "machine"),
        "downtime_reason": pick_with_default("Downtime Reason Column (optional)", "role_dt_reason", "downtime_reason"),
    }

    # Clean data
    df_clean, cleaning_report = clean_dataframe(df, auto_mapping, ROLE_MAP)
    df = df_clean

    date_col = ROLE_MAP.get("date")
    if date_col and date_col in df.columns:
        try:
            df[date_col] = pd.to_datetime(df[date_col], errors="coerce").dt.date
        except Exception:
            st.warning("Could not fully normalize the Date column; some rows may be NaT.")

    # Autosave
    saved_path = autosave_dataset(df, date_col)

    # Navbar with updated df (single, main navbar including logout)
    render_navbar(
        "Upload File" if mode == "Upload File" else "Manual Entry",
        df,
        date_col,
        user
    )

    # --------------------------------------
    # METRICS
    # --------------------------------------
    metrics = compute_metrics(df, ROLE_MAP)

    total_units = metrics["total_units"]
    total_defects = metrics["total_defects"]
    defect_rate = metrics["defect_rate"]
    total_downtime = metrics["total_downtime"]
    avg_cost = metrics["avg_cost"]
    avg_energy = metrics["avg_energy"]

    # --------------------------------------
    # KPI HEADER
    # --------------------------------------
    if page not in ["Data Library", "Comparison Dashboard"]:
        header_left, header_right = st.columns([3, 1])
        with header_left:
            st.markdown(
                "<div class='fiq-section-title'>Live KPIs</div>",
                unsafe_allow_html=True
            )
        with header_right:
            if date_col and date_col in df.columns and not df.empty:
                try:
                    dmin = pd.to_datetime(df[date_col], errors="coerce").min()
                    dmax = pd.to_datetime(df[date_col], errors="coerce").max()
                    if pd.notna(dmin) and pd.notna(dmax):
                        st.markdown(
                            f"<div class='fiq-date-pill'>Date Range:<br>{dmin.date()} → {dmax.date()}</div>",
                            unsafe_allow_html=True
                        )
                except Exception:
                    pass

        st.markdown("<div class='fiq-kpi-container'>", unsafe_allow_html=True)
        kpi_cards(metrics)
        st.markdown("</div>", unsafe_allow_html=True)

        with st.expander("Data Cleaning & Validation Report", expanded=False):
            if cleaning_report.empty:
                st.write("No major issues detected in the current dataset.")
            else:
                st.dataframe(cleaning_report, use_container_width=True)

        st.markdown("")

    # ======================================================
    # EXECUTIVE OVERVIEW
    # ======================================================
    if page == "Executive Overview":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Executive Overview</div>"
            "<div class='fiq-section-subtitle'>Production vs targets and high-level downtime distribution.</div></div>",
            unsafe_allow_html=True
        )

        units_col = ROLE_MAP.get("units")
        target_col = auto_mapping.get("target")
        dt_col = ROLE_MAP.get("downtime")
        dt_reason_col = ROLE_MAP.get("downtime_reason")

        col_chart, col_pie = st.columns((2, 1))

        # Output vs target
        with col_chart:
            st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
            if date_col and units_col and date_col in df.columns and units_col in df.columns:
                cols_to_use = [units_col]
                if target_col and target_col in df.columns:
                    cols_to_use.append(target_col)
                prod_trend = (
                    df.groupby(date_col)[cols_to_use]
                    .sum()
                    .reset_index()
                    .sort_values(by=date_col)
                )
                rename_map = {units_col: "Output"}
                if target_col in prod_trend.columns:
                    rename_map[target_col] = "Target"
                prod_trend = prod_trend.rename(columns=rename_map)
                y_cols = list(rename_map.values())
                fig = px.line(
                    prod_trend,
                    x=date_col,
                    y=y_cols,
                    labels={"value": "Units", date_col: "Date", "variable": "Metric"},
                    title="Output vs Target (if available)"
                )
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Time-series output chart unavailable — map Date + Output in sidebar.")
            st.markdown("</div>", unsafe_allow_html=True)

        # Downtime by reason
        with col_pie:
            st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
            if dt_col and dt_col in df.columns and dt_reason_col and dt_reason_col in df.columns:
                downtime_p = df.groupby(dt_reason_col)[dt_col].sum().reset_index()
                fig2 = px.pie(
                    downtime_p,
                    names=dt_reason_col,
                    values=dt_col,
                    hole=0.45,
                    title="Downtime by Reason"
                )
                st.plotly_chart(fig2, use_container_width=True)
            else:
                st.info("Downtime by reason chart unavailable — map Downtime + Reason columns.")
            st.markdown("</div>", unsafe_allow_html=True)

        # Narrative summary
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Narrative Summary</div>"
            "<div class='fiq-section-subtitle'>Plain-language summary of how this dataset is behaving.</div></div>",
            unsafe_allow_html=True
        )

        lines = []
        if total_units is not None:
            lines.append(f"Total output in this dataset is {total_units:,} units.")
        if total_defects is not None and defect_rate is not None:
            lines.append(f"Total recorded defects: {total_defects:,} ({defect_rate}% of output).")
        if total_downtime is not None:
            lines.append(f"Total tracked downtime: {total_downtime} minutes.")
        if avg_cost is not None:
            lines.append(f"Average cost per unit is ~₹{avg_cost}.")
        if avg_energy is not None:
            lines.append(f"Average energy per record is {avg_energy} kWh.")

        if lines:
            st.success(" ".join(lines))
        else:
            st.info("Map at least Output and Defects in the sidebar to see a narrative summary.")

    # ======================================================
    # PRODUCTION EFFICIENCY
    # ======================================================
    elif page == "Production Efficiency":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Production Efficiency</div>"
            "<div class='fiq-section-subtitle'>Output by lines or machines.</div></div>",
            unsafe_allow_html=True
        )

        units_col = ROLE_MAP.get("units")
        line_col = ROLE_MAP.get("line")

        st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
        if units_col and units_col in df.columns and line_col and line_col in df.columns:
            line_prod = (
                df.groupby(line_col)[units_col]
                .sum()
                .reset_index()
                .sort_values(by=units_col, ascending=False)
            )
            fig = px.bar(
                line_prod,
                x=line_col,
                y=units_col,
                labels={line_col: "Line / Zone", units_col: "Output"},
                title="Output by Line / Zone"
            )
            st.plotly_chart(fig, use_container_width=True)
            st.subheader("Top Lines / Zones")
            st.dataframe(line_prod.head(10), use_container_width=True)
        else:
            st.info("Map an Output and Line / Zone column to see production breakdown.")
        st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # QUALITY & REWORK
    # ======================================================
    elif page == "Quality & Rework":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Quality & Rework</div>"
            "<div class='fiq-section-subtitle'>Defects and scrap trends across time and structure.</div></div>",
            unsafe_allow_html=True
        )

        defects_col = ROLE_MAP.get("defects")
        line_col = ROLE_MAP.get("line")
        machine_col = ROLE_MAP.get("machine")

        st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
        if defects_col and defects_col in df.columns and date_col and date_col in df.columns:
            defect_trend = (
                df.groupby(date_col)[defects_col]
                .sum()
                .reset_index()
                .sort_values(by=date_col)
            )
            fig = px.line(
                defect_trend,
                x=date_col,
                y=defects_col,
                title="Defects Over Time",
                labels={defects_col: "Defects", date_col: "Date"}
            )
            st.plotly_chart(fig, use_container_width=True)

            if line_col and line_col in df.columns:
                defects_by_line = (
                    df.groupby(line_col)[defects_col]
                    .sum()
                    .reset_index()
                    .sort_values(by=defects_col, ascending=False)
                )
                fig2 = px.bar(
                    defects_by_line,
                    x=line_col,
                    y=defects_col,
                    title="Defects by Line / Zone",
                    labels={line_col: "Line / Zone", defects_col: "Defects"}
                )
                st.plotly_chart(fig2, use_container_width=True)

            st.subheader("Sample Quality Records")
            cols_show = [c for c in [date_col, line_col, machine_col, defects_col] if c and c in df.columns]
            if cols_show:
                st.dataframe(df[cols_show].head(30), use_container_width=True)
            else:
                st.info("Not enough fields (Line, Machine, Defects) to show sample rows.")
        else:
            st.info("Map a Defects column (and Date) to see quality analytics.")
        st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # DOWNTIME & MAINTENANCE
    # ======================================================
    elif page == "Downtime & Maintenance":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Downtime & Maintenance</div>"
            "<div class='fiq-section-subtitle'>Where time is being lost and which assets hurt most.</div></div>",
            unsafe_allow_html=True
        )

        dt_col = ROLE_MAP.get("downtime")
        dt_reason_col = ROLE_MAP.get("downtime_reason")
        machine_col = ROLE_MAP.get("machine")

        st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
        if dt_col and dt_col in df.columns and date_col and date_col in df.columns:
            downtime_trend = (
                df.groupby(date_col)[dt_col]
                .sum()
                .reset_index()
                .sort_values(by=date_col)
            )
            fig = px.line(
                downtime_trend,
                x=date_col,
                y=dt_col,
                title="Total Downtime Over Time",
                labels={dt_col: "Downtime (mins)", date_col: "Date"}
            )
            st.plotly_chart(fig, use_container_width=True)

            if machine_col and machine_col in df.columns:
                st.subheader("Top Machines by Downtime")
                by_machine = (
                    df.groupby(machine_col)[dt_col]
                    .sum()
                    .reset_index()
                    .sort_values(by=dt_col, ascending=False)
                )
                st.dataframe(by_machine.head(15), use_container_width=True)

            if dt_reason_col and dt_reason_col in df.columns:
                downtime_p = df.groupby(dt_reason_col)[dt_col].sum().reset_index()
                fig2 = px.pie(
                    downtime_p,
                    names=dt_reason_col,
                    values=dt_col,
                    hole=0.45,
                    title="Downtime by Reason"
                )
                st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("Map a Downtime column (and Date) to see downtime behaviour.")
        st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # COST & ENERGY
    # ======================================================
    elif page == "Cost & Energy":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Cost & Energy</div>"
            "<div class='fiq-section-subtitle'>Cost and energy distribution and trends.</div></div>",
            unsafe_allow_html=True
        )

        cost_col = ROLE_MAP.get("cost")
        energy_col = ROLE_MAP.get("energy")

        col_energy, col_cost = st.columns(2)

        with col_energy:
            st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
            if energy_col and energy_col in df.columns and date_col and date_col in df.columns:
                energy_trend = (
                    df.groupby(date_col)[energy_col]
                    .sum()
                    .reset_index()
                    .sort_values(by=date_col)
                )
                fig = px.line(
                    energy_trend,
                    x=date_col,
                    y=energy_col,
                    title="Total Energy Over Time",
                    labels={energy_col: "Energy (kWh)", date_col: "Date"}
                )
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Map an Energy column (and Date) to see energy trends.")
            st.markdown("</div>", unsafe_allow_html=True)

        with col_cost:
            st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
            if cost_col and cost_col in df.columns:
                fig2 = px.histogram(
                    df,
                    x=cost_col,
                    nbins=30,
                    title="Cost per Unit Distribution",
                    labels={cost_col: "Cost / Unit"}
                )
                st.plotly_chart(fig2, use_container_width=True)
            else:
                st.info("Map a Cost / Unit column to see cost distribution.")
            st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # AI RECOMMENDATIONS
    # ======================================================
    elif page == "AI Recommendations":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>AI Recommendations</div>"
            "<div class='fiq-section-subtitle'>Rule-based, local insights. No external API.</div></div>",
            unsafe_allow_html=True
        )

        st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)

        insights = []

        if total_units is not None and total_downtime is not None and total_units > 0:
            downtime_per_10k = (total_downtime / total_units) * 10000
            if downtime_per_10k > 600:
                insights.append((
                    "Throughput vs Downtime",
                    f"Downtime per 10k units is high (~{downtime_per_10k:.1f} mins). "
                    "You likely have frequent stops or long changeovers; investigate SMED, setup standardization and maintenance planning."
                ))
            else:
                insights.append((
                    "Throughput vs Downtime",
                    f"Downtime per 10k units (~{downtime_per_10k:.1f} mins) sits under basic risk thresholds. "
                    "This gives room to hunt micro-stoppages and optimize, rather than firefight."
                ))

        if defect_rate is not None:
            if defect_rate > 5:
                insights.append((
                    "Quality",
                    f"Defect rate is {defect_rate}%. This is high. Start with a Pareto of defects by Line / Machine / Shift, "
                    "then run short, focused problem-solving sessions on the top 2 contributors."
                ))
            elif defect_rate > 2:
                insights.append((
                    "Quality",
                    f"Defect rate is {defect_rate}%. Acceptable but not lean. Tighten first-piece approval, "
                    "standardize startup checks and monitor raw material batch changes."
                ))
            else:
                insights.append((
                    "Quality",
                    f"Defect rate is {defect_rate}%. Very strong performance. Just ensure defect definitions and reporting discipline are still intact."
                ))

        if avg_cost is not None:
            insights.append((
                "Cost",
                f"Average cost per unit is ~₹{avg_cost}. Track this weekly against energy, defects and downtime. "
                "When two move together, you’ve found a profit lever to prioritize."
            ))

        if avg_energy is not None:
            insights.append((
                "Energy",
                f"Average energy consumption per record is {avg_energy} kWh. "
                "If you can link units per record, convert this to kWh per unit and benchmark across lines/products."
            ))

        if not insights:
            st.info("Map at least Output, Defects, Downtime and optionally Cost/Energy to generate recommendations.")
        else:
            for title, text in insights:
                st.subheader(title)
                st.write(text)

        st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # DATA LIBRARY
    # ======================================================
    elif page == "Data Library":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Data Library</div>"
            "<div class='fiq-section-subtitle'>All auto-saved datasets for historical analysis.</div></div>",
            unsafe_allow_html=True
        )

        saved = list_saved_datasets()
        if not saved:
            st.info("No saved datasets yet. Load or enter data at least once to start building the library.")
        else:
            names = [s[0] for s in saved]
            paths = [s[1] for s in saved]
            sizes = [f"{s[2]} KB" if s[2] is not None else "?" for s in saved]

            df_lib = pd.DataFrame({
                "File": names,
                "Size": sizes,
                "Path": paths
            })

            st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
            st.subheader("Saved datasets")
            st.dataframe(df_lib[["File", "Size"]], use_container_width=True)
            selected = st.selectbox("Preview a dataset", options=names)
            sel_path = dict(zip(names, paths))[selected]

            if st.button("Show preview of selected dataset", type="primary"):
                try:
                    df_prev = load_saved_dataset(sel_path)
                    st.write(f"Preview of: {selected}")
                    st.dataframe(df_prev.head(50), use_container_width=True)
                except Exception as e:
                    st.error(f"Failed to load dataset: {e}")
            st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # COMPARISON DASHBOARD
    # ======================================================
    elif page == "Comparison Dashboard":
        st.markdown(
            "<div class='fiq-section'><div class='fiq-section-title'>Comparison Dashboard</div>"
            "<div class='fiq-section-subtitle'>Compare any two auto-saved datasets.</div></div>",
            unsafe_allow_html=True
        )

        saved = list_saved_datasets()
        if len(saved) < 2:
            st.info("Need at least two saved datasets for comparison. Load different files or sessions to build history.")
        else:
            names = [s[0] for s in saved]
            paths = [s[1] for s in saved]

            st.markdown("<div class='fiq-card'>", unsafe_allow_html=True)
            st.subheader("Select datasets")

            col_a, col_b = st.columns(2)
            with col_a:
                ds_a_name = st.selectbox("Dataset A (baseline)", options=names, key="cmp_a")
            with col_b:
                default_idx = 1 if len(names) > 1 else 0
                ds_b_name = st.selectbox("Dataset B (comparison)", options=names, index=default_idx, key="cmp_b")

            if ds_a_name == ds_b_name:
                st.warning("Select two different datasets for a meaningful comparison.")
            else:
                path_a = dict(zip(names, paths))[ds_a_name]
                path_b = dict(zip(names, paths))[ds_b_name]

                if st.button("Run Comparison", type="primary"):
                    try:
                        df_a = load_saved_dataset(path_a)
                        df_b = load_saved_dataset(path_b)

                        map_a = auto_map_columns(df_a)
                        map_b = auto_map_columns(df_b)

                        roles_a = {
                            "date": map_a.get("date"),
                            "units": map_a.get("units"),
                            "defects": map_a.get("defects"),
                            "downtime": map_a.get("downtime"),
                        }
                        roles_b = {
                            "date": map_b.get("date"),
                            "units": map_b.get("units"),
                            "defects": map_b.get("defects"),
                            "downtime": map_b.get("downtime"),
                        }

                        df_a_clean, _ = clean_dataframe(df_a, map_a, roles_a)
                        df_b_clean, _ = clean_dataframe(df_b, map_b, roles_b)

                        metrics_a = compute_metrics(df_a_clean, roles_a)
                        metrics_b = compute_metrics(df_b_clean, roles_b)

                        def format_delta(new, old):
                            if new is None or old is None:
                                return "—"
                            diff = new - old
                            sign = "▲" if diff > 0 else ("▼" if diff < 0 else "•")
                            color = "#16A34A" if diff > 0 else ("#DC2626" if diff < 0 else "#9CA3AF")
                            return f"<span style='color:{color}; font-size: 13px;'>{sign} {diff:+,.2f}</span>"

                        k1, k2, k3 = st.columns(3)

                        with k1:
                            st.markdown("<div class='fiq-kpi-card'>", unsafe_allow_html=True)
                            st.markdown("<div class='fiq-kpi-label'>📦 Total Output</div>", unsafe_allow_html=True)
                            st.markdown(f"<div class='fiq-kpi-value'>A: {metrics_a['total_units']}</div>", unsafe_allow_html=True)
                            st.markdown(f"<div class='fiq-kpi-sub'>B: {metrics_b['total_units']}</div>", unsafe_allow_html=True)
                            st.markdown(
                                f"<div class='fiq-kpi-sub'>Δ: {format_delta(metrics_b['total_units'], metrics_a['total_units'])}</div>",
                                unsafe_allow_html=True
                            )
                            st.markdown("</div>", unsafe_allow_html=True)

                        with k2:
                            st.markdown("<div class='fiq-kpi-card'>", unsafe_allow_html=True)
                            st.markdown("<div class='fiq-kpi-label'>📉 Defect Rate (%)</div>", unsafe_allow_html=True)
                            st.markdown(f"<div class='fiq-kpi-value'>A: {metrics_a['defect_rate']}</div>", unsafe_allow_html=True)
                            st.markdown(f"<div class='fiq-kpi-sub'>B: {metrics_b['defect_rate']}</div>", unsafe_allow_html=True)
                            st.markdown(
                                f"<div class='fiq-kpi-sub'>Δ: {format_delta(metrics_b['defect_rate'], metrics_a['defect_rate'])}</div>",
                                unsafe_allow_html=True
                            )
                            st.markdown("</div>", unsafe_allow_html=True)

                        with k3:
                            st.markdown("<div class='fiq-kpi-card'>", unsafe_allow_html=True)
                            st.markdown("<div class='fiq-kpi-label'>⏱ Downtime (mins)</div>", unsafe_allow_html=True)
                            st.markdown(f"<div class='fiq-kpi-value'>A: {metrics_a['total_downtime']}</div>", unsafe_allow_html=True)
                            st.markdown(f"<div class='fiq-kpi-sub'>B: {metrics_b['total_downtime']}</div>", unsafe_allow_html=True)
                            st.markdown(
                                f"<div class='fiq-kpi-sub'>Δ: {format_delta(metrics_b['total_downtime'], metrics_a['total_downtime'])}</div>",
                                unsafe_allow_html=True
                            )
                            st.markdown("</div>", unsafe_allow_html=True)

                        st.markdown("---")
                        st.subheader("Output Trend Comparison (if Date + Units detected)")

                        date_a = roles_a.get("date")
                        date_b = roles_b.get("date")
                        units_a = roles_a.get("units")
                        units_b = roles_b.get("units")

                        if date_a and date_b and units_a and units_b and \
                           date_a in df_a_clean.columns and date_b in df_b_clean.columns and \
                           units_a in df_a_clean.columns and units_b in df_b_clean.columns:

                            ta = df_a_clean.groupby(date_a)[units_a].sum().reset_index()
                            tb = df_b_clean.groupby(date_b)[units_b].sum().reset_index()

                            ta = ta.rename(columns={date_a: "Date", units_a: "Output"})
                            tb = tb.rename(columns={date_b: "Date", units_b: "Output"})

                            ta["Dataset"] = "A"
                            tb["Dataset"] = "B"

                            t_all = pd.concat([ta, tb], ignore_index=True)
                            fig = px.line(
                                t_all.sort_values("Date"),
                                x="Date",
                                y="Output",
                                color="Dataset",
                                title="Output — Dataset A vs B"
                            )
                            st.plotly_chart(fig, use_container_width=True)
                        else:
                            st.info("Cannot build output trend comparison — Date/Output mapping missing in one or both datasets.")

                    except Exception as e:
                        st.error(f"Failed to compare datasets: {e}")

            st.markdown("</div>", unsafe_allow_html=True)

    # ======================================================
    # FOOTER
    # ======================================================
    if page not in ["Data Library", "Comparison Dashboard"]:
        st.markdown("---")
        st.caption(
            "Data is auto-cleaned and auto-saved to the local 'saved_data' folder. "
            "Use the Data Library and Comparison Dashboard to explore history."
        )
    else:
        st.markdown("---")
        st.caption(
            "All datasets shown here are stored locally in 'saved_data'. "
            "Ship this as part of your Factory IQ deliverable, not your source code."
        )


# ============================================================
# EXPECTED COLUMNS & MAPPERS
# ============================================================

EXPECTED_COLS = {
    "date": ["date", "day", "production_date"],
    "shift": ["shift"],
    "line": ["lineid", "line_id", "line"],
    "machine": ["machineid", "machine_id", "machine"],
    "order": ["orderid", "order_id", "order"],
    "units": ["unitsproduced", "units_produced", "units", "output", "qty", "quantity"],
    "target": ["targetunits", "target_units", "plan", "planned_qty"],
    "machineutil": ["machineutilization(%)", "machine_utilization", "utilization"],
    "operatoreff": ["operatorefficiency(%)", "operator_efficiency"],
    "downtime": ["downtimeminutes", "downtime_minutes", "downtime", "stoppage_mins"],
    "downtime_reason": ["downtimereason", "downtime_reason", "reason"],
    "defects": ["defects", "defect_count", "scrap", "rejections"],
    "rework": ["reworkunits", "rework_units", "rework"],
    "energy": ["energyused(kwh)", "energy_used(kwh)", "kwh", "energy"],
    "costperunit": ["costperunit(₹)", "cost_per_unit", "cpu", "unit_cost"],
    "laborhours": ["laborhours", "labor_hours", "manhours", "man_hours"],
    "plannedorders": ["plannedorders", "planned_orders"],
    "completedorders": ["completedorders", "completed_orders"],
    "delaydays": ["delaydays", "delay_days", "delay"],
}


def find_column(df, candidates):
    cols_lower = [c.lower() for c in df.columns]
    for cand in candidates:
        if cand in cols_lower:
            idx = cols_lower.index(cand)
            return df.columns[idx]
    return None


def auto_map_columns(df):
    mapping = {}
    for key, cand in EXPECTED_COLS.items():
        mapping[key] = find_column(df, cand)
    return mapping


# ============================================================
# EXCEL TEMPLATE GENERATOR
# ============================================================

def generate_dropdown_excel_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "ProductionData"

    columns = [
        "Date", "Shift", "LineID", "MachineID", "OrderID",
        "UnitsProduced", "TargetUnits",
        "MachineUtilization(%)", "OperatorEfficiency(%)",
        "DowntimeMinutes", "DowntimeReason",
        "Defects", "ReworkUnits",
        "EnergyUsed(kWh)", "CostPerUnit(₹)",
        "LaborHours", "PlannedOrders", "CompletedOrders", "DelayDays"
    ]
    ws.append(columns)

    for _ in range(100):
        ws.append([""] * len(columns))

    ref = wb.create_sheet("ReferenceLists")
    ref["A1"] = "Shift Options"
    ref["A2"] = "A"
    ref["A3"] = "B"
    ref["A4"] = "C"

    ref["C1"] = "Downtime Reasons"
    reasons = [
        "Mechanical", "Electrical", "Power Failure",
        "Material Shortage", "Operator Error", "Planned Maintenance"
    ]
    for i, r in enumerate(reasons, start=2):
        ref[f"C{i}"] = r

    dv_shift = DataValidation(
        type="list",
        formula1="ReferenceLists!$A$2:$A$4",
        allow_blank=True
    )
    ws.add_data_validation(dv_shift)
    dv_shift.add("B2:B101")

    last_row = 1 + len(reasons)
    dv_reason = DataValidation(
        type="list",
        formula1=f"ReferenceLists!$C$2:$C${last_row}",
        allow_blank=True
    )
    ws.add_data_validation(dv_reason)
    dv_reason.add("K2:K101")

    output = BytesIO()
    wb.save(output)
    return output.getvalue()


# ============================================================
# MANUAL DATA ENTRY TEMPLATE
# ============================================================

def create_empty_dataframe():
    return pd.DataFrame({
        "Date": [""],
        "Shift": [""],
        "LineID": [""],
        "MachineID": [""],
        "OrderID": [""],
        "UnitsProduced": [""],
        "TargetUnits": [""],
        "MachineUtilization(%)": [""],
        "OperatorEfficiency(%)": [""],
        "DowntimeMinutes": [""],
        "DowntimeReason": [""],
        "Defects": [""],
        "ReworkUnits": [""],
        "EnergyUsed(kWh)": [""],
        "CostPerUnit(₹)": [""],
        "LaborHours": [""],
        "PlannedOrders": [""],
        "CompletedOrders": [""],
        "DelayDays": [""]
    })


# ============================================================
# SMART DATA CLEANER
# ============================================================

def clean_dataframe(df, auto_mapping, roles):
    df_clean = df.copy()
    report = []

    def log_issue(col, issue, details, action):
        report.append({
            "Column": col,
            "Issue": issue,
            "Details": details,
            "Action": action
        })

    # Date normalization
    date_col = roles.get("date") or auto_mapping.get("date")
    if date_col and date_col in df_clean.columns:
        original = df_clean[date_col].copy()
        parsed = pd.to_datetime(df_clean[date_col], errors="coerce", dayfirst=True)
        invalid_mask = parsed.isna() & original.notna()
        fixed_mask = parsed.notna()
        df_clean[date_col] = parsed.dt.date

        if invalid_mask.any():
            bad_examples = original[invalid_mask].astype(str).head(5).tolist()
            log_issue(
                date_col,
                "Invalid dates",
                f"Examples: {bad_examples}",
                "Marked as NaT; please correct manually"
            )
        if fixed_mask.any():
            log_issue(
                date_col,
                "Date format normalized",
                "Multiple formats converted to standard date.",
                "Auto-converted to normalized date"
            )

    # Shift normalization
    shift_col = auto_mapping.get("shift")
    if shift_col and shift_col in df_clean.columns:
        def normalize_shift(val):
            if pd.isna(val):
                return val, False, False
            s = str(val).strip().lower()
            if s in ["a", "shift a", "shifta", "a-shift", "1", "a shift"]:
                return "A", True, False
            if s in ["b", "shift b", "shiftb", "b-shift", "2", "b shift"]:
                return "B", True, False
            if s in ["c", "shift c", "shiftc", "c-shift", "3", "c shift"]:
                return "C", True, False
            return val, False, True

        new_vals = []
        auto_fixes = 0
        unrecognized_examples = []

        for v in df_clean[shift_col]:
            new_v, fixed, unrec = normalize_shift(v)
            new_vals.append(new_v)
            if fixed:
                auto_fixes += 1
            if unrec and pd.notna(v) and len(unrecognized_examples) < 5:
                unrecognized_examples.append(v)

        df_clean[shift_col] = new_vals

        if auto_fixes > 0:
            log_issue(
                shift_col,
                "Shift labels normalized",
                f"Auto-fixed {auto_fixes} values.",
                "Standardized to A/B/C"
            )
        if unrecognized_examples:
            log_issue(
                shift_col,
                "Unrecognized shift values",
                f"Examples: {unrecognized_examples}",
                "Left as-is; please review"
            )

    # Downtime reason normalization
    dr_col = auto_mapping.get("downtime_reason") or roles.get("downtime_reason")
    if dr_col and dr_col in df_clean.columns:
        reason_map = {
            "mechanical": "Mechanical",
            "mech": "Mechanical",
            "breakdown": "Mechanical",
            "electrical": "Electrical",
            "power": "Power Failure",
            "power failure": "Power Failure",
            "material": "Material Shortage",
            "material shortage": "Material Shortage",
            "operator": "Operator Error",
            "operator error": "Operator Error",
            "maintenance": "Planned Maintenance",
            "planned maintenance": "Planned Maintenance"
        }

        new_vals = []
        auto_fixes = 0
        unsure_examples = []

        for v in df_clean[dr_col]:
            if pd.isna(v):
                new_vals.append(v)
                continue
            s = str(v).strip().lower()
            mapped = None
            for key, canonical in reason_map.items():
                if key in s:
                    mapped = canonical
                    break
            if mapped:
                if mapped != v:
                    auto_fixes += 1
                new_vals.append(mapped)
            else:
                new_vals.append(v)
                if len(unsure_examples) < 5:
                    unsure_examples.append(v)

        df_clean[dr_col] = new_vals

        if auto_fixes > 0:
            log_issue(
                dr_col,
                "Downtime reasons normalized",
                f"Auto-mapped ~{auto_fixes} values.",
                "Standardized downtime reasons"
            )
        if unsure_examples:
            log_issue(
                dr_col,
                "Unrecognized downtime reasons",
                f"Examples: {unsure_examples}",
                "Left as-is; please manually review"
            )

    # Numeric roles
    numeric_roles = [
        "units", "defects", "downtime", "rework",
        "energy", "cost", "laborhours", "plannedorders",
        "completedorders", "delaydays"
    ]
    for key in numeric_roles:
        col = roles.get(key)
        if not col or col not in df_clean.columns:
            continue

        orig_series = df_clean[col].copy()
        as_str = orig_series.astype(str).str.strip()
        as_str = as_str.str.replace(",", "", regex=False)
        as_str = as_str.str.replace("mins", "", regex=False)
        as_str = as_str.str.replace("min", "", regex=False)
        as_str = as_str.str.replace("m", "", regex=False)

        coerced = pd.to_numeric(as_str, errors="coerce")
        changed = (coerced.notna() & (coerced.astype(str) != orig_series.astype(str)))
        num_changed = int(changed.sum())
        num_invalid = int((coerced.isna() & orig_series.notna()).sum())

        df_clean[col] = coerced

        if num_changed > 0:
            log_issue(
                col,
                "Numeric values cleaned",
                f"{num_changed} values normalized (strings → numbers).",
                "Auto-converted to numeric"
            )
        if num_invalid > 0:
            bad_examples = (
                orig_series[coerced.isna() & orig_series.notna()]
                .astype(str)
                .head(5)
                .tolist()
            )
            log_issue(
                col,
                "Non-numeric values found",
                f"Examples: {bad_examples}",
                "Set to NaN; please review"
            )

        if key in ["units", "defects", "downtime", "rework",
                   "plannedorders", "completedorders", "delaydays"]:
            negatives = df_clean[col] < 0
            if negatives.any():
                count_neg = int(negatives.sum())
                df_clean.loc[negatives, col] = 0
                log_issue(
                    col,
                    "Negative values detected",
                    f"{count_neg} negatives found.",
                    "Clamped to 0"
                )

    # Remove fully empty rows
    empty_mask = df_clean.replace("", np.nan).isna().all(axis=1)
    num_empty = int(empty_mask.sum())
    if num_empty > 0:
        df_clean = df_clean[~empty_mask]
        log_issue(
            "ROW",
            "Completely empty rows",
            f"{num_empty} empty rows removed.",
            "Dropped empty rows"
        )

    report_df = pd.DataFrame(report)
    return df_clean, report_df


# ============================================================
# AUTOSAVE ENGINE
# ============================================================

SAVE_DIR = "saved_data"
os.makedirs(SAVE_DIR, exist_ok=True)


def autosave_dataset(df, date_col: str | None):
    if df.empty:
        return None

    df_for_hash = df.fillna("").astype(str)
    current_hash = int(hash_pandas_object(df_for_hash, index=True).sum())

    if "last_saved_hash" in st.session_state and st.session_state.last_saved_hash == current_hash:
        return st.session_state.get("last_saved_path")

    now = datetime.now()
    timestamp = now.strftime("%Y-%m-%d_%H-%M-%S")

    if date_col and date_col in df.columns:
        dates = pd.to_datetime(df[date_col], errors="coerce")
        if dates.notna().any():
            dmin = dates.min().date()
            dmax = dates.max().date()
            range_str = f"{dmin}_to_{dmax}"
        else:
            range_str = "unknown_range"
    else:
        range_str = "unknown_range"

    filename = f"dataset_{timestamp}__{range_str}.csv"
    path = os.path.join(SAVE_DIR, filename)
    df.to_csv(path, index=False, encoding="utf-8")

    st.session_state.last_saved_hash = current_hash
    st.session_state.last_saved_path = path
    st.session_state.last_saved_meta = {
        "filename": filename,
        "path": path,
        "range": range_str,
        "rows": len(df)
    }
    return path


def list_saved_datasets():
    files = []
    for fname in os.listdir(SAVE_DIR):
        if fname.endswith(".csv"):
            full_path = os.path.join(SAVE_DIR, fname)
            try:
                stat = os.stat(full_path)
                size_kb = round(stat.st_size / 1024, 1)
            except Exception:
                size_kb = None
            files.append((fname, full_path, size_kb))
    files.sort(key=lambda x: x[0], reverse=True)
    return files


def load_saved_dataset(path: str):
    return pd.read_csv(path)


# ============================================================
# METRICS ENGINE
# ============================================================

def compute_metrics(df, roles):
    def safe(colkey):
        col = roles.get(colkey)
        return df[col] if col and col in df.columns else None

    units = safe("units")
    defects = safe("defects")
    downtime = safe("downtime")
    cost = safe("cost")
    energy = safe("energy")

    total_units = int(units.sum()) if units is not None and len(units.dropna()) > 0 else None
    total_defects = int(defects.sum()) if defects is not None and len(defects.dropna()) > 0 else None
    total_downtime = int(downtime.sum()) if downtime is not None and len(downtime.dropna()) > 0 else None
    avg_cost = round(float(cost.mean()), 2) if cost is not None and len(cost.dropna()) > 0 else None
    avg_energy = round(float(energy.mean()), 2) if energy is not None and len(energy.dropna()) > 0 else None

    defect_rate = None
    if total_units and total_units > 0 and total_defects is not None:
        defect_rate = round((total_defects / total_units) * 100, 2)

    return {
        "total_units": total_units,
        "total_defects": total_defects,
        "defect_rate": defect_rate,
        "total_downtime": total_downtime,
        "avg_cost": avg_cost,
        "avg_energy": avg_energy,
    }


# ============================================================
# NAVBAR RENDER (USED EVERYWHERE, WITH LOGOUT)
# ============================================================

def render_navbar(mode_label, df, date_col, user=None):
    rows = len(df) if df is not None else 0

    if date_col and date_col in df.columns and not df.empty:
        try:
            dates = pd.to_datetime(df[date_col], errors="coerce")
            if dates.notna().any():
                dmin = dates.min().date()
                dmax = dates.max().date()
                range_label = f"{dmin} → {dmax}"
            else:
                range_label = "Not available"
        except Exception:
            range_label = "Not available"
    else:
        range_label = "Not available"

    user_badge = ""
    if user and isinstance(user, dict) and user.get("email"):
        user_badge = f"<div class='fiq-badge'>👤 {user['email']}</div>"

    # ---------------------------
    # NAVBAR HTML
    # ---------------------------
    st.markdown(
        f"""
        <div class="fiq-navbar">
            <div class="fiq-navbar-left">
                <div class="fiq-logo-badge">FQ</div>
                <div>
                    <div class="fiq-title">Factory IQ</div>
                    <div class="fiq-subtitle">Universal Factory Performance & Profitability Dashboard</div>
                </div>
            </div>
            <div class="fiq-navbar-right">
                <div class="fiq-badge">Mode: {mode_label}</div>
                <div class="fiq-badge">Rows: {rows}</div>
                <div class="fiq-badge">Date Range: {range_label}</div>
                {user_badge}
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    # ---------------------------
    # NAVBAR LOGOUT BUTTON (actual Streamlit button)
    # ---------------------------
    colA, colB, colC = st.columns([8, 1, 1])

    with colC:
        if st.button("Logout", key="navbar_logout_click", help="Logout from FactoryIQ"):
            st.session_state.show_navbar_logout_confirm = True

    # ---------------------------
    # LOGOUT CONFIRMATION POPUP
    # ---------------------------
    if st.session_state.get("show_navbar_logout_confirm", False):

        st.warning("Are you sure you want to logout?")

        c1, c2 = st.columns(2)

        if c1.button("Yes, logout", key="navbar_logout_yes"):
            st.session_state.clear()
            logout()
            st.session_state.show_navbar_logout_confirm = False
            st.rerun()

        if c2.button("Cancel", key="navbar_logout_no"):
            st.session_state.show_navbar_logout_confirm = False


# ============================================================
# KPI CARDS
# ============================================================

def kpi_cards(metrics):
    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        st.markdown(
            f"<div class='fiq-kpi-card'><div class='fiq-kpi-label'>📦 Total Output</div>"
            f"<div class='fiq-kpi-value'>{metrics.get('total_units','—')}</div></div>",
            unsafe_allow_html=True
        )
    with c2:
        st.markdown(
            f"<div class='fiq-kpi-card'><div class='fiq-kpi-label'>❌ Total Defects</div>"
            f"<div class='fiq-kpi-value'>{metrics.get('total_defects','—')}</div></div>",
            unsafe_allow_html=True
        )
    with c3:
        st.markdown(
            f"<div class='fiq-kpi-card'><div class='fiq-kpi-label'>📉 Defect Rate (%)</div>"
            f"<div class='fiq-kpi-value'>{metrics.get('defect_rate','—')}</div></div>",
            unsafe_allow_html=True
        )
    with c4:
        st.markdown(
            f"<div class='fiq-kpi-card'><div class='fiq-kpi-label'>⏱ Downtime (mins)</div>"
            f"<div class='fiq-kpi-value'>{metrics.get('total_downtime','—')}</div></div>",
            unsafe_allow_html=True
        )
    with c5:
        val = metrics.get('avg_cost')
        display = f"₹{val}" if val is not None else "—"
        st.markdown(
            f"<div class='fiq-kpi-card'><div class='fiq-kpi-label'>💰 Avg Cost / Unit</div>"
            f"<div class='fiq-kpi-value'>{display}</div></div>",
            unsafe_allow_html=True
        )


# ============================================================
# AUTO-RUN ENTRYPOINT FOR STREAMLIT (IMPORT-BASED)
# ============================================================

# If main.py simply imports this module, this will trigger the app.
show_dashboard()
