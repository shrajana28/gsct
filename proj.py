import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
from io import BytesIO

st.set_page_config(page_title="Green Supply Chain Tracker", layout="wide")

# ------------------------------
# Simple in‑memory "database"
# ------------------------------
if "users" not in st.session_state:
    st.session_state.users = {}  # {username: password}

if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.username = None

# history: {username: [ {meta:..., data: DataFrame, total_co2: float, mode: "csv"|"manual"}, ... ]}
if "history" not in st.session_state:
    st.session_state.history = {}

# ------------------------------
# Authentication helpers
# ------------------------------
def signup(username, password, confirm):
    if username in st.session_state.users:
        st.error("Username already exists.")
        return
    if password != confirm:
        st.error("Passwords do not match.")
        return
    if len(username.strip()) == 0 or len(password) < 4:
        st.error("Enter a valid username and password (min 4 chars).")
        return
    st.session_state.users[username] = password
    st.success("Account created. Please log in.")

def login(username, password):
    if username in st.session_state.users and st.session_state.users[username] == password:
        st.session_state.logged_in = True
        st.session_state.username = username
        st.success(f"Welcome, {username}!")
    else:
        st.error("Invalid username or password.")

# ------------------------------
# Landing text
# ------------------------------
landing_text = """
Green Supply Chain Tracker is a simple decision-support tool that helps companies monitor how sustainably they operate across their value chain. It focuses on a few practical indicators that most organizations can collect daily: raw material usage, energy consumption, waste generation, carbon dioxide emissions, manufacturing energy, renewable energy share, and water usage. By tracking these metrics consistently, managers can identify hotspots, compare sites, and simulate the impact of future improvement projects.

This project demonstrates how digital tools can make environmental performance more transparent for both internal teams and external stakeholders. The application allows users to upload structured CSV logs from their operations, automatically extract the most relevant sustainability data, and visualize trends using intuitive charts. Over time, the tracker aggregates the information to estimate total carbon emissions and resource intensity for a given company or product category. The objective is not only to measure impact but also to motivate action. Clear, visual feedback encourages teams to reduce waste, optimize energy use, and increase adoption of renewable sources. The project is designed as an educational prototype that can later be extended with advanced analytics, benchmarks, and automated data ingestion from real enterprise systems.
"""

# ------------------------------
# UI: Login / Signup
# ------------------------------
def show_auth():
    st.title("Green Supply Chain Tracker")

    tab_login, tab_signup = st.tabs(["Login", "Sign Up"])

    with tab_login:
        st.subheader("Login")
        user = st.text_input("Username", key="login_user")
        pw = st.text_input("Password", type="password", key="login_pw")
        if st.button("Login"):
            login(user, pw)

    with tab_signup:
        st.subheader("Create a new account")
        new_user = st.text_input("New username", key="new_user")
        new_pw = st.text_input("New password", type="password", key="new_pw")
        new_pw2 = st.text_input("Confirm password", type="password", key="new_pw2")
        if st.button("Sign Up"):
            signup(new_user, new_pw, new_pw2)

# ------------------------------
# Constants
# ------------------------------
PRODUCT_TYPES = [
    "Pharmaceutical",
    "Food",
    "Automotive",
    "Apparel",
    "Electronics",
    "Chemical & petrochemical products",
    "Construction materials",
    "Furniture & wood",
    "Plastic & packaging",
    "Metals & mining",
    "Agriculture & raw produce",
    "Paper & pulp",
]

METRIC_COLUMNS = [
    "raw material usage",
    "energy consumption",
    "waste generated",
    "co2 emission",
    "manufacturing energy",
    "renewable energy",
    "water usage",
]

MANUAL_COLUMNS = [
    "name",
    "date",
    "product type",
    "raw material usage (kg)",
    "source of energy",
    "energy consumed (kWh)",
    "duration (hrs)",
    "co2 emission (kg)",
    "volume of water (lit)",
    "waste generated (kg)",
    "renewable energy used (%)",
    "recycling rate (%)",
    "carbon footprint (kg^2)",
]

# ------------------------------
# Helpers
# ------------------------------
def calculate_carbon_cycle_emission(df):
    if "co2 emission" in df.columns:
        return df["co2 emission"].sum()
    if "co2 emission (kg)" in df.columns:
        return df["co2 emission (kg)"].sum()
    return 0.0

def save_to_history(username, meta, df_sel, total_co2, mode):
    if username is None:
        return
    if username not in st.session_state.history:
        st.session_state.history[username] = []
    st.session_state.history[username].append(
        {
            "meta": meta,
            "data": df_sel.copy(),
            "total_co2": float(total_co2),
            "mode": mode,
        }
    )

def col_match(df, names):
    for n in names:
        if n in df.columns:
            return df[n]
    return None

# ---------- TXT report for CSV ----------
def generate_txt_report(df, meta, total_co2):
    buffer = BytesIO()
    text_lines = []
    text_lines.append("Green Supply Chain Tracker – Final Report\n")
    text_lines.append(f"User: {meta.get('user_name','')}\n")
    text_lines.append(f"Company: {meta.get('company_name','')}\n")
    text_lines.append(f"Date: {meta.get('date','')}\n")
    text_lines.append(f"Product type: {meta.get('product_type','')}\n\n")
    text_lines.append("Summary metrics:\n")
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            text_lines.append(f"  Total {col}: {df[col].sum()}\n")
    text_lines.append(f"\nEstimated total CO2 emission: {total_co2}\n")
    text_lines.append("\nRaw data preview (first 10 rows):\n")
    text_lines.append(df.head(10).to_csv(index=False))

    report_bytes = "".join(text_lines).encode("utf-8")
    buffer.write(report_bytes)
    buffer.seek(0)
    return buffer

# ---------- Excel report for manual entry ----------
def generate_manual_excel(df, meta, total_co2):
    buffer = BytesIO()

    # Header + meta + all fields as rows (Field, Value)
    summary_rows = [
        ["Green Supply Chain Tracker", ""],
        ["User Name", meta.get("user_name", "")],
        ["Company", meta.get("company_name", "")],
        ["Date", str(meta.get("date", ""))],
        ["Product Type", meta.get("product_type", "")],
        ["Total CO2 Emission (kg)", f"{total_co2:.2f}"],
        ["", ""],
        ["Field name", "Value"],
    ]

    entry = df.iloc[0].to_dict()
    for key, value in entry.items():
        summary_rows.append([key, value])

    summary_df = pd.DataFrame(summary_rows, columns=["Field", "Value"])

    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        summary_df.to_excel(writer, sheet_name="Entry Summary", index=False)
        df.to_excel(writer, sheet_name="Raw Entry Data", index=False)

        workbook = writer.book
        ws_summary = writer.sheets["Entry Summary"]
        ws_summary.set_column("A:A", 35)
        ws_summary.set_column("B:B", 25)

        ws_raw = writer.sheets["Raw Entry Data"]
        ws_raw.set_column(0, len(df.columns) - 1, 20)

    buffer.seek(0)
    return buffer

# ---------- Excel report for comparison ----------
def generate_comparison_excel(df_a, df_b, label_a, label_b):
    buffer = BytesIO()

    comparison_data = {
        "Metric (column name)": [],
        f"{label_a} total": [],
        f"{label_b} total": [],
        "Difference (B - A)": [],
    }

    for col in df_a.columns:
        if pd.api.types.is_numeric_dtype(df_a[col]) and col in df_b.columns:
            sum_a = df_a[col].sum()
            sum_b = df_b[col].sum()
            comparison_data["Metric (column name)"].append(col)
            comparison_data[f"{label_a} total"].append(sum_a)
            comparison_data[f"{label_b} total"].append(sum_b)
            comparison_data["Difference (B - A)"].append(sum_b - sum_a)

    df_comparison = pd.DataFrame(comparison_data)

    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        df_comparison.to_excel(writer, sheet_name="Comparison Summary", index=False)
        df_a.to_excel(writer, sheet_name="Record A Data", index=False)
        df_b.to_excel(writer, sheet_name="Record B Data", index=False)

        workbook = writer.book
        ws_comp = writer.sheets["Comparison Summary"]
        ws_comp.set_column(0, 0, 30)
        ws_comp.set_column(1, 3, 18)

        ws_a = writer.sheets["Record A Data"]
        ws_a.set_column(0, len(df_a.columns) - 1, 18)

        ws_b = writer.sheets["Record B Data"]
        ws_b.set_column(0, len(df_b.columns) - 1, 18)

    buffer.seek(0)
    return buffer

# ------------------------------
# Manual-entry helper
# ------------------------------
def manual_entry_form():
    st.markdown("### Manual entry form")

    name = st.text_input("Your name (operator)")
    date_val = st.date_input("Date")
    product_type = st.selectbox("Product type", PRODUCT_TYPES)

    col1, col2 = st.columns(2)
    with col1:
        raw_material = st.number_input("Raw material usage (kg)", min_value=0.0, step=0.1)
        source_energy = st.text_input("Source of energy")
        energy_consumed = st.number_input("Energy consumed (kWh)", min_value=0.0, step=0.1)
        duration = st.number_input("Duration (hrs)", min_value=0.0, step=0.1)
    with col2:
        co2 = st.number_input("CO2 emission (kg)", min_value=0.0, step=0.1)
        water = st.number_input("Volume of water (lit)", min_value=0.0, step=0.1)
        waste = st.number_input("Waste generated (kg)", min_value=0.0, step=0.1)
        renewable_pct = st.number_input("Renewable energy used (%)", min_value=0.0, max_value=100.0, step=1.0)
        recycling_pct = st.number_input("Recycling rate (%)", min_value=0.0, max_value=100.0, step=1.0)

    submitted = st.button("Save manual entry")

    if submitted:
        carbon_footprint = raw_material * co2

        row = {
            "name": name,
            "date": str(date_val),
            "product type": product_type,
            "raw material usage (kg)": raw_material,
            "source of energy": source_energy,
            "energy consumed (kWh)": energy_consumed,
            "duration (hrs)": duration,
            "co2 emission (kg)": co2,
            "volume of water (lit)": water,
            "waste generated (kg)": waste,
            "renewable energy used (%)": renewable_pct,
            "recycling rate (%)": recycling_pct,
            "carbon footprint (kg^2)": carbon_footprint,
        }
        df_manual = pd.DataFrame([row])

        total_co2 = calculate_carbon_cycle_emission(df_manual)
        meta = {
            "user_name": name,
            "company_name": "",
            "date": str(date_val),
            "product_type": product_type,
        }
        save_to_history(st.session_state.username, meta, df_manual, total_co2, mode="manual")

        st.success("Manual entry saved and added to history.")
        st.markdown("### Manual entry summary")
        st.dataframe(df_manual)

        st.markdown(
            f"**Estimated total carbon emission (manual entry): {total_co2:.2f} kg CO2**"
        )
        st.markdown(
            f"**Calculated carbon footprint (Raw Material Usage × CO2 Emission): {carbon_footprint:.2f} (kg²)**"
        )

        numeric_cols = [
            "raw material usage (kg)",
            "energy consumed (kWh)",
            "co2 emission (kg)",
            "volume of water (lit)",
            "waste generated (kg)",
            "renewable energy used (%)",
            "recycling rate (%)",
        ]
        totals = df_manual[numeric_cols].iloc[0]
        fig_bar, ax_bar = plt.subplots()
        totals.plot(kind="bar", ax=ax_bar, color="seagreen")
        ax_bar.set_ylabel("Value")
        ax_bar.set_title("Manual-entry metrics")
        st.pyplot(fig_bar)

        st.markdown("### Carbon footprint scatter plot (Raw Material vs CO2 Emission)")
        fig_scatter, ax_scatter = plt.subplots()
        x = df_manual["raw material usage (kg)"]
        y = df_manual["co2 emission (kg)"]
        ax_scatter.scatter(x, y, color="darkgreen")
        for i in range(len(df_manual)):
            ax_scatter.annotate(
                f"{df_manual['carbon footprint (kg^2)'].iloc[i]:.1f}",
                (x.iloc[i], y.iloc[i]),
                textcoords="offset points",
                xytext=(5, 5),
                fontsize=8,
                color="black",
            )
        ax_scatter.set_xlabel("Raw material usage (kg)")
        ax_scatter.set_ylabel("CO2 emission (kg)")
        ax_scatter.set_title("Carbon footprint (label = Raw Material × CO2)")
        st.pyplot(fig_scatter)

        # Clean Excel report with field names
        st.markdown("### Download final report (Excel)")
        excel_buffer = generate_manual_excel(df_manual, meta, total_co2)
        st.download_button(
            label="Download Excel Report",
            data=excel_buffer,
            file_name=f"manual_entry_report_{date_val}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ------------------------------
# Comparison helper – visuals + Excel report
# ------------------------------
def comparison_view(user_history):
    st.markdown("### Comparative analysis with history")

    if len(user_history) < 2:
        st.info("Need at least two history records (CSV or manual) to compare.")
        return

    labels = [
        f"{i+1}. {h['meta'].get('date','')} | {h['meta'].get('product_type','')} | {h['mode']}"
        for i, h in enumerate(user_history)
    ]
    col_a, col_b = st.columns(2)
    with col_a:
        choice_a = st.selectbox("Select record A", options=list(range(len(labels))), format_func=lambda i: labels[i], key="cmp_a")
    with col_b:
        choice_b = st.selectbox("Select record B", options=list(range(len(labels))), format_func=lambda i: labels[i], key="cmp_b")

    if choice_a == choice_b:
        st.warning("Please select two different records.")
        return

    rec_a = user_history[choice_a]
    rec_b = user_history[choice_b]
    df_a = rec_a["data"]
    df_b = rec_b["data"]

    st.markdown("#### Selected records")
    st.write("**A:**", labels[choice_a])
    st.write("**B:**", labels[choice_b])

    # Comparative bar graph: raw material, water, energy (totals)
    st.markdown("#### Comparative bar chart – Raw material, water, energy")
    rm_a = col_match(df_a, ["raw material usage", "raw material usage (kg)"])
    rm_b = col_match(df_b, ["raw material usage", "raw material usage (kg)"])
    wat_a = col_match(df_a, ["water usage", "volume of water (lit)"])
    wat_b = col_match(df_b, ["water usage", "volume of water (lit)"])
    en_a = col_match(df_a, ["energy consumption", "energy consumed (kWh)"])
    en_b = col_match(df_b, ["energy consumption", "energy consumed (kWh)"])

    labels_bar = []
    a_vals = []
    b_vals = []

    if rm_a is not None and rm_b is not None:
        labels_bar.append("Raw material")
        a_vals.append(rm_a.sum())
        b_vals.append(rm_b.sum())
    if wat_a is not None and wat_b is not None:
        labels_bar.append("Water")
        a_vals.append(wat_a.sum())
        b_vals.append(wat_b.sum())
    if en_a is not None and en_b is not None:
        labels_bar.append("Energy")
        a_vals.append(en_a.sum())
        b_vals.append(en_b.sum())

    if labels_bar:
        x_pos = range(len(labels_bar))
        width = 0.35
        fig_bar, ax_bar = plt.subplots()
        ax_bar.bar([p - width/2 for p in x_pos], a_vals, width=width, label="A", color="green")
        ax_bar.bar([p + width/2 for p in x_pos], b_vals, width=width, label="B", color="orange")
        ax_bar.set_xticks(list(x_pos))
        ax_bar.set_xticklabels(labels_bar)
        ax_bar.set_ylabel("Total value")
        ax_bar.set_title("Raw material, water, and energy – A vs B")
        ax_bar.legend()
        st.pyplot(fig_bar)
    else:
        st.info("No common columns found for raw material, water, or energy.")

    # Scatter plot: CO2 vs waste
    st.markdown("#### Scatter plot – CO2 emission vs Waste generated")
    co2_a = col_match(df_a, ["co2 emission", "co2 emission (kg)"])
    co2_b = col_match(df_b, ["co2 emission", "co2 emission (kg)"])
    waste_a = col_match(df_a, ["waste generated", "waste generated (kg)"])
    waste_b = col_match(df_b, ["waste generated", "waste generated (kg)"])

    if co2_a is not None and co2_b is not None and waste_a is not None and waste_b is not None:
        fig_sc, ax_sc = plt.subplots()
        ax_sc.scatter(co2_a, waste_a, color="green", label="A", s=100)
        ax_sc.scatter(co2_b, waste_b, color="orange", marker="x", label="B", s=100)
        ax_sc.set_xlabel("CO2 emission")
        ax_sc.set_ylabel("Waste generated")
        ax_sc.set_title("CO2 emission vs Waste generated – A vs B")
        ax_sc.legend()
        st.pyplot(fig_sc)
    else:
        st.info("CO2 and waste data not available for both records.")

    # Pie charts: renewable energy used and recycling rate
    st.markdown("#### Pie charts – Renewable energy used and Recycling rate")

    ren_a = col_match(df_a, ["renewable energy", "renewable energy used (%)"])
    ren_b = col_match(df_b, ["renewable energy", "renewable energy used (%)"])
    rec_rate_a = col_match(df_a, ["recycling rate (%)"])
    rec_rate_b = col_match(df_b, ["recycling rate (%)"])

    col_p1, col_p2 = st.columns(2)

    with col_p1:
        if ren_a is not None and ren_b is not None:
            total_ren_a = ren_a.mean() if ren_a.max() <= 100 else ren_a.sum()
            total_ren_b = ren_b.mean() if ren_b.max() <= 100 else ren_b.sum()
            fig_ren, ax_ren = plt.subplots()
            ax_ren.pie(
                [total_ren_a, total_ren_b],
                labels=["A", "B"],
                autopct="%1.1f%%",
                colors=["green", "orange"],
            )
            ax_ren.set_title("Renewable energy used (relative share)")
            st.pyplot(fig_ren)
        else:
            st.info("Renewable energy data not available for both records.")

    with col_p2:
        if rec_rate_a is not None and rec_rate_b is not None:
            total_rec_a = rec_rate_a.mean()
            total_rec_b = rec_rate_b.mean()
            fig_rec, ax_rec = plt.subplots()
            ax_rec.pie(
                [total_rec_a, total_rec_b],
                labels=["A", "B"],
                autopct="%1.1f%%",
                colors=["blue", "red"],
            )
            ax_rec.set_title("Recycling rate (relative share)")
            st.pyplot(fig_rec)
        else:
            st.info("Recycling rate data not available for both records.")

    # Excel comparison report with metric names
    st.markdown("#### Download comparison report (Excel)")
    excel_comp_buffer = generate_comparison_excel(df_a, df_b, "A", "B")
    st.download_button(
        label="Download Comparison Report",
        data=excel_comp_buffer,
        file_name=f"comparison_report_A{choice_a+1}_B{choice_b+1}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ------------------------------
# Main UI
# ------------------------------
def show_main():
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@400;600;700;800&display=swap');
        .hero-box {
            background-image: url('https://images.pexels.com/photos/142497/pexels-photo-142497.jpeg');
            background-size: cover;
            background-position: center;
            padding: 40px;
            border-radius: 10px;
        }
        .hero-inner {
            max-width: 900px;
            margin: auto;
            background-color: rgba(255,255,255,0.9);
            border-radius: 10px;
            padding: 20px 24px;
        }
        .hero-title {
            font-family: 'Playfair Display', 'Bodoni MT', 'Libre Baskerville', serif;
            font-size: 40px;
            font-weight: 800;
            color: #006400;
            margin-bottom: 14px;
        }
        .hero-text {
            font-family: 'Playfair Display', 'Libre Baskerville', serif;
            font-size: 18px;
            font-weight: 600;
            color: #004000;
            line-height: 1.6;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="hero-box">
          <div class="hero-inner">
            <div class="hero-title">Welcome to the Green Supply Chain Tracker</div>
            <div class="hero-text">
        """,
        unsafe_allow_html=True,
    )
    st.markdown(landing_text)
    st.markdown(
        """
            </div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("---")

    user = st.session_state.username
    user_history = st.session_state.history.get(user, [])

    tab_history, tab_tracker, tab_manual, tab_compare = st.tabs(
        ["History", "CSV Tracker", "Manual Entry", "Compare with history"]
    )

    # History
    with tab_history:
        st.subheader("History (CSV + manual)")
        if user_history:
            options = [
                f"{i+1}. {h['meta'].get('date','')} | {h['meta'].get('company_name','')} | "
                f"{h['meta'].get('product_type','')} | {h['mode']}"
                for i, h in enumerate(user_history)
            ]
            selected_label = st.selectbox(
                "Previous analyses",
                options=list(range(len(options))),
                format_func=lambda i: options[i],
                index=None,
                placeholder="Select a past run",
            )
            if selected_label is not None:
                h = user_history[selected_label]
                st.markdown("### Selected history entry")
                st.write(f"**User:** {h['meta'].get('user_name','')}")
                st.write(f"**Company:** {h['meta'].get('company_name','')}")
                st.write(f"**Date:** {h['meta'].get('date','')}")
                st.write(f"**Product type:** {h['meta'].get('product_type','')}")
                st.write(f"**Mode:** {h['mode']}")
                st.markdown("#### Extracted sustainability metrics")
                st.dataframe(h["data"])
                st.markdown(
                    f"#### Estimated total carbon emission: **{h['total_co2']:.2f}** (units as per data)"
                )
        else:
            st.info("No history yet. Upload a CSV or use manual entry to create your first record.")

    # CSV tracker
    with tab_tracker:
        st.subheader("CSV-based tracking")
        tracker_button = st.button("Open CSV tracker")

        if tracker_button or st.session_state.get("tracker_open", False):
            st.session_state.tracker_open = True

            with st.form("meta_form_csv"):
                st.markdown("### Company & product details")
                user_name = st.text_input("Your name", key="csv_name")
                company_name = st.text_input("Company name", key="csv_company")
                date_str = st.date_input("Date", key="csv_date")
                product_type = st.selectbox("Product type", PRODUCT_TYPES, key="csv_product")

                uploaded = st.file_uploader("Upload daily CSV file", type=["csv"], key="csv_file")
                submitted = st.form_submit_button("Read & analyze data")

            if submitted and uploaded is not None:
                df = pd.read_csv(uploaded)
                df.columns = [c.strip().lower() for c in df.columns]

                selected_cols = [c for c in METRIC_COLUMNS if c in df.columns]
                if not selected_cols:
                    st.error("CSV does not contain any of the required metric columns.")
                    return

                df_sel = df[selected_cols]
                st.markdown("### Extracted sustainability metrics")
                st.dataframe(df_sel)

                st.markdown("### Visualizations")
                st.markdown("Daily trend of key metrics")
                st.line_chart(df_sel)

                totals = df_sel.sum()
                fig, ax = plt.subplots()
                totals.plot(kind="bar", ax=ax, color="seagreen")
                ax.set_ylabel("Total value")
                ax.set_title("Total impact per metric")
                st.pyplot(fig)

                total_co2 = calculate_carbon_cycle_emission(df_sel)
                st.markdown(
                    f"### Estimated total carbon emission: **{total_co2:.2f}** (units as per CSV)"
                )

                meta = {
                    "user_name": user_name,
                    "company_name": company_name,
                    "date": str(date_str),
                    "product_type": product_type,
                }

                save_to_history(st.session_state.username, meta, df_sel, total_co2, mode="csv")

                report_buffer = generate_txt_report(df_sel, meta, total_co2)

                st.markdown("### Download final report")
                st.download_button(
                    label="Download final report (TXT)",
                    data=report_buffer,
                    file_name="green_supply_chain_report.txt",
                    mime="text/plain",
                )
            elif submitted and uploaded is None:
                st.error("Please upload a CSV file.")

    # Manual entry
    with tab_manual:
        st.subheader("Manual entry tracking")
        manual_entry_form()

    # Comparison
    with tab_compare:
        st.subheader("Compare current supply chain with history")
        comparison_view(user_history)

# ------------------------------
# Main routing
# ------------------------------
if not st.session_state.logged_in:
    show_auth()
else:
    col1, col2 = st.columns([3, 1])
    with col2:
        if st.button("Logout"):
            st.session_state.logged_in = False
            st.session_state.username = None
            st.rerun()
    show_main()
