import io
import math
from datetime import datetime
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Hardness Testing Lab Pro",
    page_icon="🔬",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Emerald-Teal & Deep Navy Professional Theme
st.markdown(
    """
    <style>
    .stApp {
        background-color: #f4f7f9;
    }
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0b132b 0%, #1c2541 100%);
        color: #f8fafc;
    }
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span {
        color: #f1f5f9 !important;
    }
    .main-banner {
        background: linear-gradient(120deg, #0d9488 0%, #115e59 55%, #0f172a 100%);
        padding: 1.7rem 2.1rem;
        border-radius: 16px;
        color: white;
        margin-bottom: 1.4rem;
        box-shadow: 0 10px 25px rgba(13, 148, 136, 0.22);
    }
    .main-banner h1 {
        margin: 0;
        font-size: 2rem;
        font-weight: 800;
    }
    .main-banner p {
        margin: 0.45rem 0 0 0;
        color: #ccfbf1;
        font-size: 1rem;
    }
    .kpi-card {
        background: white;
        padding: 1.1rem 1.3rem;
        border-radius: 14px;
        border-top: 4px solid #0d9488;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.06);
        text-align: center;
    }
    .kpi-title {
        font-size: 0.82rem;
        color: #64748b;
        font-weight: 700;
        text-transform: uppercase;
    }
    .kpi-value {
        font-size: 1.65rem;
        font-weight: 800;
        color: #0f172a;
        margin-top: 0.25rem;
    }
    .stButton > button[kind="primary"] {
        background: linear-gradient(90deg, #0d9488 0%, #0f766e 100%);
        color: white;
        border: none;
        border-radius: 10px;
        padding: 0.6rem 1.2rem;
        font-weight: 600;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

MATERIAL_DB = {
    "Custom / Unknown Sample": {"HBW": None, "HV": None, "HRC": None, "UTS": None, "Note": "Manual sample testing"},
    "Pure Aluminum (1100-O)": {"HBW": 23, "HV": 26, "HRC": None, "UTS": 90, "Note": "Very soft ductile metal"},
    "Aluminum Alloy (6061-T6)": {"HBW": 95, "HV": 107, "HRC": None, "UTS": 310, "Note": "Structural aerospace/auto alloy"},
    "Annealed Copper (C11000)": {"HBW": 45, "HV": 50, "HRC": None, "UTS": 220, "Note": "High conductivity soft metal"},
    "Cartridge Brass (C26000)": {"HBW": 75, "HV": 82, "HRC": None, "UTS": 340, "Note": "Copper-zinc alloy"},
    "Mild Steel (AISI 1018 / 1020)": {"HBW": 130, "HV": 137, "HRC": None, "UTS": 440, "Note": "Low-carbon structural steel"},
    "Medium Carbon Steel (AISI 1045)": {"HBW": 195, "HV": 205, "HRC": None, "UTS": 650, "Note": "Normalized machinery steel"},
    "Stainless Steel (AISI 304)": {"HBW": 170, "HV": 180, "HRC": None, "UTS": 580, "Note": "Austenitic corrosion-resistant"},
    "Alloy Steel Q&T (AISI 4140)": {"HBW": 310, "HV": 327, "HRC": 33.0, "UTS": 1050, "Note": "High-strength shaft/gear steel"},
    "Hardened Tool Steel (AISI D2)": {"HBW": 600, "HV": 654, "HRC": 58.0, "UTS": 2050, "Note": "Cutting tools & dies"},
}

if "history" not in st.session_state:
    st.session_state.history = []


def add_record(test_name, material, params, hardness_val, unit, est_uts_mpa, status):
    st.session_state.history.append(
        {
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Test Method": test_name,
            "Sample / Material": material,
            "Parameters": params,
            "Hardness Value": round(hardness_val, 2),
            "Unit": unit,
            "Est. UTS (MPa)": round(est_uts_mpa, 1) if est_uts_mpa else 0.0,
            "Quality Status": status,
        }
    )


def classify_hardness(hb_equiv):
    if hb_equiv < 100:
        return "Soft Metal (Aluminum / Copper / Brass)"
    elif hb_equiv < 200:
        return "Low-to-Medium Carbon Steel"
    elif hb_equiv < 350:
        return "Heat-Treated Alloy Steel / Cast Iron"
    elif hb_equiv < 500:
        return "Hardened Gear / Spring Steel"
    else:
        return "Ultra-Hard Tool / Bearing Steel"


def generate_excel_bytes(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Hardness_Results")
    return output.getvalue()


def generate_html_report(df, lab_name, operator):
    rows_html = ""
    for _, r in df.iterrows():
        rows_html += f"""
        <tr>
            <td>{r['Timestamp']}</td>
            <td>{r['Test Method']}</td>
            <td>{r['Sample / Material']}</td>
            <td>{r['Parameters']}</td>
            <td><strong>{r['Hardness Value']} {r['Unit']}</strong></td>
            <td>{r['Est. UTS (MPa)']} MPa</td>
            <td>{r['Quality Status']}</td>
        </tr>
        """
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="utf-8">
        <title>Hardness Testing Lab Report</title>
        <style>
            body {{ font-family: Arial, sans-serif; padding: 30px; color: #1e293b; }}
            .header {{ background: #0f766e; color: white; padding: 20px; border-radius: 8px; }}
            table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
            th, td {{ border: 1px solid #cbd5e1; padding: 10px; text-align: left; font-size: 13px; }}
            th {{ background-color: #f1f5f9; color: #0f172a; }}
        </style>
    </head>
    <body>
        <div class="header">
            <h2>{lab_name} — Official Hardness Testing Report</h2>
            <p>Operator: {operator} | Date: {datetime.now().strftime("%Y-%m-%d %H:%M")}</p>
        </div>
        <table>
            <thead>
                <tr>
                    <th>Time</th>
                    <th>Test Method</th>
                    <th>Material / Sample</th>
                    <th>Parameters</th>
                    <th>Hardness</th>
                    <th>Est. UTS</th>
                    <th>Status</th>
                </tr>
            </thead>
            <tbody>{rows_html}</tbody>
        </table>
    </body>
    </html>
    """
    return html.encode("utf-8")


# ---------------- SIDEBAR ----------------
with st.sidebar:
    st.markdown("## 🧪 Lab Control Panel")
    lab_title = st.text_input("Laboratory Name", value="Metallurgy & Materials Lab")
    operator_name = st.text_input("Operator / Student Name", value="Lab User")
    selected_material = st.selectbox("Select Reference Material", list(MATERIAL_DB.keys()), index=5)
    custom_sample_id = st.text_input("Sample Batch / ID", value="SAMPLE-01")

    mat_info = MATERIAL_DB[selected_material]
    if mat_info["HBW"] is not None:
        st.markdown("---")
        st.markdown("### 📋 Standard Target Specs")
        st.write(f"**Expected HBW:** ~{mat_info['HBW']}")
        st.write(f"**Expected HV:** ~{mat_info['HV']}")
        if mat_info["HRC"]:
            st.write(f"**Expected HRC:** ~{mat_info['HRC']}")
        st.write(f"**Typical UTS:** ~{mat_info['UTS']} MPa")
        st.caption(mat_info["Note"])

# ---------------- HEADER ----------------
st.markdown(
    f"""
    <div class="main-banner">
        <h1>🔬 {lab_title} — Hardness Testing Pro</h1>
        <p>Brinell (HBW) • Vickers (HV) • Rockwell (HRC/HRB) • Graphs & Pie Charts • Excel/CSV/Report Export</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# KPI CARDS
total_tests = len(st.session_state.history)
avg_uts = (
    round(sum(x["Est. UTS (MPa)"] for x in st.session_state.history) / total_tests, 1)
    if total_tests > 0
    else 0.0
)
last_result = (
    f"{st.session_state.history[-1]['Hardness Value']} {st.session_state.history[-1]['Unit']}"
    if total_tests > 0
    else "Ready"
)

k1, k2, k3, k4 = st.columns(4)
with k1:
    st.markdown(f'<div class="kpi-card"><div class="kpi-title">Total Tests</div><div class="kpi-value">{total_tests}</div></div>', unsafe_allow_html=True)
with k2:
    st.markdown(f'<div class="kpi-card"><div class="kpi-title">Last Reading</div><div class="kpi-value">{last_result}</div></div>', unsafe_allow_html=True)
with k3:
    st.markdown(f'<div class="kpi-card"><div class="kpi-title">Avg. Tensile Strength</div><div class="kpi-value">{avg_uts} MPa</div></div>', unsafe_allow_html=True)
with k4:
    st.markdown(f'<div class="kpi-card"><div class="kpi-title">Sample ID</div><div class="kpi-value" style="font-size:1.3rem;padding-top:0.3rem;">{custom_sample_id}</div></div>', unsafe_allow_html=True)

st.write("")

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "🔵 Brinell Test (HBW)",
        "💎 Vickers Test (HV)",
        "📍 Rockwell Test (HRC / HRB)",
        "📊 Graphs & Pie Charts",
        "📥 Download & Export",
    ]
)

# ---------------- TAB 1: BRINELL ----------------
with tab1:
    st.subheader("Brinell Hardness Test (ASTM E10 / ISO 6506)")
    c1, c2 = st.columns([1.15, 1])

    with c1:
        ball_d = st.selectbox("Indenter Ball Diameter D (mm)", [10.0, 5.0, 2.5, 1.0], index=0)
        load_ratio = st.selectbox(
            "Force-Diameter Ratio (F / D²)",
            [
                "30 (Steel & Cast Iron)",
                "10 (Copper Alloys & Hard Aluminum)",
                "5 (Soft Aluminum & Brass)",
                "2.5 (Lead & Tin Alloys)",
                "1 (Ultra-Soft Metals)",
            ],
        )
        ratio_val = float(load_ratio.split()[0])
        load_f = st.number_input("Applied Force F (kgf)", min_value=1.0, max_value=3000.0, value=float(ratio_val * ball_d**2), step=10.0)
        col_d1, col_d2 = st.columns(2)
        with col_d1:
            d1 = st.number_input("Indentation d₁ (mm)", min_value=0.05, max_value=9.99, value=3.80, step=0.01)
        with col_d2:
            d2 = st.number_input("Indentation d₂ (mm)", min_value=0.05, max_value=9.99, value=3.84, step=0.01)
        mean_d = (d1 + d2) / 2.0

        btn_brinell = st.button("Calculate & Save Brinell Test", type="primary", use_container_width=True)

    with c2:
        st.markdown("### Live Quality Check & Output")
        ratio_d_D = mean_d / ball_d
        if 0.24 <= ratio_d_D <= 0.60:
            st.success(f"Valid Ratio: d/D = {ratio_d_D:.3f} (Standard: 0.24 – 0.60)")
            qc_status = "PASS"
        else:
            st.warning(f"Ratio Warning: d/D = {ratio_d_D:.3f} (Recommended: 0.24 – 0.60)")
            qc_status = "CHECK"

        if btn_brinell:
            if mean_d >= ball_d:
                st.error("Indentation diameter (d) must be smaller than ball diameter (D).")
            else:
                hbw = (2 * load_f) / (math.pi * ball_d * (ball_d - math.sqrt(ball_d**2 - mean_d**2)))
                uts_est = 3.45 * hbw
                st.metric("Brinell Hardness (HBW)", f"{hbw:.2f} HBW")
                st.metric("Estimated Tensile Strength", f"{uts_est:.1f} MPa")
                st.info(f"**Classification:** {classify_hardness(hbw)}")
                add_record(
                    "Brinell",
                    f"{selected_material} ({custom_sample_id})",
                    f"F={load_f}kgf, D={ball_d}mm, d={mean_d:.2f}mm",
                    hbw,
                    "HBW",
                    uts_est,
                    qc_status,
                )
                st.toast("Brinell result saved to Graphs & Export tabs!")

# ---------------- TAB 2: VICKERS ----------------
with tab2:
    st.subheader("Vickers Hardness Test (ASTM E92 / ISO 6507)")
    c1, c2 = st.columns([1.15, 1])

    with c1:
        hv_load = st.selectbox(
            "Applied Test Force F (kgf)",
            [0.1, 0.2, 0.3, 0.5, 1.0, 2.5, 5.0, 10.0, 20.0, 30.0, 50.0, 100.0],
            index=7,
        )
        col_v1, col_v2 = st.columns(2)
        with col_v1:
            diag1 = st.number_input("Diagonal d₁ (mm)", min_value=0.005, max_value=5.0, value=0.450, step=0.005, format="%.3f")
        with col_v2:
            diag2 = st.number_input("Diagonal d₂ (mm)", min_value=0.005, max_value=5.0, value=0.455, step=0.005, format="%.3f")
        mean_diag = (diag1 + diag2) / 2.0

        btn_vickers = st.button("Calculate & Save Vickers Test", type="primary", use_container_width=True)

    with c2:
        st.markdown("### Live Quality Check & Output")
        asym = abs(diag1 - diag2) / mean_diag * 100 if mean_diag > 0 else 0
        if asym <= 5.0:
            st.success(f"Diagonal Symmetry Valid: {asym:.2f}% difference (Limit ≤ 5%)")
            qc_v = "PASS"
        else:
            st.warning(f"Asymmetric Indentation: {asym:.2f}% difference (> 5% limit)")
            qc_v = "CHECK"

        if btn_vickers:
            hv = (1.8544 * hv_load) / (mean_diag**2)
            uts_hv = 3.25 * hv
            st.metric("Vickers Hardness (HV)", f"{hv:.2f} HV{hv_load}")
            st.metric("Estimated Tensile Strength", f"{uts_hv:.1f} MPa")
            st.info(f"**Classification:** {classify_hardness(hv * 0.95)}")
            add_record(
                "Vickers",
                f"{selected_material} ({custom_sample_id})",
                f"F={hv_load}kgf, d={mean_diag:.3f}mm",
                hv,
                f"HV{hv_load}",
                uts_hv,
                qc_v,
            )
            st.toast("Vickers result saved to Graphs & Export tabs!")

# ---------------- TAB 3: ROCKWELL ----------------
with tab3:
    st.subheader("Rockwell Hardness Test (ASTM E18 / ISO 6508)")
    c1, c2 = st.columns([1.15, 1])

    with c1:
        scale = st.selectbox(
            "Select Rockwell Scale",
            [
                "HRC (Diamond Cone, 150 kgf — Hardened Steels)",
                "HRB (1/16 in. Steel Ball, 100 kgf — Soft Steels & Brass)",
                "HRA (Diamond Cone, 60 kgf — Thin Hard Layers & Carbides)",
            ],
        )
        scale_code = scale.split()[0]
        const_n = 100 if scale_code in ["HRC", "HRA"] else 130
        depth_h = st.number_input("Permanent Indentation Depth h (mm)", min_value=0.002, max_value=0.250, value=0.080, step=0.002, format="%.3f")
        btn_rockwell = st.button(f"Calculate & Save Rockwell ({scale_code})", type="primary", use_container_width=True)

    with c2:
        st.markdown("### Live Quality Check & Output")
        st.write(f"**Scale Constant (N):** {const_n} | **Minor Load:** 10 kgf")
        if btn_rockwell:
            hr = const_n - (depth_h / 0.002)
            if hr < 0 or hr > 100:
                st.error(f"Value ({hr:.1f} {scale_code}) is outside valid scale range.")
            else:
                st.metric(f"Rockwell Hardness ({scale_code})", f"{hr:.1f} {scale_code}")
                approx_hb = (hr * 10 - 150) if scale_code == "HRC" and hr >= 20 else (hr * 1.8)
                uts_hr = 3.45 * max(approx_hb, 60)
                st.metric("Estimated Tensile Strength", f"{uts_hr:.1f} MPa")
                add_record(
                    f"Rockwell {scale_code}",
                    f"{selected_material} ({custom_sample_id})",
                    f"Scale={scale_code}, h={depth_h:.3f}mm",
                    hr,
                    scale_code,
                    uts_hr,
                    "PASS",
                )
                st.toast(f"Rockwell {scale_code} result saved!")

# ---------------- TAB 4: GRAPHS & PIE CHARTS ----------------
with tab4:
    st.subheader("Visual Analytics: Graphs & Pie Charts")

    col_g1, col_g2 = st.columns(2)

    with col_g1:
        st.markdown("#### 1. Test Method Distribution (Pie Chart)")
        fig1, ax1 = plt.subplots(figsize=(5.5, 4.2))
        colors = ["#0d9488", "#0284c7", "#f59e0b", "#6366f1", "#ec4899"]
        if len(st.session_state.history) > 0:
            hist_df = pd.DataFrame(st.session_state.history)
            counts = hist_df["Test Method"].value_counts()
            ax1.pie(
                counts.values,
                labels=counts.index,
                autopct="%1.1f%%",
                startangle=140,
                colors=colors[: len(counts)],
                wedgeprops=dict(width=0.45, edgecolor="white", linewidth=2),
                textprops=dict(color="#0f172a", fontweight="bold"),
            )
            ax1.set_title("Live Share of Performed Tests", fontsize=12, fontweight="bold")
        else:
            ax1.pie(
                [45, 35, 20],
                labels=["Brinell (HBW)", "Vickers (HV)", "Rockwell (HRC)"],
                autopct="%1.1f%%",
                startangle=140,
                colors=colors[:3],
                wedgeprops=dict(width=0.45, edgecolor="white", linewidth=2),
                textprops=dict(color="#0f172a", fontweight="bold"),
            )
            ax1.set_title("Sample Test Distribution (Run a test for live data)", fontsize=11, fontweight="bold")
        st.pyplot(fig1)
        plt.close(fig1)

    with col_g2:
        st.markdown("#### 2. Hardness Comparison Bar Graph")
        fig2, ax2 = plt.subplots(figsize=(6, 4.2))
        if len(st.session_state.history) > 0:
            hist_df = pd.DataFrame(st.session_state.history)
            x_labels = [f"#{i+1} {m}" for i, m in enumerate(hist_df["Test Method"])]
            bars = ax2.bar(x_labels, hist_df["Hardness Value"], color="#0d9488", width=0.5)
            ax2.set_ylabel("Hardness Value", fontweight="bold")
            ax2.set_title("Your Recorded Hardness Readings", fontsize=12, fontweight="bold")
            ax2.grid(axis="y", linestyle="--", alpha=0.4)
            for bar in bars:
                yval = bar.get_height()
                ax2.text(bar.get_x() + bar.get_width() / 2.0, yval * 1.01, f"{yval:.1f}", ha="center", va="bottom", fontweight="bold", fontsize=9)
        else:
            mats = ["Pure Al", "6061-T6", "Brass", "Mild Steel", "AISI 1045", "AISI 4140"]
            vals = [23, 95, 75, 130, 195, 310]
            bars = ax2.bar(mats, vals, color="#0284c7", width=0.55)
            ax2.set_ylabel("Brinell Hardness (HBW)", fontweight="bold")
            ax2.set_title("Standard Engineering Materials Benchmark", fontsize=11, fontweight="bold")
            ax2.grid(axis="y", linestyle="--", alpha=0.4)
            for bar in bars:
                yval = bar.get_height()
                ax2.text(bar.get_x() + bar.get_width() / 2.0, yval + 6, f"{yval}", ha="center", va="bottom", fontsize=9, fontweight="bold")
        st.pyplot(fig2)
        plt.close(fig2)

    st.markdown("---")
    c_p1, c_p2 = st.columns(2)
    with c_p1:
        st.markdown("#### 3. Quality Status Breakdown (Pie Chart)")
        fig3, ax3 = plt.subplots(figsize=(5.5, 3.8))
        if len(st.session_state.history) > 0:
            hist_df = pd.DataFrame(st.session_state.history)
            qc_counts = hist_df["Quality Status"].value_counts()
            ax3.pie(qc_counts.values, labels=qc_counts.index, autopct="%1.1f%%", colors=["#10b981", "#f59e0b"], startangle=90)
            ax3.set_title("Quality Check: PASS vs CHECK", fontsize=11, fontweight="bold")
        else:
            ax3.pie([85, 15], labels=["PASS (Standard)", "CHECK (Warning)"], autopct="%1.1f%%", colors=["#10b981", "#f59e0b"], startangle=90)
            ax3.set_title("Sample Quality Control Ratio", fontsize=11, fontweight="bold")
        st.pyplot(fig3)
        plt.close(fig3)

    with c_p2:
        st.markdown("#### 4. Hardness vs Tensile Strength Curve")
        std_df = pd.DataFrame(
            {
                "Brinell (HBW)": [100, 150, 200, 250, 300, 350, 400, 450, 500],
                "Est. Tensile Strength (MPa)": [345, 518, 690, 863, 1035, 1208, 1380, 1553, 1725],
            }
        ).set_index("Brinell (HBW)")
        st.line_chart(std_df)

# ---------------- TAB 5: EXPORT & REPORT ----------------
with tab5:
    st.subheader("Download & Export Test Reports")
    if len(st.session_state.history) == 0:
        st.info("Koi bhi calculation karne ke baad aap yahan se CSV, Excel (.xlsx), ya Printable Lab Report download kar sakti hain.")
    else:
        df_export = pd.DataFrame(st.session_state.history)
        st.dataframe(df_export, use_container_width=True, hide_index=True)

        e1, e2, e3, e4 = st.columns(4)
        with e1:
            st.download_button(
                label="📄 Download CSV",
                data=df_export.to_csv(index=False).encode("utf-8"),
                file_name=f"Hardness_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                mime="text/csv",
                use_container_width=True,
                type="primary",
            )
        with e2:
            st.download_button(
                label="📊 Download Excel (.xlsx)",
                data=generate_excel_bytes(df_export),
                file_name=f"Hardness_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with e3:
            st.download_button(
                label="🖨️ Printable Lab Report",
                data=generate_html_report(df_export, lab_title, operator_name),
                file_name=f"Hardness_Lab_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.html",
                mime="text/html",
                use_container_width=True,
            )
        with e4:
            if st.button("🗑️ Clear Records", use_container_width=True):
                st.session_state.history = []
                st.rerun()
