#!/usr/bin/env python3
"""
Valeo - GMSL2 TDR Impedance Compliance Validator (Streamlit App)
Extracted from Valeo GMSL2 Pulse Suite to run as a standalone Streamlit web application
or sub-page/tab in a multi-page Streamlit portal.
"""

import io
import datetime
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import streamlit as st

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as OpenpyxlImage
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


def parse_tdr_csv(raw_text: str, filename: str) -> pd.DataFrame:
    """Parses 2-column TDR CSV trace and normalizes time axis to nanoseconds (ns)."""
    rows = []
    for raw_line in raw_text.splitlines():
        parts = [p.strip().strip('"').strip("'") for p in raw_line.split(",") if p.strip()]
        if not parts or parts[0].startswith(("#", "//", ";")):
            continue
        try:
            t_val = float(parts[0])
            z_val = float(parts[1])
            rows.append((t_val, z_val))
        except ValueError:
            continue

    if len(rows) < 2:
        raise ValueError(f"Invalid or empty TDR CSV file: {filename}")

    df = pd.DataFrame(rows, columns=["t_raw", "z_ohm"])
    max_t = df["t_raw"].abs().max()
    mult = 1e9 if max_t < 1e-3 else (1e3 if max_t < 1.0 else 1.0)
    df["t_ns"] = df["t_raw"] * mult
    df = df.sort_values("t_ns").reset_index(drop=True)
    return df


def build_tdr_excel(sample_id: str, z_min: float, t_at_min: float, z_max: float, t_at_max: float,
                    advisory_status: str, df_all: pd.DataFrame, fig) -> io.BytesIO:
    """Generates styled Valeo Excel report for TDR impedance analysis."""
    wb = openpyxl.Workbook()
    c_dark = "002D3A"
    c_pass = "D4EDDA"
    c_warn = "FFF3CD"
    c_border = "D3D3D3"
    thin = Border(
        left=Side(style="thin", color=c_border), right=Side(style="thin", color=c_border),
        top=Side(style="thin", color=c_border), bottom=Side(style="thin", color=c_border)
    )

    ws_sum = wb.active
    ws_sum.title = "TDR Summary"
    ws_sum.merge_cells("A1:F1")
    ws_sum["A1"] = "VALEO AUTOMOTIVE - GMSL2 TDR IMPEDANCE VALIDATION REPORT"
    ws_sum["A1"].font = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
    ws_sum["A1"].fill = PatternFill(start_color=c_dark, fill_type="solid")
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 32

    meta = [
        ("Measurement Date:", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Sample ID:", sample_id or "N/A"),
        ("Target Impedance:", "50 Ohm +/- 10% [45 - 55 Ohm] (Informational)"),
        ("Minimum Impedance (Zmin):", f"{z_min:.2f} Ohm @ {t_at_min:.2f} ns"),
        ("Maximum Impedance (Zmax):", f"{z_max:.2f} Ohm @ {t_at_max:.2f} ns"),
        ("Advisory Status:", advisory_status),
    ]
    for r_idx, (k, v) in enumerate(meta, start=3):
        ws_sum[f"B{r_idx}"] = k
        ws_sum[f"B{r_idx}"].font = Font(name="Segoe UI", size=10, bold=True)
        ws_sum[f"C{r_idx}"] = v
        ws_sum[f"C{r_idx}"].font = Font(name="Segoe UI", size=10)
        ws_sum[f"B{r_idx}"].border = thin
        ws_sum[f"C{r_idx}"].border = thin

    st_cell = ws_sum["C8"]
    if "WITHIN" in advisory_status:
        st_cell.font = Font(name="Segoe UI", size=11, bold=True, color="007E33")
        st_cell.fill = PatternFill(start_color=c_pass, fill_type="solid")
    else:
        st_cell.font = Font(name="Segoe UI", size=11, bold=True, color="856404")
        st_cell.fill = PatternFill(start_color=c_warn, fill_type="solid")

    img_buf = io.BytesIO()
    fig.savefig(img_buf, format="png", dpi=120, bbox_inches="tight")
    img_buf.seek(0)
    xl_img = OpenpyxlImage(img_buf)
    xl_img.width = 640
    xl_img.height = 360
    ws_sum.add_image(xl_img, "B10")

    ws_data = wb.create_sheet(title="TDR_Data")
    ws_data.append(["Time [ns]", "Impedance [Ohm]", "Lower Limit [Ohm]", "Upper Limit [Ohm]", "Status"])
    for cell in ws_data[1]:
        cell.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=c_dark, fill_type="solid")

    for _, row in df_all.iterrows():
        z = row["z_ohm"]
        st_str = "LOW (<45 Ohm - INFO)" if z < 45.0 else ("HIGH (>55 Ohm - INFO)" if z > 55.0 else "WITHIN BAND")
        ws_data.append([round(row["t_ns"], 4), round(z, 4), 45, 55, st_str])

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 4, 14)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def main():
    st.set_page_config(page_title="Valeo GMSL2 - TDR Impedance Validator", layout="wide")

    st.markdown("""
        <div style="background-color:#002D3A;padding:14px 18px;border-radius:7px;margin-bottom:16px;border-bottom:3px solid #80C342;">
            <h2 style="color:#FFFFFF;margin:0;font-size:20px;"><span style="color:#80C342;font-weight:900;">Valeo</span> &nbsp;|&nbsp; GMSL2 TDR Impedance Compliance Validator</h2>
            <p style="color:#B0C4DE;margin:2px 0 0 0;font-size:12px;">Informational Characteristic Impedance Check: 50 &Omega; &plusmn; 10% [45 &ndash; 55 &Omega;]</p>
        </div>
    """, unsafe_allow_html=True)

    with st.container(border=True):
        c1, c2, c3, c4, c5 = st.columns([2.0, 1.1, 1.1, 0.9, 0.9])
        with c1:
            file_tdr = st.file_uploader("Upload TDR Trace (.csv)", type=["csv"], key="tdr_csv")
        with c2:
            sample_id = st.text_input("Sample ID:", placeholder="e.g. SN-001")
        with c3:
            use_win = st.checkbox("Filter Window [ns]", value=False)
        with c4:
            t_min = st.number_input("T min [ns]:", value=-2.0, step=0.5, disabled=not use_win)
        with c5:
            t_max = st.number_input("T max [ns]:", value=8.0, step=0.5, disabled=not use_win)

    if file_tdr is None:
        st.info("Upload a TDR trace (.csv) file above to analyze characteristic impedance against the 45–55 Ohm GMSL2 band.")
        return

    try:
        df_tdr = parse_tdr_csv(file_tdr.getvalue().decode("utf-8", errors="ignore"), file_tdr.name)
    except Exception as e:
        st.error(f"Error parsing TDR CSV: {e}")
        return

    eval_df = df_tdr[(df_tdr["t_ns"] >= t_min) & (df_tdr["t_ns"] <= t_max)] if use_win else df_tdr
    if eval_df.empty:
        st.warning("No data points found inside the selected time window.")
        return

    min_idx = eval_df["z_ohm"].idxmin()
    max_idx = eval_df["z_ohm"].idxmax()
    z_min = float(eval_df.loc[min_idx, "z_ohm"])
    t_at_min = float(eval_df.loc[min_idx, "t_ns"])
    z_max = float(eval_df.loc[max_idx, "z_ohm"])
    t_at_max = float(eval_df.loc[max_idx, "t_ns"])
    out_cnt = int(((eval_df["z_ohm"] < 45.0) | (eval_df["z_ohm"] > 55.0)).sum())

    advisory_status = "WITHIN 50 Ohm +/-10% (INFO)" if out_cnt == 0 else "OUTSIDE +/-10% BAND (INFO)"

    col_left, col_right = st.columns([1, 2])

    with col_left:
        with st.container(border=True):
            st.subheader("TDR Advisory Summary")
            st.metric("Minimum Impedance (Zmin)", f"{z_min:.2f} Ω", delta=f"@ {t_at_min:.2f} ns", delta_color="off")
            st.metric("Maximum Impedance (Zmax)", f"{z_max:.2f} Ω", delta=f"@ {t_at_max:.2f} ns", delta_color="off")
            st.divider()
            if out_cnt == 0:
                st.success(f"**ADVISORY STATUS:** {advisory_status}")
            else:
                st.warning(f"**ADVISORY STATUS:** {advisory_status} ({out_cnt} pts)")
            st.caption("Informational check only — excursions outside 45–55 Ω are flagged as INFO, never hard FAIL.")

    with col_right:
        with st.container(border=True):
            fig, ax = plt.subplots(figsize=(8, 4.8), dpi=110)
            x0, x1 = float(df_tdr["t_ns"].min()), float(df_tdr["t_ns"].max())

            ax.axhline(55.0, color="#2E7D32", linestyle="--", linewidth=1.5, label="Upper Limit (55 Ω)")
            ax.axhline(50.0, color="#66BB6A", linestyle=":", linewidth=1.2, label="Nominal (50 Ω)")
            ax.axhline(45.0, color="#2E7D32", linestyle="--", linewidth=1.5, label="Lower Limit (45 Ω)")
            ax.plot(df_tdr["t_ns"], df_tdr["z_ohm"], color="#0277BD", linewidth=1.8, label=file_tdr.name)

            if use_win:
                ax.axvspan(t_min, t_max, color="#80C342", alpha=0.12, label="Evaluation Window")

            ax.set_title("TDR Characteristic Impedance vs GMSL2 Specification", fontsize=10, fontweight="bold", color="#002D3A")
            ax.set_xlabel("Time [ns]", fontsize=9)
            ax.set_ylabel("Impedance [Ω]", fontsize=9)
            ax.set_xlim(x0, x1)
            ax.set_ylim(min(38.0, z_min - 3.0), max(62.0, z_max + 3.0))
            ax.grid(True, linestyle="--", alpha=0.5)
            ax.legend(loc="upper right", fontsize=8)

            plt.tight_layout()
            st.pyplot(fig)

            if OPENPYXL_AVAILABLE:
                xls_data = build_tdr_excel(sample_id, z_min, t_at_min, z_max, t_at_max, advisory_status, df_tdr, fig)
                st.download_button(
                    label="Export TDR XLS Report",
                    data=xls_data,
                    file_name=f"Valeo_GMSL2_TDR_Report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary"
                )


if __name__ == "__main__":
    main()
