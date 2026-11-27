#!/usr/bin/env python3
"""
Valeo - GMSL2 S-Parameter Channel Compliance Validator (Streamlit App)
Extracted from Valeo GMSL2 Pulse Suite to run as a standalone Streamlit web application
or sub-page/tab in a multi-page Streamlit portal.
"""

import io
import math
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


def compute_sparam_limit(level: str, rate: str, param: str, f_mhz: float) -> float:
    """Computes GMSL2 Insertion Loss (IL) or Return Loss (RL) limit mask in dB."""
    f_hz = f_mhz * 1e6
    if param == "IL":
        if level == "System Level" and rate == "3 Gbps":
            base = 7.7 if f_mhz <= 5.0 else 5.7
            return -(base + 0.27 * math.sqrt(max(0.0, f_hz * 1e-6)) + 2.2 * (f_hz * 1e-9))
        if level == "System Level" and rate == "6 Gbps":
            if f_mhz <= 500.0:
                return -(3.2 + 0.25 * math.sqrt(max(0.0, f_hz * 1e-6)) + 0.64 * (f_hz * 1e-9))
            return -(2.74 + 0.25 * math.sqrt(max(0.0, f_hz * 1e-6)) + 1.56 * (f_hz * 1e-9))
        if level == "PCB Level" and rate == "3 Gbps":
            return -3.0 if f_mhz <= 5.0 else -2.0
        # PCB Level | 6 Gbps
        return -0.85 if f_mhz <= 500.0 else (-0.62 - 0.46 * (f_hz * 1e-9))
    else:
        # Return Loss (RL)
        if f_mhz <= 10.0:
            return -6.0 - 0.9 * (f_hz * 1e-6)
        if f_mhz <= 200.0:
            return -(14.2 + 0.28 * math.sqrt(max(0.0, f_hz * 1e-6)) + 0.8 * (f_hz * 1e-9))
        if f_mhz <= 400.0:
            return -18.3 + 0.02 * ((f_hz * 1e-6) - 200.0)
        if f_mhz <= 1500.0:
            return 5.7e-3 * (f_hz * 1e-6) - 16.6
        return -8.0


def parse_vna_csv(raw_text: str, filename: str) -> pd.DataFrame:
    """Parses 2-column or 3-column VNA CSV files and normalizes frequency to MHz."""
    rows = []
    for raw_line in raw_text.splitlines():
        parts = [p.strip().strip('"').strip("'") for p in raw_line.split(",") if p.strip()]
        if not parts or parts[0].startswith(("#", "//", ";")):
            continue
        try:
            f_val = float(parts[0])
            v1 = float(parts[1])
            v2 = float(parts[2]) if len(parts) >= 3 else np.nan
            rows.append((f_val, v1, v2))
        except ValueError:
            continue

    if len(rows) < 2:
        raise ValueError(f"No valid numeric data rows found in {filename}")

    df = pd.DataFrame(rows, columns=["f_raw", "v1", "v2"])
    max_f = df["f_raw"].max()
    scale = 1e-6 if max_f > 1e6 else (1e3 if max_f < 100 else 1.0)
    df["f_mhz"] = df["f_raw"] * scale
    df = df.sort_values("f_mhz").reset_index(drop=True)
    return df


def build_sparam_excel(level: str, rate: str, sample_id: str, harness_id: str,
                       overall_verdict: str, il_df: pd.DataFrame, rl_df: pd.DataFrame, fig) -> io.BytesIO:
    """Generates styled Valeo Excel report with charts for S-Parameters."""
    wb = openpyxl.Workbook()
    c_dark = "002D3A"
    c_pass = "D4EDDA"
    c_fail = "F8D7DA"
    c_border = "D3D3D3"
    thin = Border(
        left=Side(style="thin", color=c_border), right=Side(style="thin", color=c_border),
        top=Side(style="thin", color=c_border), bottom=Side(style="thin", color=c_border)
    )

    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.merge_cells("A1:F1")
    ws_sum["A1"] = "VALEO AUTOMOTIVE - GMSL2 S-PARAMETER VALIDATION REPORT"
    ws_sum["A1"].font = Font(name="Segoe UI", size=13, bold=True, color="FFFFFF")
    ws_sum["A1"].fill = PatternFill(start_color=c_dark, fill_type="solid")
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 32

    meta = [
        ("Measurement Date:", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Standard Mask:", f"{level} | GMSL2 {rate}"),
        ("Sample ID:", sample_id or "N/A"),
        ("Harness ID:", harness_id or "N/A"),
        ("Final Verdict:", overall_verdict),
    ]
    for r_idx, (k, v) in enumerate(meta, start=3):
        ws_sum[f"B{r_idx}"] = k
        ws_sum[f"B{r_idx}"].font = Font(name="Segoe UI", size=10, bold=True)
        ws_sum[f"C{r_idx}"] = v
        ws_sum[f"C{r_idx}"].font = Font(name="Segoe UI", size=10)
        ws_sum[f"B{r_idx}"].border = thin
        ws_sum[f"C{r_idx}"].border = thin

    v_cell = ws_sum["C7"]
    if "PASS" in overall_verdict:
        v_cell.font = Font(name="Segoe UI", size=11, bold=True, color="007E33")
        v_cell.fill = PatternFill(start_color=c_pass, fill_type="solid")
    elif "FAIL" in overall_verdict:
        v_cell.font = Font(name="Segoe UI", size=11, bold=True, color="B81D13")
        v_cell.fill = PatternFill(start_color=c_fail, fill_type="solid")

    img_buf = io.BytesIO()
    fig.savefig(img_buf, format="png", dpi=120, bbox_inches="tight")
    img_buf.seek(0)
    xl_img = OpenpyxlImage(img_buf)
    xl_img.width = 640
    xl_img.height = 420
    ws_sum.add_image(xl_img, "B9")

    if il_df is not None:
        ws_il = wb.create_sheet(title="Insertion_Loss")
        ws_il.append(["Freq [MHz]", "Measured IL [dB]", "Limit [dB]", "Margin [dB]", "Status"])
        for cell in ws_il[1]:
            cell.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=c_dark, fill_type="solid")
        for _, row in il_df.iterrows():
            ws_il.append([
                round(row["f_mhz"], 3),
                round(row["measured"], 3),
                round(row["limit"], 3),
                round(row["margin"], 3),
                "PASS" if row["margin"] >= 0 else "FAIL"
            ])

    if rl_df is not None:
        ws_rl = wb.create_sheet(title="Return_Loss")
        ws_rl.append(["Freq [MHz]", "Measured RL [dB]", "Limit [dB]", "Margin [dB]", "Status"])
        for cell in ws_rl[1]:
            cell.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=c_dark, fill_type="solid")
        for _, row in rl_df.iterrows():
            ws_rl.append([
                round(row["f_mhz"], 3),
                round(row["measured"], 3),
                round(row["limit"], 3),
                round(row["margin"], 3),
                "PASS" if row["margin"] >= 0 else "FAIL"
            ])

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 4, 14)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def main():
    st.set_page_config(page_title="Valeo GMSL2 - S-Parameter Validator", layout="wide")

    st.markdown("""
        <div style="background-color:#002D3A;padding:14px 18px;border-radius:7px;margin-bottom:16px;border-bottom:3px solid #80C342;">
            <h2 style="color:#FFFFFF;margin:0;font-size:20px;"><span style="color:#80C342;font-weight:900;">Valeo</span> &nbsp;|&nbsp; GMSL2 S-Parameter Channel Compliance Validator</h2>
            <p style="color:#B0C4DE;margin:2px 0 0 0;font-size:12px;">Insertion Loss (S21/SDD21) &amp; Return Loss (S11/SDD11) Offline VNA Analyzer</p>
        </div>
    """, unsafe_allow_html=True)

    with st.container(border=True):
        c1, c2, c3, c4, c5 = st.columns([1.2, 1.2, 1.2, 1.1, 1.1])
        with c1:
            level = st.selectbox("Test Level:", ["System Level", "PCB Level"])
        with c2:
            rate = st.selectbox("GMSL2 Data Rate:", ["6 Gbps", "3 Gbps"])
        with c3:
            scale_type = st.selectbox("Frequency Axis:", ["Linear (MHz)", "Logarithmic (MHz)"])
        with c4:
            sample_id = st.text_input("Sample ID:", placeholder="e.g. SN-001")
        with c5:
            harness_id = st.text_input("Harness ID:", placeholder="e.g. H-2m")

        f1, f2 = st.columns(2)
        with f1:
            file_il = st.file_uploader("Upload Insertion Loss (.csv)", type=["csv"], key="sp_il")
        with f2:
            file_rl = st.file_uploader("Upload Return Loss (.csv) [optional if 3-col CSV]", type=["csv"], key="sp_rl")

    max_f = 3500.0 if rate == "6 Gbps" else 2000.0
    st.caption(f"Active Limit Mask: **{level} | GMSL2 {rate}** (Evaluation Band: 2 – {int(max_f)} MHz)")

    df_il_raw = None
    df_rl_raw = None

    if file_il is not None:
        try:
            df_il_raw = parse_vna_csv(file_il.getvalue().decode("utf-8", errors="ignore"), file_il.name)
            if file_rl is None and df_il_raw["v2"].notna().any() and (df_il_raw["v2"].abs() > 1e-12).any():
                df_rl_raw = df_il_raw[["f_mhz", "v2"]].rename(columns={"v2": "v1"}).copy()
                st.info("Detected 3rd column in Insertion Loss CSV — automatically mapped to Return Loss.")
        except Exception as e:
            st.error(f"Error parsing Insertion Loss CSV: {e}")

    if file_rl is not None:
        try:
            df_rl_raw = parse_vna_csv(file_rl.getvalue().decode("utf-8", errors="ignore"), file_rl.name)
        except Exception as e:
            st.error(f"Error parsing Return Loss CSV: {e}")

    col_left, col_right = st.columns([1, 2])

    il_eval_df = None
    rl_eval_df = None
    il_ok = None
    rl_ok = None

    with col_left:
        with st.container(border=True):
            st.subheader("Specification Verdict")

            if df_il_raw is not None:
                sub = df_il_raw[(df_il_raw["f_mhz"] >= 2.0) & (df_il_raw["f_mhz"] <= max_f)].copy()
                sub["measured"] = sub["v1"]
                sub["limit"] = sub["f_mhz"].apply(lambda f: compute_sparam_limit(level, rate, "IL", f))
                sub["margin"] = sub["measured"] - sub["limit"]
                il_eval_df = sub
                worst_idx = sub["margin"].idxmin()
                worst_m = sub.loc[worst_idx, "margin"]
                worst_f = sub.loc[worst_idx, "f_mhz"]
                il_ok = bool(worst_m >= 0)
                if il_ok:
                    st.success(f"**Insertion Loss:** PASS ({worst_m:.2f} dB @ {worst_f:.1f} MHz)")
                else:
                    st.error(f"**Insertion Loss:** FAIL ({worst_m:.2f} dB @ {worst_f:.1f} MHz)")
            else:
                st.info("**Insertion Loss:** NOT LOADED")

            if df_rl_raw is not None:
                sub = df_rl_raw[(df_rl_raw["f_mhz"] >= 2.0) & (df_rl_raw["f_mhz"] <= max_f)].copy()
                sub["measured"] = sub["v1"]
                sub["limit"] = sub["f_mhz"].apply(lambda f: compute_sparam_limit(level, rate, "RL", f))
                sub["margin"] = sub["limit"] - sub["measured"]
                rl_eval_df = sub
                worst_idx = sub["margin"].idxmin()
                worst_m = sub.loc[worst_idx, "margin"]
                worst_f = sub.loc[worst_idx, "f_mhz"]
                rl_ok = bool(worst_m >= 0)
                if rl_ok:
                    st.success(f"**Return Loss:** PASS ({worst_m:.2f} dB @ {worst_f:.1f} MHz)")
                else:
                    st.error(f"**Return Loss:** FAIL ({worst_m:.2f} dB @ {worst_f:.1f} MHz)")
            else:
                st.info("**Return Loss:** NOT LOADED")

            st.divider()
            if il_ok is not None or rl_ok is not None:
                all_ok = (il_ok is not False) and (rl_ok is not False)
                overall_verdict = "PASS (COMPLIANT)" if all_ok else "FAIL (NON-COMPLIANT)"
                if all_ok:
                    st.success(f"### FINAL VERDICT: {overall_verdict}")
                else:
                    st.error(f"### FINAL VERDICT: {overall_verdict}")
            else:
                overall_verdict = "PENDING"
                st.write("**FINAL VERDICT:** Upload VNA CSV file(s) to evaluate.")

    with col_right:
        with st.container(border=True):
            fig, (ax_il, ax_rl) = plt.subplots(2, 1, figsize=(8, 6.2), dpi=110)
            grid_f = np.linspace(2.0, max_f, 400)
            il_lim = [compute_sparam_limit(level, rate, "IL", f) for f in grid_f]
            rl_lim = [compute_sparam_limit(level, rate, "RL", f) for f in grid_f]

            ax_il.plot(grid_f, il_lim, "r--", linewidth=1.8, label=f"{level} {rate} Limit")
            if df_il_raw is not None:
                ax_il.plot(df_il_raw["f_mhz"], df_il_raw["v1"], color="#0277BD", linewidth=1.6, label=file_il.name)
            ax_il.set_title("Insertion Loss (IL) vs GMSL2 Limit Mask", fontsize=10, fontweight="bold", color="#002D3A")
            ax_il.set_ylabel("IL [dB]", fontsize=9)
            ax_il.set_xlabel("Frequency [MHz]", fontsize=9)
            ax_il.set_ylim(-26, 0.5)
            ax_il.grid(True, linestyle="--", alpha=0.5)
            ax_il.legend(loc="lower left", fontsize=8)

            ax_rl.plot(grid_f, rl_lim, "r--", linewidth=1.8, label=f"{level} {rate} Limit")
            if df_rl_raw is not None:
                rl_label = file_rl.name if file_rl is not None else f"{file_il.name} (Col 3)"
                ax_rl.plot(df_rl_raw["f_mhz"], df_rl_raw["v1"], color="#00695C", linewidth=1.6, label=rl_label)
            ax_rl.set_title("Return Loss (RL) vs GMSL2 Limit Mask", fontsize=10, fontweight="bold", color="#002D3A")
            ax_rl.set_ylabel("RL [dB]", fontsize=9)
            ax_rl.set_xlabel("Frequency [MHz]", fontsize=9)
            ax_rl.set_ylim(-45, 0)
            ax_rl.grid(True, linestyle="--", alpha=0.5)
            ax_rl.legend(loc="lower left", fontsize=8)

            if "Logarithmic" in scale_type:
                ax_il.set_xscale("log")
                ax_rl.set_xscale("log")

            plt.tight_layout(pad=2.0)
            st.pyplot(fig)

            if OPENPYXL_AVAILABLE and (il_eval_df is not None or rl_eval_df is not None):
                xls_data = build_sparam_excel(level, rate, sample_id, harness_id, overall_verdict, il_eval_df, rl_eval_df, fig)
                st.download_button(
                    label="Export S-Parameter XLS Report",
                    data=xls_data,
                    file_name=f"Valeo_GMSL2_SParam_Report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary"
                )


if __name__ == "__main__":
    main()
