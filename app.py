from pathlib import Path
import pandas as pd
import streamlit as st

from pricing_generator import (
    DEFAULT_RM_MASTER,
    DEFAULT_TEMPLATE_B,
    generate_est_pricing_workbook,
)

st.set_page_config(page_title="EST Pricing Generator", page_icon="💎", layout="wide")

st.title("EST Pricing Sheet Generator")
st.caption("Upload Sample Shipment RM Details (File A) to generate the populated EST Pricing workbook (File B).")

# Verify local reference files exist in the project directory
template_path = Path(DEFAULT_TEMPLATE_B)
rm_master_path = Path(DEFAULT_RM_MASTER)

missing_files = [f.name for f in (template_path, rm_master_path) if not f.exists()]
if missing_files:
    st.error(f"Missing required reference file(s) in project directory: **{', '.join(missing_files)}**")
    st.stop()

uploaded_file_a = st.file_uploader("Upload Sample Shipment File (File A - .xlsx)", type=["xlsx"])

if uploaded_file_a is not None:
    file_key = f"{uploaded_file_a.name}_{uploaded_file_a.size}"

    # Run generation only when a new file is uploaded (prevents re-running on filter clicks)
    if st.session_state.get("processed_file_key") != file_key:
        progress_bar = st.progress(0.0, text="Starting extraction...")

        def update_progress(pct: float, msg: str):
            progress_bar.progress(min(max(pct, 0.0), 1.0), text=msg)

        try:
            output_bytes, styles_data = generate_est_pricing_workbook(
                file_a_source=uploaded_file_a,
                template_b_path=template_path,
                rm_master_path=rm_master_path,
                progress_callback=update_progress,
            )
            st.session_state["processed_file_key"] = file_key
            st.session_state["output_bytes"] = output_bytes
            st.session_state["styles_data"] = styles_data
            progress_bar.empty()
        except Exception as exc:
            progress_bar.empty()
            st.error(f"Failed to generate File B: {exc}")
            st.stop()

    output_bytes = st.session_state["output_bytes"]
    styles_data = st.session_state["styles_data"]

    st.success(f"Successfully processed **{len(styles_data)}** style blocks!")

    # Build enriched preview rows with totals & QA checks
    preview_rows = []
    for idx, s in enumerate(styles_data, start=1):
        dia_qty = sum(float(r[4] or 0) for r in s["dia_rows"])
        dia_wt = sum(float(r[5] or 0) for r in s["dia_rows"])
        metal_wt = sum(float(m[1] or 0) for m in s["metals"])
        finding_wt = sum(float(f[1] or 0) for f in s["findings"])

        alerts = []
        if not s["img_bytes"]:
            alerts.append("Missing Image")
        if not s["metals"]:
            alerts.append("No Metal")
        if not s["dia_rows"]:
            alerts.append("No Diamonds")
        if not s["remark"]:
            alerts.append("No Remark")

        block_ht = s.get("block_height", 10)
        block_label = f"{block_ht} (Expanded)" if block_ht > 10 else "10 (Standard)"

        preview_rows.append({
            "#": idx,
            "Style No": s["style_no"],
            "QA Status": "⚠️ " + ", ".join(alerts) if alerts else "✅ OK",
            "Block Rows": block_label,
            "Dia Rows": len(s["dia_rows"]),
            "Total Dia Qty": int(dia_qty) if dia_qty.is_integer() else round(dia_qty, 2),
            "Total Dia Wt (cts)": round(dia_wt, 3),
            "Metal Code": ", ".join(m[0] for m in s["metals"]) or "-",
            "Net Metal Wt (g)": round(metal_wt, 3),
            "Finding Code": ", ".join(f[0] for f in s["findings"]) or "-",
            "Finding Wt (g)": round(finding_wt, 3),
            "Remark": str(s["remark"]).strip() if s["remark"] else "-",
        })

    df_preview = pd.DataFrame(preview_rows)

    # Top-level summary metrics
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total Styles", len(styles_data))
    c2.metric("Total Dia Wt (cts)", f"{df_preview['Total Dia Wt (cts)'].sum():.3f}")
    c3.metric("Total Metal Wt (g)", f"{df_preview['Net Metal Wt (g)'].sum():.3f}")
    c4.metric("Expanded Blocks", int((df_preview["Block Rows"] != "10 (Standard)").sum()))
    c5.metric("QA Alerts", int((df_preview["QA Status"] != "✅ OK").sum()))

    # Filter controls above the table
    f_col1, f_col2 = st.columns([2, 1])
    search_query = f_col1.text_input("Filter by Style No, Metal, Finding, or Remark", placeholder="e.g., BR-85371 or G10WNS...")
    filter_mode = f_col2.selectbox("Show Rows", ["All Styles", "QA Alerts Only", "Expanded Blocks Only"])

    filtered_df = df_preview.copy()
    if search_query.strip():
        q = search_query.strip().lower()
        mask = (
            filtered_df["Style No"].str.lower().str.contains(q, na=False)
            | filtered_df["Metal Code"].str.lower().str.contains(q, na=False)
            | filtered_df["Finding Code"].str.lower().str.contains(q, na=False)
            | filtered_df["Remark"].str.lower().str.contains(q, na=False)
        )
        filtered_df = filtered_df[mask]

    if filter_mode == "QA Alerts Only":
        filtered_df = filtered_df[filtered_df["QA Status"] != "✅ OK"]
    elif filter_mode == "Expanded Blocks Only":
        filtered_df = filtered_df[filtered_df["Block Rows"] != "10 (Standard)"]

    st.dataframe(filtered_df, width="stretch", hide_index=True)

    out_filename = f"EST_Pricing_Output_{Path(uploaded_file_a.name).stem}.xlsx"
    st.download_button(
        label="Download Generated File B (.xlsx)",
        data=output_bytes,
        file_name=out_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )