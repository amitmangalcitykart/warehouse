import streamlit as st
import pandas as pd
import os
import re
import openpyxl

st.set_page_config(page_title="WH Productivity Dashboard", layout="wide", page_icon="🏭")

BASE = "\\\\10.0.0.25\\10-Warehouse\\01-Warehouse Report\\02-KHETAWAS- WH -PRODUCTITY REPORT -2024-2026\\WH PRODUCTIVITY REPORT 2026"

SHEETS = {
    "APPS Barcode":     BASE + "\\APPS  BARCODE & PREPACK  REPORT\\JUN-BARCODE-PRODUCTIVITY.xlsx",
    "APPS Prepack":     BASE + "\\APPS  BARCODE & PREPACK  REPORT\\JUN-PREPACK-PRODUCTIVITY.xlsx",
    "APPS Outward":     BASE + "\\APPS OUTWARD  REPORT\\Manpower Wise Productvity-.xlsx",
    "APPS Receiving":   BASE + "\\APPS RECIVING REPORT\\Manpower Wise Productvity new.xlsx",
    "APPS MSA Packing": BASE + "\\APPS WMS REPORT\\MSA Packing Productvity.xlsx",
    "APPS WMS Picking": BASE + "\\APPS WMS REPORT\\WMS Picking Productvity.xlsx",
    "GM MSA Picking":   BASE + "\\GM MSA REPORT\\GM Msa Picking Productvity.xlsx",
    "GM MSA Putaway":   BASE + "\\GM MSA REPORT\\GM MSA Putway Productvity.xlsx",
    "GM Pack Pasting":  BASE + "\\GM OUTWARD REPORT\\GM- PACK SIZE PASTING PRODUCTIVITY REPORT.xlsx",
    "GM Loose Picking": BASE + "\\GM OUTWARD REPORT\\GM-LOOSE PICKING PRODUCTIVITY REPORT.xlsx",
    "GM Barcoding":     BASE + "\\GM RECIVING REPORT\\GM Barcoding Productvity1.xlsx",
    "GM Receiving":     BASE + "\\GM RECIVING REPORT\\GM RECIVING  PRODUCTVITY REPORT.xlsx",
    "QC Report":        BASE + "\\QC REPORT\\Manpower Wise Productvity.xlsx",
}

def clean_name(s):
    return re.sub(r'[^\x00-\x7F]+', '', s).strip().lower()

@st.cache_data(ttl=300, show_spinner=False)
def load_sheet(path: str, label: str):
    if not os.path.isfile(path):
        return None, f"File not found:\n{path}"
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        all_names = wb.sheetnames
        wb.close()
    except Exception as e:
        return None, f"Cannot open file: {e}"

    target = next((s for s in all_names if clean_name(s) == "data entry"), None)
    if target is None:
        return None, f"'Data Entry' sheet not found.\nAvailable: {', '.join(all_names)}"

    try:
        df = pd.read_excel(path, sheet_name=target, dtype=str, header=4)
        df = df.dropna(how="all").reset_index(drop=True)
        df.columns = [str(c).strip() for c in df.columns]
        return df, ""
    except Exception as e:
        return None, f"Read error: {e}"

# ── CSS ───────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
.main-header{font-size:26px;font-weight:700;color:#1a1a2e}
.sub-header{font-size:12px;color:#777;margin-bottom:16px}
.kpi-box{background:#f0f4ff;border-radius:8px;padding:12px 16px;text-align:center}
.kpi-val{font-size:22px;font-weight:700;color:#1a1a2e}
.kpi-lbl{font-size:11px;color:#666}
.err-box{background:#fff0f0;border-left:4px solid #e74c3c;padding:10px 14px;
         border-radius:4px;font-family:monospace;font-size:12px;white-space:pre-wrap}
div[data-testid="stTextInput"] input {
    font-size: 11px !important;
    padding: 4px 6px !important;
    height: 28px !important;
}
div[data-testid="stTextInput"] label { display: none !important; }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-header">🏭 Khetawas WH Productivity Dashboard</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Source: \\\\10.0.0.25 &nbsp;|&nbsp; Sheet: Data Entry &nbsp;|&nbsp; 🔍 Column-wise search enabled</div>', unsafe_allow_html=True)

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    net_ok = os.path.isdir("\\\\10.0.0.25\\10-Warehouse")
    st.markdown(f"**Network:** {'🟢 Connected' if net_ok else '🔴 Unreachable'}")
    if st.button("🔄 Refresh"):
        st.cache_data.clear()
        st.rerun()
    st.caption("Cache TTL: 5 min")

# ── Tabs ──────────────────────────────────────────────────────────────────────
tabs = st.tabs(list(SHEETS.keys()))

for tab, (label, path) in zip(tabs, SHEETS.items()):
    with tab:
        with st.spinner(f"Loading {label}..."):
            df, err = load_sheet(path, label)

        if err:
            st.error(f"❌ {label}")
            st.markdown(f'<div class="err-box">{err}</div>', unsafe_allow_html=True)
            continue

        # ── Column-wise search filters ────────────────────────────────────────
        cols = df.columns.tolist()
        MAX_SEARCH_COLS = 10   # show search for first N cols to avoid overflow
        display_cols = cols[:MAX_SEARCH_COLS]

        with st.expander("🔍 Column Search / Filter", expanded=True):
            search_vals = {}
            # Render inputs in rows of 5
            chunk_size = 5
            for i in range(0, len(display_cols), chunk_size):
                chunk = display_cols[i:i+chunk_size]
                input_cols = st.columns(len(chunk))
                for col_widget, col_name in zip(input_cols, chunk):
                    with col_widget:
                        val = st.text_input(
                            col_name,
                            placeholder=f"🔍 {col_name}",
                            key=f"search_{label}_{col_name}",
                            label_visibility="visible"
                        )
                        search_vals[col_name] = val.strip()

            if len(cols) > MAX_SEARCH_COLS:
                st.caption(f"ℹ️ Search available for first {MAX_SEARCH_COLS} columns. All columns visible in table below.")

        # Apply filters
        filtered_df = df.copy()
        for col_name, val in search_vals.items():
            if val and col_name in filtered_df.columns:
                filtered_df = filtered_df[
                    filtered_df[col_name].fillna("").str.contains(val, case=False, na=False)
                ]

        # ── KPI strip ─────────────────────────────────────────────────────────
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown(f'<div class="kpi-box"><div class="kpi-val">{len(filtered_df):,}</div><div class="kpi-lbl">Rows (filtered)</div></div>', unsafe_allow_html=True)
        with c2:
            st.markdown(f'<div class="kpi-box"><div class="kpi-val">{len(df):,}</div><div class="kpi-lbl">Total Rows</div></div>', unsafe_allow_html=True)
        with c3:
            st.markdown(f'<div class="kpi-box"><div class="kpi-val">{len(cols)}</div><div class="kpi-lbl">Columns</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        st.dataframe(filtered_df, use_container_width=True, height=520, hide_index=True)

        csv = filtered_df.to_csv(index=False).encode("utf-8")
        st.download_button(
            f"⬇️ Download {label} (filtered)",
            data=csv,
            file_name=f"{label.replace(' ', '_')}_filtered.csv",
            mime="text/csv",
            key=f"dl_{label}"
        )
