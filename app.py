import io
import os
import re
import time
import zipfile
from datetime import datetime

import numpy as np
import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --- 0A. STAGE 1: 109-COLUMN TSE PRE-PROCESSOR ---
TARGET_COLUMNS_109 = [
    "Created By Name", "Created By User Id", "Lead Created Date", "Lead Created Time",
    "Project Name", "Project Profile Code", "Project Category", "Project Type",
    "Identity", "Project Priority", "Project Start Date", "Division", "District",
    "City", "Region", "Area", "Territory", "Road Number", "Post Office",
    "Additional Address", "Owner Name", "Owner Contact Number", "Owner Email",
    "Engineers/Architect", "Loyalty Engineer", "Contractor", "Lead", "House",
    "Project Land Size", "Project Floor", "Floor Size", "Project Size",
    "Estimated Required Bags", "Work Complete Percentage", "Remaining Bags Required",
    "Cement Brand Used", "Price Per Bag", "Retailer Name", "Remarks", "Latitude",
    "Longitude", "Visit Date", "Visit Time", "Visit Remarks", "Last Updated On",
    "Profile Status",
    "SUPERCRETE 50KG BAG 1 Ply Quantity", "SUPERCRETE 50KG BAG 1 Ply Actual/Conv. Qty", "SUPERCRETE 50KG BAG 1 Ply Repeat Sale Qty",
    "Holcim Water Protect Quantity", "Holcim Water Protect Actual/Conv. Qty", "Holcim Water Protect Repeat Sale Qty",
    "Supercrete Plus Quantity", "Supercrete Plus Actual/Conv. Qty", "Supercrete Plus Repeat Sale Qty",
    "Supercrete 50 KG Bag 2 Ply Quantity", "Supercrete 50 KG Bag 2 Ply Actual/Conv. Qty", "Supercrete 50 KG Bag 2 Ply Repeat Sale Qty",
    "Holcim Strong Structure 2 Ply Quantity", "Holcim Strong Structure 2 Ply Actual/Conv. Qty", "Holcim Strong Structure 2 Ply Repeat Sale Qty",
    "Holcim Coastal Guard Quantity", "Holcim Coastal Guard Actual/Conv. Qty", "Holcim Coastal Guard Repeat Sale Qty",
    "Powercrete BULK Quantity", "Powercrete BULK Actual/Conv. Qty", "Powercrete BULK Repeat Sale Qty",
    "Expected Delivery Date", "Status", "Notified Time", "Converted By Name",
    "Conversion Time", "TSM Remarks", "Sales Order Number", "Delivery Number",
    "Is Repeat Sale", "Sold To Name", "Sold To Contact", "Sold To Address",
    "Ship To Code", "Customer Segment", "Project Stage", "Project Status",
    "Bulk Cement Req", "Bulk Cement Type", "LHB Share Mt", "RMC Company",
    "Bulk Competition Brand", "LH Share Mt", "Bulk Pot Date1", "Bulk Pot Date2",
    "Bulk Pot Date3", "Bulk Pot Value1", "Bulk Pot Value2", "Bulk Pot Value3",
    "Bulk Tentative Start Date", "Bag Cement Req", "Bag Cement Type", "LHB Share",
    "Bag Competition Brand", "Bag Pot Date1", "Bag Pot Date2", "Bag Pot Date3",
    "Bag Pot Value1", "Bag Pot Value2", "Bag Pot Value3", "Bag Tentative Start Date",
    "Visit Count", "Total Visit Count",
]


def _is_blank_series(series: pd.Series) -> pd.Series:
    text = series.astype(str).str.strip()
    return series.isna() | (text == "") | (text.str.lower().isin(["nan", "none", "null"]))


def _detect_product_triplets(columns):
    col_set = set(columns)
    triplets = []
    for col in columns:
        if col.endswith(" Quantity"):
            prefix = col[: -len(" Quantity")]
            actual_col = f"{prefix} Actual/Conv. Qty"
            repeat_col = f"{prefix} Repeat Sale Qty"
            if actual_col in col_set and repeat_col in col_set:
                triplets.append((prefix, col, actual_col, repeat_col))
    return triplets


def process_raw_to_109_bytes(raw_bytes: bytes) -> bytes:
    xls = pd.ExcelFile(io.BytesIO(raw_bytes))
    sheet_name = "TSE Report" if "TSE Report" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=sheet_name)

    df = df[~_is_blank_series(df["Territory"])].copy().reset_index(drop=True)

    status_norm = df["Profile Status"].astype(str).str.strip().str.lower()
    df = df[~status_norm.isin(["open", "closed"])].copy().reset_index(drop=True)

    status_norm = df["Profile Status"].astype(str).str.strip().str.lower()
    repeat_norm = df["Is Repeat Sale"].astype(str).str.strip().str.upper()

    is_yes = repeat_norm.str.startswith("YES")
    is_no = repeat_norm.eq("NO")
    mask_notified_yes = (status_norm == "notified") & is_yes
    mask_notified_no = (status_norm == "notified") & is_no

    input_triplets = _detect_product_triplets(df.columns)
    for _, q_col, a_col, r_col in input_triplets:
        df.loc[mask_notified_yes, a_col] = df.loc[mask_notified_yes, q_col]
        df.loc[mask_notified_yes, r_col] = df.loc[mask_notified_yes, q_col]
        df.loc[mask_notified_yes, q_col] = np.nan
        df.loc[mask_notified_no, a_col] = df.loc[mask_notified_no, q_col]

    df.loc[status_norm == "notified", "Profile Status"] = "Converted"

    for _, q_col, a_col, r_col in input_triplets:
        r_vals = pd.to_numeric(df[r_col], errors="coerce").fillna(0)
        has_repeat_vol = r_vals > 0
        df.loc[has_repeat_vol, a_col] = df.loc[has_repeat_vol, r_col]
        df.loc[has_repeat_vol, q_col] = np.nan

    if "Notified Time" in df.columns and "Conversion Time" in df.columns:
        df["Conversion Time"] = df["Notified Time"]

    for col in TARGET_COLUMNS_109:
        if col not in df.columns:
            df[col] = np.nan
    df = df[TARGET_COLUMNS_109].copy()

    target_triplets = _detect_product_triplets(TARGET_COLUMNS_109)
    for _, q_col, a_col, r_col in target_triplets:
        for c in (q_col, a_col, r_col):
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
            if (df[c] % 1 == 0).all():
                df[c] = df[c].astype(int)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TSE Report"

    yellow_fill = PatternFill(fill_type="solid", start_color="FFFFFF00", end_color="FFFFFF00")
    repeat_headers = {r_col for _, _, _, r_col in target_triplets}

    for col_idx, col_name in enumerate(TARGET_COLUMNS_109, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FF000000")
        cell.alignment = Alignment(horizontal="left", vertical="center")
        if col_name in repeat_headers:
            cell.fill = yellow_fill

    records = df.where(pd.notna(df), None).values.tolist()
    for row_idx, row_vals in enumerate(records, start=2):
        for col_idx, val in enumerate(row_vals, start=1):
            ws.cell(row=row_idx, column=col_idx, value=val)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(TARGET_COLUMNS_109))}{len(records) + 1}"

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# --- 0B. STAGE 3: CONTACT MERGE & FORMATTED MASTER EXPORTER ---
def extract_contact(val):
    if pd.isna(val):
        return ""
    s = str(val)
    matches = re.findall(r'Contact:\s*([0-9\-\+\s]+)', s, flags=re.IGNORECASE)
    if matches:
        raw = re.sub(r'\D', '', matches[-1])
        return raw[-10:] if len(raw) >= 10 else raw
    nums = re.findall(r'\d{10,11}', s)
    if nums:
        return nums[-1][-10:]
    return ""


def build_merged_master_bytes(master_data):
    df = pd.DataFrame(master_data)
    if df.empty:
        out = io.BytesIO()
        df.to_excel(out, sheet_name='Merged_Tracker', index=False)
        out.seek(0)
        return out.getvalue()

    if 'Contact' not in df.columns:
        df['Contact'] = df['Engineer Name'].apply(extract_contact)
    else:
        df['Contact'] = df['Contact'].apply(
            lambda v: re.sub(r'\D', '', str(v))[-10:]
            if pd.notna(v) and len(re.sub(r'\D', '', str(v))) >= 10
            else (re.sub(r'\D', '', str(v)) if pd.notna(v) else "")
        )

    cols = df.columns.tolist()
    cols.remove('Contact')
    eng_idx = cols.index('Engineer Name')
    cols.insert(eng_idx + 1, 'Contact')
    df = df[cols]

    vol_and_pt_cols = [
        'HWP Vol', 'PLC+ Vol', 'CG Vol', 'HSS Vol', 'PLC Vol', 'Powercrete Vol',
        'HWP New', 'PLC+ New', 'CG New', 'HSS New', 'PLC New', 'Powercrete New',
        'Basic Pts', 'Bonus Pts', 'Grand Total'
    ]

    merged_rows = []
    merge_audit = []
    group_keys = ['Month', 'Contact'] if df['Month'].nunique() > 1 else ['Contact']

    for _, grp in df.groupby(group_keys, sort=False):
        if len(grp) == 1:
            merged_rows.append(grp.iloc[0].to_dict())
        else:
            grp_sorted = grp.sort_values(by=['Grand Total', 'Basic Pts'], ascending=[False, False])
            winner = grp_sorted.iloc[0].to_dict()
            for col in vol_and_pt_cols:
                winner[col] = grp[col].sum()
            merged_rows.append(winner)

            entries_desc = " + ".join([
                f"{str(r['Engineer Name']).strip()} ({r['Territory']} / {r['Latest TO in Territory']}: {int(r['Grand Total'])} pts)"
                for _, r in grp.iterrows()
            ])
            audit_entry = {
                'Contact': winner['Contact'],
                'Merged Engineer Name': str(winner['Engineer Name']).strip(),
                'Entries Count': len(grp),
                'Awarded Region': winner['Region'],
                'Awarded Area': winner['Area'],
                'Awarded Territory': winner['Territory'],
                'Awarded TO': winner['Latest TO in Territory'],
                'Total Basic Pts': int(winner['Basic Pts']),
                'Total Bonus Pts': int(winner['Bonus Pts']),
                'Merged Grand Total': int(winner['Grand Total']),
                'Source Rows Breakdown': entries_desc
            }
            if 'Month' in group_keys:
                audit_entry = {'Month': winner['Month'], **audit_entry}
            merge_audit.append(audit_entry)

    df_merged = pd.DataFrame(merged_rows)[cols]
    df_audit = pd.DataFrame(merge_audit)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        df_merged.to_excel(writer, sheet_name='Merged_Tracker', index=False)
        df_audit.to_excel(writer, sheet_name='Merged_Audit_Log', index=False)

    buf.seek(0)
    wb = openpyxl.load_workbook(buf)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[1].height = 26

        for row_idx in range(2, ws.max_row + 1):
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.border = thin_border
                if row_idx % 2 == 1:
                    cell.fill = zebra_fill
                col_header = ws.cell(row=1, column=col_idx).value
                if any(k in str(col_header) for k in ['Vol', 'New', 'Pts', 'Total', 'Count']):
                    cell.number_format = '#,##0'
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif str(col_header) == 'Contact':
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, ws.max_row + 1):
                val = str(ws.cell(row=row_idx, column=col_idx).value or "")
                if len(val) > max_len:
                    max_len = len(val)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 48)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue(), df_merged, df_audit


# --- 1. GLOBAL INITIAL PAGE SETUP ---
st.set_page_config(page_title="Expert Appreciation Program Live Tracker", layout="wide")

# --- 2. CONFIGURATION DATA & HELPERS ---
VALID_USERS = {f"TSE{str(i).zfill(2)}": "12121" for i in range(1, 11)}

bonus_map = {
    'Dhaka Metro North': {'HWP': 1000, 'PLC': 500},
    'Dhaka Metro South': {'HWP': 1000, 'PLC': 500},
    'Cumilla':           {'HWP': 1000, 'PLC': 500},
    'Noakhali':          {'HWP': 1000, 'PLC': 500},
    'Barishal':          {'HWP': 1000, 'CG': 800},
    'Jessore':           {'HWP': 1000, 'CG': 800},
    'Mymensingh':        {'HWP': 1000, 'HSS': 500},
    'Sylhet East':       {'HWP': 1000, 'HSS': 500},
    'Gazipur':           {'HWP': 1000},
    'Rajshahi':          {'HWP': 1000},
    'Rangpur':           {'HWP': 1000},
    'Sylhet West':       {'HWP': 1000},
    'B2B':               {'HWP': 1000, 'CG': 800}
}

base_points_config = {'HWP': 10, 'PLC+': 7, 'CG': 7, 'HSS': 5, 'PLC': 5, 'Powercrete': 7}

def sanitize_name(name):
    return re.sub(r'[<>:"/\\|?*]', '_', str(name or "Unknown")).strip()

# --- 3. LOGIN SYSTEM GATEWAY ---
def check_login():
    if "logged_in" not in st.session_state:
        st.session_state.logged_in = False

    if not st.session_state.logged_in:
        st.title("🏗️ Expert Appreciation Program Live Tracker")
        st.subheader("🔐 Please Sign In")

        user_input = st.text_input("User ID (e.g., TSE01)")
        pass_input = st.text_input("Password", type="password")

        if st.button("Login", use_container_width=True):
            if user_input in VALID_USERS and VALID_USERS[user_input] == pass_input:
                st.session_state.logged_in = True
                st.rerun()
            else:
                st.error("Invalid User ID or Password")
        st.markdown("---")
        st.info("**For Support:** MD. Abdullah Al Naim | 📞 01647381391")
        return False
    return True

# --- 4. MAIN APPLICATION LOGIC ---
if check_login():
    if st.sidebar.button("Logout"):
        st.session_state.logged_in = False
        st.rerun()

    st.sidebar.markdown("---")
    st.sidebar.info("**Support:** MD. Abdullah Al Naim\nAssistant Engineer\nContact: 01647381391")

    st.title("🏗️ Expert Appreciation Program 2026 Live Tracker")
    st.markdown("**Admin Support:** MD. Abdullah Al Naim | 01647381391")
    st.markdown("---")

    uploaded_file = st.file_uploader("Upload Raw TSE Report (Excel)", type=["xlsx"])

    if uploaded_file:
        with st.spinner('⏳ Processing Raw Report to 109-Column Upload & Mapping Columns...'):
            processed_109_bytes = process_raw_to_109_bytes(uploaded_file.getvalue())
            processed_109_stream = io.BytesIO(processed_109_bytes)

            st.download_button(
                label="⬇️ Download Intermediate 109-Column Processed File",
                data=processed_109_bytes,
                file_name=f"{uploaded_file.name.rsplit('.', 1)[0]}_Processed_Upload.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

            df = pd.read_excel(processed_109_stream)

            col_to, col_date, col_p_code = df.columns[0], df.columns[71], df.columns[5]
            col_region, col_area, col_territory = df.columns[14], df.columns[15], df.columns[16]

            df[col_date] = pd.to_datetime(df[col_date], dayfirst=True, errors='coerce')
            df = df.dropna(subset=[col_date])
            df['MonthYear'] = df[col_date].dt.strftime('%B %Y')
            df['MonthName'] = df[col_date].dt.strftime('%B')

            eng_col = 'Loyalty Engineer' if 'Loyalty Engineer' in df.columns else 'Engineers/Architect'
            df['Expert Name'] = df[eng_col].fillna(df['Engineers/Architect'])
            df = df.sort_values(by=col_date)

            df['Expert Name'] = df.groupby(col_p_code)['Expert Name'].transform(
                lambda x: x.dropna().iloc[-1] if not x.dropna().empty else None
            )
            df = df.dropna(subset=['Expert Name'])

            # Normalize product quantity structures
            df['Act_HWP'] = df['Holcim Water Protect Actual/Conv. Qty'].fillna(0)
            df['Act_PLC+'] = df['Supercrete Plus Actual/Conv. Qty'].fillna(0)
            df['Act_CG'] = df['Holcim Coastal Guard Actual/Conv. Qty'].fillna(0)
            df['Act_HSS'] = df['Holcim Strong Structure 2 Ply Actual/Conv. Qty'].fillna(0)
            df['Act_PLC'] = (df['SUPERCRETE 50KG BAG 1 Ply Actual/Conv. Qty'].fillna(0) +
                             df['Supercrete 50 KG Bag 2 Ply Actual/Conv. Qty'].fillna(0))

            # CRITICAL TARGET FIX: Target actual volume conversions column for Powercrete
            powercrete_col = [c for c in df.columns if 'powercrete' in str(c).lower() and 'actual' in str(c).lower()]
            if powercrete_col:
                df['Act_Powercrete'] = df[powercrete_col[0]].fillna(0)
            else:
                alt_pc = [c for c in df.columns if 'powercrete' in str(c).lower()]
                df['Act_Powercrete'] = df[alt_pc[0]].fillna(0) if alt_pc else 0

        if "view_mode" not in st.session_state:
            st.session_state.view_mode = "point_tracker"

        m_col1, m_col2, m_col3 = st.columns(3)
        if m_col1.button("🎯 Individual Point Tracker", use_container_width=True):
            st.session_state.view_mode = "point_tracker"
        if m_col2.button("📊 Performance Summary", use_container_width=True):
            st.session_state.view_mode = "summary_table"
        if m_col3.button("📂 Master File Generator", use_container_width=True):
            st.session_state.view_mode = "master_generator"

        st.markdown("---")

        def get_options(data, column):
            return ["All"] + sorted(data[column].unique().astype(str).tolist())

        sel_month = st.sidebar.selectbox("Month", get_options(df, 'MonthYear'))
        f_df = df if sel_month == "All" else df[df['MonthYear'] == sel_month]

        sel_reg = st.sidebar.selectbox("Region", get_options(f_df, col_region))
        f_df = f_df if sel_reg == "All" else f_df[f_df[col_region] == sel_reg]

        sel_area = st.sidebar.selectbox("Area", get_options(f_df, col_area))
        f_df = f_df if sel_area == "All" else f_df[f_df[col_area] == sel_area]

        sel_terr = st.sidebar.selectbox("Territory", get_options(f_df, col_territory))
        f_df = f_df if sel_terr == "All" else f_df[f_df[col_territory] == sel_terr]

        sel_to = st.sidebar.selectbox("TO Name", get_options(f_df, col_to))
        final_df = f_df if sel_to == "All" else f_df[f_df[col_to] == sel_to]

        if st.session_state.view_mode == "point_tracker":
            sel_expert = st.sidebar.selectbox("Expert Name", get_options(final_df, 'Expert Name'))
            final_report_df = final_df if sel_expert == "All" else final_df[final_df['Expert Name'] == sel_expert]
            target_count = len(final_report_df['Expert Name'].unique())
        else:
            target_count = len(final_df['Expert Name'].unique())
            final_report_df = final_df

        st.success(f"📌 **Targets Found:** {target_count} Unique Experts identified matching current criteria filters.")

        est_cols = ['Holcim Water Protect Actual/Conv. Qty', 'Supercrete Plus Actual/Conv. Qty', 'SUPERCRETE 50KG BAG 1 Ply Actual/Conv. Qty', 'Holcim Strong Structure 2 Ply Actual/Conv. Qty', 'Holcim Coastal Guard Actual/Conv. Qty', 'Supercrete 50 KG Bag 2 Ply Actual/Conv. Qty']
        est_cols += [c for c in df.columns if 'powercrete' in str(c).lower() and 'actual' in str(c).lower()]
        df['Normal_Sum'] = df[est_cols].fillna(0).sum(axis=1)

        project_status_map = df.groupby(col_p_code)['Normal_Sum'].sum().apply(lambda x: 'New' if x > 0 else 'Old').to_dict()

        # --- MODE 1: INDIVIDUAL POINT TRACKER REPORT SYSTEM ---
        if st.session_state.view_mode == "point_tracker":
            st.subheader("🎯 Mode: Individual Report Generator")
            if st.button("🚀 Generate Individual ZIP", use_container_width=True):
                with st.spinner('📦 Processing and Organizing Folder Structure...'):
                    zip_buffer = io.BytesIO()
                    display_sum_df, display_proj_df = None, None

                    with zipfile.ZipFile(zip_buffer, "w") as zf:
                        experts = final_report_df['Expert Name'].unique()
                        pb = st.progress(0, text="Processing individual engineer sheets...")

                        for i, expert in enumerate(experts):
                            exp_df = final_report_df[final_report_df['Expert Name'] == expert].copy()
                            latest_row = exp_df.sort_values(by=col_date, ascending=False).iloc[0]
                            summary_list, project_summary, already_counted = [], [], set()

                            for product in base_points_config.keys():
                                qty_total = exp_df[f"Act_{product}"].sum()
                                basic_pts = qty_total * base_points_config[product]
                                new_sites, bonus_pts = 0, 0

                                for p_code in exp_df[col_p_code].unique():
                                    if project_status_map.get(p_code, 'Old') == 'New' and p_code not in already_counted:
                                        p_rows = exp_df[exp_df[col_p_code] == p_code]

                                        current_area = latest_row[col_area] if pd.notna(latest_row[col_area]) else "Unknown"
                                        current_region = latest_row[col_region] if pd.notna(latest_row[col_region]) else "Unknown"

                                        local_bonus_conf = bonus_map.get(current_area, bonus_map.get(current_region, {}))
                                        best_val, winner = -1, None

                                        for p in base_points_config.keys():
                                            if p_rows[f"Act_{p}"].sum() > 0:
                                                v = local_bonus_conf.get(p, 0)
                                                if v > best_val: best_val, winner = v, p
                                        if winner == product:
                                            new_sites, bonus_pts = new_sites+1, bonus_pts+best_val
                                            already_counted.add(p_code)

                                summary_list.append([product, int(qty_total), int(basic_pts), new_sites, int(bonus_pts), int(basic_pts + bonus_pts)])

                            sum_df = pd.DataFrame(summary_list, columns=['Brand', 'Qty', 'Basic Points', 'New Sites', 'Bonus Points', 'Total Points'])
                            sum_df.loc[len(sum_df)] = ['GRAND TOTAL'] + sum_df.iloc[:, 1:].sum().tolist()

                            addr_cols = {'Project Name': 4, 'District': 12, 'City': 13, 'Road Number': 17, 'Post Office': 18, 'Owner Name': 20}
                            for pc in exp_df[col_p_code].unique():
                                pr = exp_df[exp_df[col_p_code] == pc]
                                rd = [pc]
                                for c, idx in addr_cols.items():
                                    rd.append(pr.iloc[0][df.columns[idx]])
                                for b in ['Act_CG', 'Act_PLC', 'Act_HSS', 'Act_HWP', 'Act_PLC+', 'Act_Powercrete']:
                                    rd.append(int(pr[b].sum()))
                                project_summary.append(rd)

                            p_df = pd.DataFrame(project_summary, columns=['Project Code', 'Name', 'District', 'City', 'Road', 'PO', 'Owner', 'CG', 'PLC', 'HSS', 'HWP', 'PLC+', 'Powercrete'])
                            excel_out = io.BytesIO()

                            with pd.ExcelWriter(excel_out, engine='openpyxl') as writer:
                                pd.DataFrame([['Expert Name:', expert], ['TO:', latest_row[col_to]]]).to_excel(writer, index=False, header=False, sheet_name='Summary')
                                sum_df.to_excel(writer, index=False, startrow=4, sheet_name='Summary')
                                p_df.to_excel(writer, index=False, sheet_name='Project Details')

                            f_reg = sanitize_name(latest_row[col_region]) if pd.notna(latest_row[col_region]) else "B2B_Region"
                            f_area = sanitize_name(latest_row[col_area]) if pd.notna(latest_row[col_area]) else "No_Area"
                            f_terr = sanitize_name(latest_row[col_territory]) if pd.notna(latest_row[col_territory]) else "No_Territory"
                            f_to = sanitize_name(latest_row[col_to]) if pd.notna(latest_row[col_to]) else "No_TO"

                            folder_path = f"{f_reg}/{f_area}/{f_terr}/{f_to}"
                            zf.writestr(f"{folder_path}/{sanitize_name(expert)}.xlsx", excel_out.getvalue())

                            if len(experts) == 1:
                                display_sum_df, display_proj_df = sum_df, p_df
                            pb.progress((i + 1) / len(experts))

                    st.toast("✅ Reports Generated!")
                    if display_sum_df is not None:
                        st.table(display_sum_df)
                        st.dataframe(display_proj_df, hide_index=True, use_container_width=True)
                    st.download_button("⬇️ Download Organized ZIP", data=zip_buffer.getvalue(), file_name="Expert_Loyalty_Reports.zip", use_container_width=True)

        # --- MODE 2: SUMMARY TABLE BROADCAST VIEW ---
        elif st.session_state.view_mode == "summary_table":
            st.subheader("📊 National Performance Summary")
            with st.spinner('🏗️ Calculating Totals...'):
                perf_list = []
                for expert in final_df['Expert Name'].unique():
                    exp_df = final_df[final_df['Expert Name'] == expert]
                    latest_row = exp_df.sort_values(by=col_date, ascending=False).iloc[0]
                    vols = [int(exp_df[f'Act_{p}'].sum()) for p in ['HWP', 'PLC+', 'CG', 'HSS', 'PLC', 'Powercrete']]
                    total_pts = (vols[0]*10 + vols[1]*7 + vols[2]*7 + vols[3]*5 + vols[4]*5 + vols[5]*7)
                    perf_list.append([latest_row[col_region], latest_row[col_to], expert] + vols + [sum(vols), int(total_pts)])

                res_df = pd.DataFrame(perf_list, columns=['Region', 'TO Name', 'Expert Name', 'HWP', 'PLC+', 'CG', 'HSS', 'PLC', 'Powercrete', 'Total Qty', 'Total Points'])
                st.dataframe(res_df.sort_values('Total Points', ascending=False), use_container_width=True, hide_index=True)

        # --- MODE 3: MASTER GENERATOR (MULTI-TERRITORY RELATIONAL MATRIX + CONTACT MERGE) ---
        elif st.session_state.view_mode == "master_generator":
            st.subheader("📂 Master File Generator")
            if st.button("🚀 Generate Master Excel", use_container_width=True):
                with st.spinner('🛠️ Building Multi-Territory Master Matrix & Merging by Contact...'):
                    master_data = []
                    grouped = final_df.groupby(['Expert Name', col_region, col_area, col_territory], dropna=False)

                    total_groups = len(grouped)
                    pb_m = st.progress(0)

                    for idx, ((expert, region, area, territory), exp_terr_df) in enumerate(grouped):
                        latest_row = exp_terr_df.sort_values(by=col_date, ascending=False).iloc[0]
                        total_basic, total_bonus, already_counted = 0, 0, set()
                        v_map, s_map = {}, {}

                        for brand in base_points_config.keys():
                            v_map[brand] = int(exp_terr_df[f'Act_{brand}'].sum())
                            total_basic += v_map[brand] * base_points_config[brand]

                            site_count = 0
                            for p_code in exp_terr_df[col_p_code].unique():
                                if project_status_map.get(p_code, 'Old') == 'New' and p_code not in already_counted:
                                    p_rows = exp_terr_df[exp_terr_df[col_p_code] == p_code]

                                    lk_area = area if pd.notna(area) else "Unknown"
                                    lk_region = region if pd.notna(region) else "Unknown"
                                    local_bonus = bonus_map.get(lk_area, bonus_map.get(lk_region, {}))
                                    best_b, win = -1, None

                                    for b in base_points_config.keys():
                                        if p_rows[f'Act_{b}'].sum() > 0:
                                            val = local_bonus.get(b, 0)
                                            if val > best_b: best_b, win = val, b
                                    if win == brand:
                                        site_count, total_bonus = site_count+1, total_bonus+best_b
                                        already_counted.add(p_code)
                            s_map[brand] = site_count

                        master_data.append({
                            'Month': latest_row['MonthName'],
                            'Engineer Name': expert,
                            'Region': region if pd.notna(region) else "B2B",
                            'Area': area if pd.notna(area) else "N/A",
                            'Territory': territory if pd.notna(territory) else "N/A",
                            'Latest TO in Territory': latest_row[col_to],
                            'HWP Vol': v_map['HWP'], 'PLC+ Vol': v_map['PLC+'], 'CG Vol': v_map['CG'], 'HSS Vol': v_map['HSS'], 'PLC Vol': v_map['PLC'], 'Powercrete Vol': v_map['Powercrete'],
                            'HWP New': s_map['HWP'], 'PLC+ New': s_map['PLC+'], 'CG New': s_map['CG'], 'HSS New': s_map['HSS'], 'PLC New': s_map['PLC'], 'Powercrete New': s_map['Powercrete'],
                            'Basic Pts': int(total_basic), 'Bonus Pts': int(total_bonus), 'Grand Total': int(total_basic + total_bonus)
                        })
                        pb_m.progress((idx + 1) / total_groups)

                    merged_bytes, df_merged, df_audit = build_merged_master_bytes(master_data)
                    st.toast("🚀 Multi-Territory Merged Master File Ready!")
                    st.download_button(
                        "⬇️ Download Merged Master Excel",
                        merged_bytes,
                        f"Master_Expert_Tracker_{sel_month}_Merged.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                    if not df_audit.empty:
                        with st.expander(f"Merged Audit Log ({len(df_audit)} duplicate groups)"):
                            st.dataframe(df_audit, use_container_width=True, hide_index=True)