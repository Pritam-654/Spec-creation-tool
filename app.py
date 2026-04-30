import streamlit as st
import pandas as pd
import tempfile
import os
import io
import zipfile
from datetime import datetime
from openpyxl import Workbook, load_workbook

st.set_page_config(page_title="Spec Automation Tool", layout="wide")

# =========================
# STYLE (Professional UI)
# =========================
st.markdown("""
    <style>
    .main-title {font-size:32px; font-weight:700;}
    .section-title {font-size:22px; font-weight:600; margin-top:20px;}
    .card {padding:20px; border-radius:10px; background-color:#f8f9fa;}
    </style>
""", unsafe_allow_html=True)

# =========================
# UTIL FUNCTIONS
# =========================
def excel_col_to_index(col):
    col = col.upper()
    index = 0
    for c in col:
        index = index * 26 + (ord(c) - ord('A') + 1)
    return index - 1


# =========================
# STEP 1 FUNCTION (YOUR CODE MODIFIED)
# =========================
def extract_and_map(input_file, total_tab_name, dependent_file, output_file,
                   support_start_col, support_end_col,
                   contrib_start_col, contrib_end_col,
                   progress_bar, log_box):

    def log(msg):
        log_box.write(msg)

    progress_bar.progress(5, text="Initializing...")

    support_start = excel_col_to_index(support_start_col)
    support_end = excel_col_to_index(support_end_col)
    contrib_start = excel_col_to_index(contrib_start_col)
    contrib_end = excel_col_to_index(contrib_end_col)

    xl = pd.ExcelFile(input_file)
    log(f"Loaded workbook with {len(xl.sheet_names)} sheets")

    dep_df = pd.read_excel(dependent_file, header=None)
    dependent_list = dep_df.iloc[:, 0].astype(str).str.strip().tolist()

    progress_bar.progress(20, text="Extracting Max Support...")

    df_total = pd.read_excel(input_file, sheet_name=total_tab_name, header=None)

    vars_start_row = 10
    time_period_row = 2

    variables = []
    v = vars_start_row
    while True:
        val = df_total.at[v, 3]
        if pd.isna(val) or val == "":
            break
        variables.append(str(val).strip())
        v += 1

    support_data = df_total.iloc[
        vars_start_row:vars_start_row + len(variables),
        support_start:support_end + 1
    ]

    max_map = {}
    for idx, var in enumerate(variables):
        row_vals = support_data.iloc[idx]
        if row_vals.isna().all():
            max_map[var] = ("", None)
            continue

        col_pos = row_vals.values.argmax()
        actual_col = support_start + col_pos
        max_period = str(df_total.iloc[time_period_row, actual_col]).split("/")[0].strip()
        max_val = row_vals.iloc[col_pos]
        max_map[var] = (max_period, max_val)

    progress_bar.progress(50, text="Mapping Contributions...")

    wb = Workbook()
    ws_summary = wb.active
    ws_summary.title = "Summary"
    ws_summary.append(["Variable", "Max Period", "Value"])

    for var, (p, v) in max_map.items():
        ws_summary.append([var, p, v])

    for sheet_name in xl.sheet_names:
        if sheet_name == total_tab_name:
            continue

        df = pd.read_excel(input_file, sheet_name=sheet_name, header=None)

        if df.shape[0] <= 3:
            continue

        dep_val = str(df.at[3, 5]).strip()
        if dep_val not in dependent_list:
            continue

        ws = wb.create_sheet(title=sheet_name)

        vars_sheet = []
        r = vars_start_row
        while True:
            val = df.at[r, 3]
            if pd.isna(val) or val == "":
                break
            vars_sheet.append(str(val).strip())
            r += 1

        contrib_periods = df.iloc[time_period_row, contrib_start:contrib_end + 1].tolist()
        contrib_data = df.iloc[
            vars_start_row:vars_start_row + len(vars_sheet),
            contrib_start:contrib_end + 1
        ]

        for idx, var in enumerate(vars_sheet):
            max_period, _ = max_map.get(var, ("", None))

            if max_period in contrib_periods:
                col = contrib_periods.index(max_period)
                contrib_val = contrib_data.iloc[idx, col]
                ws.append([var, max_period, contrib_val])

    wb.save(output_file)

    progress_bar.progress(100, text="Step 1 Completed ✅")


# =========================
# STEP 2 FUNCTIONS
# =========================
def load_period_mapping(path):
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    periods = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[2]:
            periods.append((row[0], row[1], row[2], row[3]))

    periods.sort(key=lambda x: x[3])
    return periods


def load_contrib_tabs(path):
    contrib = {}
    wb = load_workbook(path, data_only=True)

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        rows = []

        for row in ws.iter_rows(min_row=2, values_only=True):
            if row and row[0] and row[2]:
                rows.append((row[0], row[2], row[4], row[5]))

        contrib[sheet] = rows

    return contrib


def process_spec(input_periods, contrib_map, spec_path, output_path, a4, b4, c4):
    spec_name = os.path.splitext(os.path.basename(spec_path))[0]

    if spec_name not in contrib_map:
        return

    wb = load_workbook(spec_path)
    ws = wb["Base Hypothesis"]

    ws.cell(row=4, column=1).value = a4
    ws.cell(row=4, column=2).value = b4
    ws.cell(row=4, column=3).value = c4

    wb.save(output_path)


# =========================
# UI START
# =========================
st.markdown('<div class="main-title">🚀 Spec Automation Tool</div>', unsafe_allow_html=True)

# =========================
# STEP 1
# =========================
st.markdown('<div class="section-title">Step 1: Generate QC File</div>', unsafe_allow_html=True)

input_file = st.file_uploader("Upload Model File", type=["xlsx"])
dependent_file = st.file_uploader("Upload Dependent File", type=["xlsx"])

col1, col2 = st.columns(2)

with col1:
    support_start = st.text_input("Support Start", "DI")
    support_end = st.text_input("Support End", "DZ")

with col2:
    contrib_start = st.text_input("Contribution Start", "CF")
    contrib_end = st.text_input("Contribution End", "CW")

if st.button("▶️ Run Step 1"):

    progress = st.progress(0)
    log_box = st.empty()

    input_path = tempfile.NamedTemporaryFile(delete=False).name
    dep_path = tempfile.NamedTemporaryFile(delete=False).name
    output_path = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx").name

    with open(input_path, "wb") as f:
        f.write(input_file.read())

    with open(dep_path, "wb") as f:
        f.write(dependent_file.read())

    extract_and_map(
        input_path, "Total", dep_path, output_path,
        support_start, support_end, contrib_start, contrib_end,
        progress, log_box
    )

    with open(output_path, "rb") as f:
        st.download_button("⬇️ Download QC File", f, "QC_output.xlsx")

    st.session_state["step1_done"] = True


# =========================
# STEP 2
# =========================
if st.session_state.get("step1_done"):

    st.markdown('<div class="section-title">Step 2: Upload QC & Run Specs</div>', unsafe_allow_html=True)

    qc_file = st.file_uploader("Upload QC File", type=["xlsx"])
    period_file = st.file_uploader("Upload Period Mapping", type=["xlsx"])
    spec_files = st.file_uploader("Upload Spec Files", accept_multiple_files=True)

    a4 = st.date_input("A4 Date")
    b4 = st.date_input("B4 Date")
    c4 = st.date_input("C4 Date")

    if st.button("🚀 Run Step 2"):

        progress = st.progress(0)

        qc_path = tempfile.NamedTemporaryFile(delete=False).name
        period_path = tempfile.NamedTemporaryFile(delete=False).name

        with open(qc_path, "wb") as f:
            f.write(qc_file.read())

        with open(period_path, "wb") as f:
            f.write(period_file.read())

        input_periods = load_period_mapping(period_path)
        contrib_map = load_contrib_tabs(qc_path)

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, "w") as zipf:

            for i, spec in enumerate(spec_files):
                spec_path = tempfile.NamedTemporaryFile(delete=False).name
                with open(spec_path, "wb") as f:
                    f.write(spec.read())

                output_path = spec.name.replace(".xlsx", "_updated.xlsx")

                process_spec(input_periods, contrib_map, spec_path, output_path, a4, b4, c4)

                zipf.write(output_path, output_path)

                progress.progress((i+1)/len(spec_files))

        st.success("✅ All Specs Processed!")

        st.download_button("⬇️ Download All Outputs (ZIP)", zip_buffer.getvalue(), "updated_specs.zip")