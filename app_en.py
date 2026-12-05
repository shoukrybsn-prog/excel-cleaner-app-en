from __future__ import annotations

from io import BytesIO

import openpyxl
import pandas as pd
import streamlit as st

from cleaner_en import CleaningOptions, clean_excel_dataframe


st.set_page_config(
    page_title="Excel File Cleaner",
    page_icon="📊",
    layout="wide",
)

st.title("Excel File Cleaning App")
st.caption("Web app to clean Excel files (`xlsx` and `xls`) and export a clean workbook with a change report.")


def inspect_excel_file(file_bytes: bytes, file_name: str) -> tuple[list[str], int]:
    sheet_names: list[str] = []
    merged_count = 0

    if file_name.lower().endswith(".xlsx"):
        wb = openpyxl.load_workbook(BytesIO(file_bytes), read_only=False, data_only=True)
        sheet_names = wb.sheetnames
        for name in sheet_names:
            merged_count += len(wb[name].merged_cells.ranges)
        wb.close()
    else:
        excel_file = pd.ExcelFile(BytesIO(file_bytes))
        sheet_names = excel_file.sheet_names

    return sheet_names, merged_count


def to_excel_bytes(cleaned_df: pd.DataFrame, report_df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        cleaned_df.to_excel(writer, index=False, sheet_name="Cleaned_Data")
        report_df.to_excel(writer, index=False, sheet_name="Cleaning_Report")
    output.seek(0)
    return output.getvalue()


uploaded_file = st.file_uploader(
    "Upload Excel File",
    type=["xlsx", "xls"],
)

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    sheet_names, merged_count = inspect_excel_file(file_bytes, uploaded_file.name)

    if merged_count > 0:
        st.warning(
            f"Warning: The file contains {merged_count} merged cell range(s); unmerging headers before processing is recommended for column accuracy."
        )

    selected_sheet = st.selectbox(
        "Select Worksheet (Sheet)",
        options=sheet_names,
    )
    raw_df = pd.read_excel(BytesIO(file_bytes), sheet_name=selected_sheet)

    st.subheader("Data Preview Before Cleaning")
    col_a, col_b = st.columns(2)
    col_a.metric("Row Count", len(raw_df))
    col_b.metric("Column Count", len(raw_df.columns))
    st.dataframe(raw_df.head(20), use_container_width=True)

    st.subheader("Cleaning Settings")
    c1, c2, c3 = st.columns(3)

    with c1:
        strip_ws = st.checkbox("Remove Extra Whitespace", value=True)
        norm_cols = st.checkbox("Normalize Column Names", value=True)
        norm_ar = st.checkbox("Normalize Arabic Letters (أ/إ/آ, ى, ة)", value=True)
        rm_diacritics = st.checkbox("Remove Arabic Diacritics", value=True)

    with c2:
        drop_empty = st.checkbox("Drop Completely Empty Rows", value=True)
        drop_dups = st.checkbox("Remove Duplicate Rows", value=True)
        dup_cols = st.multiselect(
            "Duplicate Check Columns (Leave empty to check all columns)",
            options=list(raw_df.columns),
        )

    with c3:
        missing_choice = st.selectbox(
            "Handle Missing Values",
            options=["keep", "drop_rows", "fill_default"],
            format_func=lambda x: {
                "keep": "Keep As Is",
                "drop_rows": "Drop Rows with Missing Values",
                "fill_default": "Fill Missing Values with Default",
            }[x],
        )
        default_txt = st.text_input("Default Value for Text", value="Unspecified")
        default_num = st.number_input("Default Value for Numbers", value=0.0)

    c4, c5 = st.columns(2)
    with c4:
        num_cols = st.multiselect("Columns to Treat as Numbers", options=list(raw_df.columns))
    with c5:
        dt_cols = st.multiselect("Columns to Treat as Dates", options=list(raw_df.columns))

    if st.button("Run Cleaning", type="primary"):
        options = CleaningOptions(
            strip_whitespace=strip_ws,
            normalize_columns=norm_cols,
            normalize_arabic_text=norm_ar,
            remove_diacritics=rm_diacritics,
            drop_empty_rows=drop_empty,
            drop_duplicates=drop_dups,
            duplicate_subset=dup_cols,
            missing_strategy=missing_choice,
            default_text_value=default_txt,
            default_numeric_value=float(default_num),
            numeric_columns=num_cols,
            date_columns=dt_cols,
        )

        cleaned_df, report_df = clean_excel_dataframe(raw_df, options)

        st.subheader("Results After Cleaning")
        m1, m2, m3 = st.columns(3)
        m1.metric("Rows After Cleaning", len(cleaned_df), delta=len(cleaned_df) - len(raw_df))
        m2.metric("Columns After Cleaning", len(cleaned_df.columns))
        m3.metric("Report Items Count", len(report_df))

        st.dataframe(cleaned_df.head(30), use_container_width=True)

        st.subheader("Changes Report")
        st.dataframe(report_df, use_container_width=True)

        excel_out = to_excel_bytes(cleaned_df, report_df)
        base_name = uploaded_file.name.rsplit(".", 1)[0]
        st.download_button(
            label="Download Cleaned Excel & Report",
            data=excel_out,
            file_name=f"{base_name}_cleaned.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )