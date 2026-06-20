import streamlit as st
import pandas as pd
import zipfile
import io

st.title("Excel Splitter")

uploaded_file = st.file_uploader(
    "Upload Excel File",
    type=["xlsx", "xls"]
)

if uploaded_file:

    excel = pd.ExcelFile(uploaded_file)

    sheet_name = st.selectbox(
        "Select Sheet",
        excel.sheet_names
    )

    df = pd.read_excel(uploaded_file, sheet_name=sheet_name)

    columns = list(df.columns)

    split_column = st.selectbox(
        "Select Split Column",
        columns
    )

    sort_column = st.selectbox(
        "Select Sort Column",
        columns
    )

    if st.button("Generate Files"):

        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(
            zip_buffer,
            "w",
            zipfile.ZIP_DEFLATED
        ) as zip_file:

            sno_column = df.columns[0]

            for value, group in df.groupby(split_column):

                group = group.sort_values(
                    by=sort_column,
                    ascending=True
                )

                group = group.reset_index(drop=True)

                group[sno_column] = range(
                    1,
                    len(group) + 1
                )

                excel_buffer = io.BytesIO()

                with pd.ExcelWriter(
                    excel_buffer,
                    engine="openpyxl"
                ) as writer:
                    group.to_excel(
                        writer,
                        index=False
                    )

                safe_name = str(value)
                safe_name = safe_name.replace("/", "_")
                safe_name = safe_name.replace("\\", "_")

                zip_file.writestr(
                    f"{safe_name}.xlsx",
                    excel_buffer.getvalue()
                )

        zip_buffer.seek(0)

        st.success("Files Generated Successfully")

        st.download_button(
            label="Download ZIP",
            data=zip_buffer,
            file_name="split_files.zip",
            mime="application/zip"
        )
