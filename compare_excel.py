import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Excel Comparison Tool", layout="wide")

st.title("Excel Comparison Tool")
st.write("Upload an OLD and NEW Excel workbook to compare changes.")

old_file = st.file_uploader("Upload OLD Excel file", type=["xlsx"])
new_file = st.file_uploader("Upload NEW Excel file", type=["xlsx"])

if old_file and new_file:
    old_excel = pd.ExcelFile(old_file)
    new_excel = pd.ExcelFile(new_file)

    common_sheets = list(set(old_excel.sheet_names) & set(new_excel.sheet_names))

    if not common_sheets:
        st.error("No matching sheet names found between the two files.")
    else:
        sheet_name = st.selectbox("Choose sheet to compare", common_sheets)

        old_df = pd.read_excel(old_file, sheet_name=sheet_name)
        new_df = pd.read_excel(new_file, sheet_name=sheet_name)

        common_columns = list(set(old_df.columns) & set(new_df.columns))

        key_column = st.selectbox(
            "Choose the key column that uniquely identifies each row",
            common_columns
        )

        if st.button("Compare Files"):

            if old_df[key_column].duplicated().any() or new_df[key_column].duplicated().any():
                st.error(
                    f"The key column '{key_column}' has duplicate values. "
                    "Please choose a column with unique values."
                )
                st.stop()

            old_df = old_df.set_index(key_column)
            new_df = new_df.set_index(key_column)

            added = new_df[~new_df.index.isin(old_df.index)]
            deleted = old_df[~old_df.index.isin(new_df.index)]

            common_ids = old_df.index.intersection(new_df.index)
            modified_rows = []

            for row_id in common_ids:
                for col in common_columns:
                    if col == key_column:
                        continue

                    old_value = old_df.at[row_id, col] if col in old_df.columns else None
                    new_value = new_df.at[row_id, col] if col in new_df.columns else None

                    if pd.isna(old_value) and pd.isna(new_value):
                        continue

                    if old_value != new_value:
                        modified_rows.append({
                            key_column: row_id,
                            "Column Changed": col,
                            "Old Value": old_value,
                            "New Value": new_value
                        })

            modified = pd.DataFrame(modified_rows)

            output = BytesIO()

            with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
                added.reset_index().to_excel(writer, sheet_name="Added Rows", index=False)
                deleted.reset_index().to_excel(writer, sheet_name="Deleted Rows", index=False)
                modified.to_excel(writer, sheet_name="Modified Cells", index=False)

            st.success("Comparison complete!")

            st.subheader("Added Rows")
            st.dataframe(added)

            st.subheader("Deleted Rows")
            st.dataframe(deleted)

            st.subheader("Modified Cells")
            st.dataframe(modified)

            st.download_button(
                label="Download Comparison Report",
                data=output.getvalue(),
                file_name="excel_comparison_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )