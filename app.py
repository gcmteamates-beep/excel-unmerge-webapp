
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from io import BytesIO

st.title("Excel Unmerge Tool")

uploaded_file = st.file_uploader("Upload Excel File", type=["xlsx"])

if uploaded_file:
    wb = load_workbook(uploaded_file)
    ws = wb.active

    merged_ranges = list(ws.merged_cells.ranges)

    for merged_range in merged_ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
        top_left_value = ws.cell(row=min_row, column=min_col).value
        
        ws.unmerge_cells(str(merged_range))
        
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                ws.cell(row=row, column=col).value = top_left_value

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    st.success("File processed successfully!")

    st.download_button(
        label="Download Unmerged File",
        data=output,
        file_name="Unmerged_File.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
