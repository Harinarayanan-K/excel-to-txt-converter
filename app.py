import streamlit as st
import openpyxl

st.title("Excel to TXT Converter")

uploaded_file = st.file_uploader("Upload your Excel file", type=["xlsx"])

if uploaded_file is not None:
    wb = openpyxl.load_workbook(uploaded_file, data_only=True)

    if "COVERTOR" in wb.sheetnames:
        ws = wb["COVERTOR"]
    else:
        ws = wb.active

    lines = []

    # AK column = 37
    for row in range(1, ws.max_row + 1):
        value = ws.cell(row=row, column=37).value

        if value is not None:
            value = str(value).strip()

            if value.startswith('"IH"') or value.startswith('"ID"'):
                lines.append(value)

    txt_content = "\n".join(lines)

    st.success(f"{len(lines)} lines converted")

    st.text_area("Preview", txt_content, height=300)

    st.download_button(
        "Download TXT",
        txt_content,
        file_name="converted_output.txt",
        mime="text/plain"
    )