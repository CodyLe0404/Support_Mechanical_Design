import streamlit as st
from io import BytesIO

from processor import process_excel, format_output


st.set_page_config(page_title="BOM Converter", layout="wide")

st.title("🔧 BOM Excel Converter")

uploaded_file = st.file_uploader("Upload Excel file (.xlsx)", type=["xlsx"])

# Clear result when user uploads new file
if uploaded_file is None:
    st.session_state.pop("df_result", None)
else:
    file_name = uploaded_file.name
    file_name = str(file_name).split('.')[0]
    file_name_output = f"{file_name}_Output_Data.xlsx"

# ---------------------------
# PROCESS BUTTON
# ---------------------------
if st.button("⚙️ Process File"):
    if not uploaded_file:
        st.warning("⚠️ Please upload a file first")
    else:
        with st.spinner("Processing..."):

            temp_path = "temp.xlsx"
            with open(temp_path, "wb") as f:
                f.write(uploaded_file.read())

            all_result, headers = process_excel(temp_path)
            df_result = format_output(all_result, headers)

            # Save result in session
            st.session_state["df_result"] = df_result

        st.success("✅ Processing complete!")

# ---------------------------
# SHOW RESULT
# ---------------------------
if "df_result" in st.session_state:
    df_result = st.session_state["df_result"]

    st.dataframe(df_result, use_container_width=True)

    # ---------------------------
    # OPTIONAL DOWNLOAD BUTTON
    # ---------------------------
    output = BytesIO()
    df_result.to_excel(output, index=False)
    output.seek(0)

    st.download_button(
        label="📥 Download File",
        data=output,
        file_name=file_name_output,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

