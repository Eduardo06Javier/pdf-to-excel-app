import streamlit as st
import camelot
import pandas as pd
import tempfile
import os

st.set_page_config(page_title="PDF → Excel/CSV", layout="centered")

st.title("📄 PDF to Tables Converter")
st.write("Upload a PDF and extract tables into Excel or CSV.")

uploaded_file = st.file_uploader("Upload your PDF", type="pdf")
formato = st.selectbox("Export format", ["Excel", "CSV"])

if uploaded_file:
    st.success("File uploaded successfully")

    if st.button("Process"):
        with st.spinner("Processing PDF..."):

            # Guardar temporal
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                tmp.write(uploaded_file.read())
                pdf_path = tmp.name

            try:
                tablas = camelot.read_pdf(pdf_path, pages="all")

                if len(tablas) == 0:
                    st.warning("No tables found in the document.")
                else:
                    st.success(f"{len(tablas)} tables detected")

                    # ================= Excel =================
                    if formato == "Excel":
                        output_path = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx").name

                        with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                            for i, tabla in enumerate(tablas):
                                tabla.df.to_excel(writer, sheet_name=f"Table_{i+1}", index=False)

                        with open(output_path, "rb") as f:
                            st.download_button(
                                "Download Excel",
                                f,
                                file_name="tables.xlsx"
                            )

                    # ================= CSV =================
                    else:
                        if len(tablas) == 1:
                            csv = tablas[0].df.to_csv(index=False).encode('utf-8')
                            st.download_button("Download CSV", csv, file_name="table.csv")
                        else:
                            st.warning("Multiple tables detected → exporting as ZIP")

                            import zipfile
                            zip_path = tempfile.NamedTemporaryFile(delete=False, suffix=".zip").name

                            with zipfile.ZipFile(zip_path, 'w') as zipf:
                                for i, tabla in enumerate(tablas):
                                    csv_name = f"table_{i+1}.csv"
                                    csv_data = tabla.df.to_csv(index=False)
                                    zipf.writestr(csv_name, csv_data)

                            with open(zip_path, "rb") as f:
                                st.download_button(
                                    "Download ZIP",
                                    f,
                                    file_name="tables.zip"
                                )

            except Exception as e:
                st.error(f"Error: {str(e)}")
