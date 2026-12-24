import shutil
import subprocess
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st
from pptx import Presentation

file = st.file_uploader(
    "Upload your file",
    type=["csv", "xlsx", "pptx", "pbix", "pbit"],
)

if file:
    filename = file.name.lower()

    if filename.endswith(".csv"):
        df = pd.read_csv(file)
        st.dataframe(df)

    elif filename.endswith(".xlsx"):
        df = pd.read_excel(file)
        st.dataframe(df)

    elif filename.endswith(".pptx"):
        office = shutil.which("libreoffice") or shutil.which("soffice")

        if not office:
            st.error("Slide preview is unavailable because the presentation renderer is missing.")
        else:
            with tempfile.TemporaryDirectory() as temp_dir:
                pptx_path = Path(temp_dir) / Path(file.name).name
                pdf_path = pptx_path.with_suffix(".pdf")
                pptx_path.write_bytes(file.getvalue())

                try:
                    subprocess.run(
                        [office, "--headless", "--convert-to", "pdf", "--outdir", temp_dir, str(pptx_path)],
                        check=True,
                        capture_output=True,
                        text=True,
                        timeout=180,
                    )
                    if not pdf_path.exists():
                        raise FileNotFoundError("The PDF preview was not created.")
                    st.pdf(pdf_path.read_bytes(), height=800, alt=f"Slide preview of {file.name}")
                except Exception as exc:
                    st.error(f"Could not render the slides: {exc}")
                    presentation = Presentation(file)
                    with st.expander("Show slide text instead"):
                        for slide_num, slide in enumerate(presentation.slides, start=1):
                            st.subheader(f"Slide {slide_num}")
                            for shape in slide.shapes:
                                if shape.has_text_frame and shape.text.strip():
                                    st.write(shape.text)

    elif filename.endswith((".pbix", ".pbit")):
        st.success(f"Uploaded Power BI file: {file.name}")
        st.download_button(
            "Download Power BI file",
            data=file.getvalue(),
            file_name=file.name,
            mime="application/octet-stream",
        )
