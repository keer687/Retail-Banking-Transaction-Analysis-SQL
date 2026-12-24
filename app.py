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
        presentation = Presentation(file)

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