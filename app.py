from pathlib import Path
import streamlit as st

Path("input").mkdir(exist_ok=True)
Path("images").mkdir(exist_ok=True)
from parser import parse_docx
from ppt_builder import create_ppt

st.title("Word to PowerPoint Generator")

st.info(
    "Please follow the DOCX format below "
    "for correct PowerPoint conversion."
)

with st.expander("View DOCX Input Format", expanded=True):

    st.code(
        """Slide 1P
title
content
image

Slide 2
title
content
image""",
        language="text"
    )

    st.write(
        "Use Slide 1, Slide 2, etc. "
        "to separate PowerPoint slides."
    )

    st.write(
        "Place the title immediately after "
        "the slide number, followed by content."
    )
uploaded_file = st.file_uploader(
    "Upload DOCX File",
    type=["docx"]
)

if uploaded_file:

    with open(
        "input/uploaded.docx",
        "wb"
    ) as f:

        f.write(
            uploaded_file.getbuffer()
        )

    st.success(
        "File Uploaded Successfully"
    )

    slides_data = parse_docx(
        "input/uploaded.docx"
    )

    create_ppt(
        slides_data,
        "output.pptx"
    )

    st.success(
        "PPT Generated Successfully"
    )

    with open(
        "output.pptx",
        "rb"
    ) as ppt_file:

        st.download_button(
            label="Download PPT",
            data=ppt_file,
            file_name="output.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
