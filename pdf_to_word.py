import streamlit as st
from PyPDF2 import PdfReader
from docx import Document
import io
import os  # For handling file names

st.title("Convert PDF to Word")
st.write("Upload a PDF file:")

uploaded_file = st.file_uploader("Choose a PDF", type=["pdf"])

if uploaded_file is not None:
    # Load PDF
    pdf = PdfReader(uploaded_file)
    st.write(f"Number of pages in PDF: {len(pdf.pages)}")

    # Create Word document
    doc = Document()
    for page in pdf.pages:
        text = page.extract_text()
        if text:
            doc.add_paragraph(text)
            doc.add_page_break()

    # Save Word file to memory
    word_file = io.BytesIO()
    doc.save(word_file)
    word_file.seek(0)

    # Extract original PDF name and replace extension
    pdf_name = os.path.splitext(uploaded_file.name)[0]
    word_filename = f"{pdf_name}.docx"

    # Download button with same name as original PDF
    st.download_button(
        label="Download Word document",
        data=word_file,
        file_name=word_filename,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
else:
    st.write("Waiting for a PDF file to be uploaded...")
