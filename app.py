import io

import streamlit as st
from docx import Document
from docx.table import Table
from pypdf import PdfReader


def read_docx(data):
    """Return paragraphs and table rows in the order they appear."""
    lines = []
    for block in Document(io.BytesIO(data)).iter_inner_content():
        if isinstance(block, Table):
            for row in block.rows:
                lines.append(" | ".join(cell.text.strip() for cell in row.cells))
        else:
            lines.append(block.text.strip())
    return "\n".join(line for line in lines if line)


def read_pdf(data):
    pages = PdfReader(io.BytesIO(data)).pages
    return "\n".join(page.extract_text() or "" for page in pages).strip()


st.set_page_config(page_title="Proposal Generator", layout="centered")
st.title("Turn an RFP into a proposal outline")
st.caption("Step 1: Upload  →  Step 2: Review  →  Step 3: Download")

rfp = st.file_uploader("Upload your RFP (Word or PDF)", type=["docx", "pdf"])
st.text_input("Proposal title")
st.text_input("Client name")
st.text_input("Vendor name")
st.text_input("RFP reference")

if st.button("Generate outline", type="primary", use_container_width=True):
    if rfp is None:
        st.warning("Please upload an RFP first.")
    else:
        try:
            reader = read_docx if rfp.name.lower().endswith(".docx") else read_pdf
            text = reader(rfp.getvalue())
        except Exception as error:
            st.error(f"Could not read this file: {error}")
        else:
            if not text:
                st.error("No text found. Scanned PDFs are not supported.")
            else:
                st.success(f"Read {len(text.split())} words from {rfp.name}")
                st.text_area("Extracted text", text, height=400)
