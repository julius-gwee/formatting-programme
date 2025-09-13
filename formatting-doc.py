import streamlit as st
from docx import Document
from docx.shared import Pt
import re

st.title("Dialogue Formatter App")

# Upload input document
uploaded_file = st.file_uploader("Upload a .docx file", type=["docx"])

# Settings
start_speaker = st.selectbox("Who speaks first?", ["M", "R"])
font_name = st.text_input("Font family", value="Arial")
font_size = st.number_input("Font size (pt)", min_value=8, max_value=48, value=11)

if uploaded_file:
    if st.button("Process Document"):
        input_doc = Document(uploaded_file)
        output_doc = Document()
        
        # Create table
        table = output_doc.add_table(rows=0, cols=2)
        table.style = "Table Grid"
        
        speaker_flag = (start_speaker == "M")

        for para in input_doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue

            # Remove timestamps like 00:00 --> 00:11
            text = re.sub(r"\d{2}:\d{2}\s*-->\s*\d{2}:\d{2}", "", text).strip()
            if not text:
                continue

            row_cells = table.add_row().cells

            if speaker_flag:  # M
                run = row_cells[0].paragraphs[0].add_run("M")
                run.bold = True
                run.font.name = font_name
                run.font.size = Pt(font_size)

                run = row_cells[1].paragraphs[0].add_run(text)
                run.bold = True
                run.font.name = font_name
                run.font.size = Pt(font_size)
            else:  # R
                run = row_cells[0].paragraphs[0].add_run("R")
                run.font.name = font_name
                run.font.size = Pt(font_size)

                run = row_cells[1].paragraphs[0].add_run(text)
                run.font.name = font_name
                run.font.size = Pt(font_size)

            speaker_flag = not speaker_flag

        # Save output
        output_path = "formatted_output.docx"
        output_doc.save(output_path)
        
        with open(output_path, "rb") as f:
            st.download_button("Download formatted document", f, file_name="formatted_output.docx")
