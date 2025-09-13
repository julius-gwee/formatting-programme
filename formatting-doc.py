import streamlit as st
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
import re

st.title("Dialogue Formatter App")

# Upload input document
uploaded_file = st.file_uploader("Upload a .docx file", type=["docx"])

# Settings
start_speaker = st.selectbox("Who speaks first?", ["M", "R"])
input_format = st.selectbox("Input format", ["Vibe", "MSTeams"])  # NEW
font_name = st.text_input("Font family", value="Calibri (Body)")
font_size = st.number_input("Font size (pt)", min_value=8, max_value=48, value=11)

# ---------- Helpers ----------
HEADER_RE = re.compile(r"^(.+?)\s{2,}\d{1,2}:\d{2}(?:\s*(?:AM|PM))?$")

def is_boilerplate(line: str) -> bool:
    """Lines to ignore in MSTeams transcript."""
    if line is None:
        return True
    l = line.strip()
    if not l:
        return True
    if l.lower() == "transcript":
        return True
    # e.g. "September 11, 2025, 3:58AM"
    if re.match(r"^[A-Za-z]+\s+\d{1,2},\s+\d{4},\s*\d{1,2}:\d{2}\s*(AM|PM)?$", l):
        return True
    if l.endswith("started transcription") or l.endswith("stopped transcription"):
        return True
    return False

def write_rows_to_table(rows, output_doc, font_name, font_size):
    """rows: list[(label, text)] -> write a 2-col table."""
    table = output_doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    table.autofit = False                 # ensure Word respects fixed widths
    table.columns[0].width = Cm(0.92)     # (optional) hint for the whole column

    for label, text in rows:
        cells = table.add_row().cells

        # LEFT column: width + centering (horizontal + vertical)
        left_cell = cells[0]                               # <-- fixed name
        left_cell.width = Cm(0.92)                         # enforce per-row
        left_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        left_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        # RIGHT column: width + centering (horizontal + vertical)
        right_cell = cells[1]                               # <-- fixed name
        right_cell.width = Cm(14.5)

        # left cell (speaker label)
        run = left_cell.paragraphs[0].add_run(label)
        run.font.name = font_name
        run.font.size = Pt(font_size)
        if label == "M":
            run.bold = True

        # RIGHT cell (utterance)
        right_cell = cells[1]
        run = right_cell.paragraphs[0].add_run(text)
        run.font.name = font_name
        run.font.size = Pt(font_size)
        if label == "M":
            run.bold = True


def parse_vibe(input_doc: Document, start_label: str):
    """Your original alternating behavior with timestamp arrow removal (Vibe)."""
    rows = []
    speaker_flag = (start_label == "M")
    for para in input_doc.paragraphs:
        text = (para.text or "").strip()
        if not text:
            continue
        # Remove "00:00 --> 00:11"
        text = re.sub(r"\d{2}:\d{2}\s*-->\s*\d{2}:\d{2}", "", text).strip()
        if not text:
            continue
        label = "M" if speaker_flag else "R"
        rows.append((label, text))
        speaker_flag = not speaker_flag
    return rows

def parse_msteams(input_doc: Document, start_label: str):
    """
    MS Teams transcript paragraphs look like:
      'Speaker   0:07\\n<content line 1>\\n<content line 2>...'
    We detect the header on the first line, then aggregate the remaining lines
    as that speaker's utterance until the next header paragraph.
    First distinct speaker -> start_label; second -> the other label.
    """
    rows = []
    speaker_map = {}  # actual name -> "M"/"R"
    other_label = "R" if start_label == "M" else "M"

    curr_name = None
    curr_text_parts = []

    def flush():
        nonlocal curr_name, curr_text_parts
        if curr_name is None:
            return
        text = " ".join(s for s in (p.strip() for p in curr_text_parts) if s)
        if text:
            if curr_name not in speaker_map:
                # assign first distinct to start_label, second to other_label
                speaker_map[curr_name] = start_label if start_label not in speaker_map.values() else other_label
            rows.append((speaker_map[curr_name], text))
        curr_name = None
        curr_text_parts = []

    for para in input_doc.paragraphs:
        raw = (para.text or "").strip()
        if not raw:
            continue
        if is_boilerplate(raw):
            continue

        # Split paragraph into non-empty lines
        lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
        if not lines:
            continue

        # First line might be the header: "<Speaker>   mm:ss"
        header = lines[0]
        m = HEADER_RE.match(header)
        if m:
            # New turn starts; flush the previous one
            flush()
            curr_name = m.group(1).strip()
            if len(lines) > 1:
                curr_text_parts.extend(lines[1:])
        else:
            # Continuation lines (defensive: only if a current speaker exists)
            if curr_name is not None:
                curr_text_parts.extend(lines)

    # Flush last turn
    flush()
    return rows

# ---------- App action ----------
if uploaded_file:
    if st.button("Process Document"):
        input_doc = Document(uploaded_file)
        output_doc = Document()

        if input_format == "Vibe":
            rows = parse_vibe(input_doc, start_speaker)
        else:  # MSTeams
            rows = parse_msteams(input_doc, start_speaker)

        write_rows_to_table(rows, output_doc, font_name, font_size)

        # Save output
        output_path = "formatted_output.docx"
        output_doc.save(output_path)

        with open(output_path, "rb") as f:
            st.download_button("Download formatted document", f, file_name="formatted_output.docx")
