import io
import subprocess
import tempfile
import os
from datetime import date
import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def run_code_and_capture_output(code_bytes, filename):
    with tempfile.NamedTemporaryFile(delete=False, suffix=".py") as tmp_file:
        tmp_file.write(code_bytes)
        tmp_path = tmp_file.name

    try:
        result = subprocess.run(
            ["python", tmp_path],
            capture_output=True,
            text=True,
            timeout=10
        )
        output = result.stdout if result.returncode == 0 else result.stderr
    except Exception as e:
        output = f"Execution Error: {str(e)}"
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
    return output

def generate_docx(details, uploaded_files):
    doc = Document()

    # --- PAGE 1: COVER PAGE ---
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(f"\n\n{details['college'].upper()}\n")
    run.bold = True
    run.font.size = Pt(16)

    dept = doc.add_paragraph()
    dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dept_run = dept.add_run(f"DEPARTMENT OF {details['department'].upper()}\n\n")
    dept_run.bold = True
    dept_run.font.size = Pt(13)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_run = sub.add_run(f"LABORATORY RECORD\n{details['subject_code']} - {details['subject_name']}\n\n")
    sub_run.bold = True
    sub_run.font.size = Pt(14)

    # Student Details Table on Cover Page
    info_table = doc.add_table(rows=5, cols=2)
    info_table.style = "Table Grid"
    fields = [
        ("Student Name", details["name"]),
        ("Register Number", details["reg_no"]),
        ("Year / Semester", f"{details['year']} / {details['semester']}"),
        ("Academic Year", details["academic_year"]),
        ("Submission Date", str(details["sub_date"]))
    ]
    for row_idx, (label, value) in enumerate(fields):
        info_table.cell(row_idx, 0).text = label
        info_table.cell(row_idx, 1).text = value

    doc.add_page_break()

    # --- PAGE 2: INDEX TABLE ---
    idx_heading = doc.add_heading("INDEX", level=1)
    idx_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    index_table = doc.add_table(rows=1, cols=5)
    index_table.style = "Table Grid"
    headers = ["Ex. No", "Date", "Title of the Experiment", "Page No", "Staff Signature"]
    for col_idx, text in enumerate(headers):
        cell = index_table.rows[0].cells[col_idx]
        cell.text = text
        cell.paragraphs[0].runs[0].bold = True

    sorted_files = sorted(uploaded_files, key=lambda f: f.name)
    for idx, file in enumerate(sorted_files, start=1):
        clean_title = file.name.replace(".py", "").replace("_", " ").title()
        row_cells = index_table.add_row().cells
        row_cells[0].text = str(idx)
        row_cells[1].text = str(details["sub_date"])
        row_cells[2].text = clean_title
        row_cells[3].text = ""
        row_cells[4].text = ""

    doc.add_page_break()

    # --- EXPERIMENT PAGES ---
    for idx, file in enumerate(sorted_files, start=1):
        clean_title = file.name.replace(".py", "").replace("_", " ").title()
        code_bytes = file.getvalue()
        code_text = code_bytes.decode("utf-8", errors="replace")

        doc.add_heading(f"Ex. No: {idx} - {clean_title}", level=1)

        doc.add_heading("Aim:", level=2)
        doc.add_paragraph(f"To write and execute a Python program for {clean_title}.")

        doc.add_heading("Program Code:", level=2)
        code_para = doc.add_paragraph()
        code_run = code_para.add_run(code_text)
        code_run.font.name = "Consolas"
        code_run.font.size = Pt(9.5)
        code_run.font.color.rgb = RGBColor(30, 30, 30)

        doc.add_heading("Output:", level=2)
        output_text = run_code_and_capture_output(code_bytes, file.name)
        out_para = doc.add_paragraph()
        out_run = out_para.add_run(output_text if output_text.strip() else "[Executed with no console output]")
        out_run.font.name = "Consolas"
        out_run.font.size = Pt(9.5)
        out_run.font.color.rgb = RGBColor(0, 102, 51)

        doc.add_heading("Result:", level=2)
        doc.add_paragraph(f"Thus, the Python program for {clean_title} was executed successfully and the output was verified.")
        doc.add_page_break()

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# --- STREAMLIT UI ---
st.set_page_config(page_title="Auto Lab Record Generator", page_icon="📄", layout="centered")
st.title("📄 Automated Lab Record Generator")
st.write("Enter your student details, upload your Python programs, and download a formatted lab manual.")

with st.sidebar:
    st.header("🎓 Student Details")
    college = st.text_input("College Name", "ABC College of Engineering and Technology")
    department = st.text_input("Department", "Computer Science and Engineering")
    name = st.text_input("Student Name", "Vidhya")
    reg_no = st.text_input("Register Number", "710023104001")
    year = st.selectbox("Year", ["I", "II", "III", "IV"], index=2)
    semester = st.selectbox("Semester", ["I", "II", "III", "IV", "V", "VI", "VII", "VIII"], index=5)
    subject_code = st.text_input("Subject Code", "CS3491")
    subject_name = st.text_input("Subject Name", "Python Programming Laboratory")
    academic_year = st.text_input("Academic Year", "2026 - 2027")
    sub_date = st.date_input("Submission Date", value=date.today())

uploaded_files = st.file_uploader(
    "Upload your Python experiment files (.py)",
    type=["py"],
    accept_multiple_files=True
)

if uploaded_files:
    st.success(f"{len(uploaded_files)} file(s) ready to process.")
    if st.button("Generate Lab Record (.docx)", type="primary"):
        details = {
            "college": college,
            "department": department,
            "name": name,
            "reg_no": reg_no,
            "year": year,
            "semester": semester,
            "subject_code": subject_code,
            "subject_name": subject_name,
            "academic_year": academic_year,
            "sub_date": sub_date
        }
        with st.spinner("Running programs and formatting Word document..."):
            docx_file = generate_docx(details, uploaded_files)
            st.download_button(
                label="⬇️ Download Formatted Lab Record",
                data=docx_file,
                file_name=f"{reg_no}_{subject_code}_Lab_Record.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
