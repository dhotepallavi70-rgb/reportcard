
import streamlit as st
from openpyxl import load_workbook, Workbook
from fpdf import FPDF
from io import BytesIO
import csv
import zipfile
import re
from datetime import datetime

st.set_page_config(page_title="DMA AI Student Performance Analyzer", layout="wide")

st.markdown("""
<style>
.main-title {font-size: 34px; font-weight: 800; color: #1f4e79; text-align: center;}
.sub-title {font-size: 17px; text-align: center; color: #555;}
.card {padding: 18px; border-radius: 15px; background: #f8fbff; border: 1px solid #dce9f7; margin-bottom: 14px;}
.metric-box {padding: 16px; border-radius: 14px; background: #ffffff; border: 1px solid #ddd; text-align:center;}
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">DMA AI Student Performance Analyzer</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">Upload marks file and generate AI remarks, parent messages, action plans, and personalized PDF report cards.</div>', unsafe_allow_html=True)
st.write("")

school_name = st.text_input("School/Academy Name for Report Card", value="Dhotemaths Academy")
exam_name = st.text_input("Exam Name", value="Term Exam")
teacher_name = st.text_input("Teacher Name / Created By", value="Mrs. Pallavi Dhote")

st.info("Required columns: Student Name/Name and subject marks columns like Maths, Science, English. Attendance is optional.")

def normalize_col(c):
    return str(c).strip()

def read_uploaded_file(uploaded_file):
    name = uploaded_file.name.lower()
    rows = []
    if name.endswith(".csv"):
        content = uploaded_file.getvalue().decode("utf-8-sig")
        reader = csv.DictReader(content.splitlines())
        for row in reader:
            rows.append({normalize_col(k): v for k, v in row.items()})
    elif name.endswith(".xlsx"):
        wb = load_workbook(uploaded_file, data_only=True)
        ws = wb.active
        data = list(ws.values)
        if not data:
            return []
        headers = [normalize_col(h) for h in data[0]]
        for line in data[1:]:
            row = {}
            for i, h in enumerate(headers):
                row[h] = "" if i >= len(line) or line[i] is None else line[i]
            rows.append(row)
    else:
        st.error("Please upload CSV or Excel (.xlsx) file only.")
    return rows

def find_name_column(headers):
    possible = ["student name", "name", "student", "full name"]
    for h in headers:
        if str(h).strip().lower() in possible:
            return h
    return None

def is_number(x):
    try:
        float(str(x).replace("%", "").strip())
        return True
    except:
        return False

def get_numeric(x):
    try:
        return float(str(x).replace("%", "").strip())
    except:
        return 0.0

def find_subject_columns(headers, name_col):
    ignore = {str(name_col).lower(), "roll no", "roll", "class", "standard", "division", "attendance", "remark", "remarks"}
    subjects = []
    for h in headers:
        if str(h).strip().lower() not in ignore:
            subjects.append(h)
    return subjects

def grade_from_percentage(p):
    if p >= 90: return "A+"
    if p >= 80: return "A"
    if p >= 70: return "B+"
    if p >= 60: return "B"
    if p >= 50: return "C"
    if p >= 40: return "D"
    return "Needs Improvement"

def performance_level(p):
    if p >= 85: return "Excellent"
    if p >= 70: return "Very Good"
    if p >= 55: return "Good"
    if p >= 40: return "Average"
    return "Needs Support"

def generate_remark(name, percentage, grade, strongest, weakest):
    level = performance_level(percentage)
    if percentage >= 85:
        return f"{name} has shown excellent academic performance with strong understanding of concepts. The student performs especially well in {strongest}. Continued practice and consistency will help maintain this outstanding progress."
    elif percentage >= 70:
        return f"{name} has shown very good progress and a positive learning attitude. Performance in {strongest} is appreciable. More focused revision in {weakest} will help improve overall academic achievement."
    elif percentage >= 55:
        return f"{name} is making steady progress and shows willingness to learn. The student should continue regular practice, especially in {weakest}, to build confidence and improve marks."
    elif percentage >= 40:
        return f"{name} needs more regular revision and guided practice. Basic concepts should be strengthened, especially in {weakest}. With consistent support, the student can improve."
    else:
        return f"{name} requires special academic attention and regular practice. The student needs support in core concepts, especially in {weakest}. Parent and teacher guidance will be very helpful."

def generate_parent_message(name, percentage, weakest):
    if percentage >= 80:
        return f"Dear Parent, {name} is performing very well. Please encourage regular revision and maintain the same study routine."
    elif percentage >= 60:
        return f"Dear Parent, {name} is progressing well but needs extra practice in {weakest}. Kindly support daily revision at home."
    else:
        return f"Dear Parent, {name} needs regular study support, especially in {weakest}. Please monitor homework, revision, and attendance."

def generate_action_plan(name, percentage, weakest):
    if percentage >= 80:
        return f"Maintain daily revision, solve advanced questions, and continue regular test practice."
    elif percentage >= 60:
        return f"Revise {weakest} for 20 minutes daily, solve practice worksheets, and clear doubts regularly."
    else:
        return f"Focus on basic concepts of {weakest}, attend revision sessions, complete homework daily, and take weekly practice tests."

def analyze_rows(rows):
    if not rows:
        return [], [], None, []
    headers = list(rows[0].keys())
    name_col = find_name_column(headers)
    if not name_col:
        return [], headers, None, []
    subject_cols = find_subject_columns(headers, name_col)
    results = []
    for row in rows:
        name = str(row.get(name_col, "")).strip()
        if not name:
            continue
        marks = {}
        for sub in subject_cols:
            val = row.get(sub, "")
            if is_number(val):
                marks[sub] = get_numeric(val)
        if not marks:
            continue
        total = sum(marks.values())
        max_total = len(marks) * 100
        percentage = round((total / max_total) * 100, 2) if max_total else 0
        grade = grade_from_percentage(percentage)
        strongest = max(marks, key=marks.get)
        weakest = min(marks, key=marks.get)
        attendance = row.get("Attendance", row.get("attendance", "Not Provided"))
        results.append({
            "Student Name": name,
            "Marks": marks,
            "Total": total,
            "Max Total": max_total,
            "Percentage": percentage,
            "Grade": grade,
            "Attendance": attendance,
            "Strongest Subject": strongest,
            "Weakest Subject": weakest,
            "Remark": generate_remark(name, percentage, grade, strongest, weakest),
            "Parent Message": generate_parent_message(name, percentage, weakest),
            "Action Plan": generate_action_plan(name, percentage, weakest)
        })
    return results, headers, name_col, subject_cols

class ReportPDF(FPDF):
    def header(self):
        pass

def clean_text(text):
    # FPDF built-in fonts support latin-1; replace unsupported chars safely.
    text = str(text)
    replacements = {
        "₹": "Rs.", "–": "-", "—": "-", "“": '"', "”": '"', "’": "'", "•": "-"
    }
    for a,b in replacements.items():
        text = text.replace(a,b)
    return text.encode("latin-1", "replace").decode("latin-1")

def create_student_pdf(student, school_name, exam_name, teacher_name):
    pdf = ReportPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    pdf.set_fill_color(31, 78, 121)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Arial", "B", 18)
    pdf.cell(0, 14, clean_text(school_name), ln=True, align="C", fill=True)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Arial", "B", 14)
    pdf.cell(0, 10, clean_text("Personalized Student Report Card"), ln=True, align="C")
    pdf.set_font("Arial", "", 11)
    pdf.cell(0, 8, clean_text(f"{exam_name} | Generated on {datetime.now().strftime('%d-%m-%Y')}"), ln=True, align="C")
    pdf.ln(5)

    pdf.set_font("Arial", "B", 12)
    pdf.cell(45, 8, "Student Name:", border=1)
    pdf.set_font("Arial", "", 12)
    pdf.cell(0, 8, clean_text(student["Student Name"]), border=1, ln=True)

    pdf.set_font("Arial", "B", 12)
    pdf.cell(45, 8, "Percentage:", border=1)
    pdf.set_font("Arial", "", 12)
    pdf.cell(45, 8, f"{student['Percentage']}%", border=1)
    pdf.set_font("Arial", "B", 12)
    pdf.cell(35, 8, "Grade:", border=1)
    pdf.set_font("Arial", "", 12)
    pdf.cell(0, 8, clean_text(student["Grade"]), border=1, ln=True)

    pdf.set_font("Arial", "B", 12)
    pdf.cell(45, 8, "Attendance:", border=1)
    pdf.set_font("Arial", "", 12)
    pdf.cell(0, 8, clean_text(student["Attendance"]), border=1, ln=True)
    pdf.ln(6)

    pdf.set_font("Arial", "B", 13)
    pdf.cell(0, 9, "Subject-wise Marks", ln=True)
    pdf.set_font("Arial", "B", 11)
    pdf.cell(90, 8, "Subject", border=1, align="C")
    pdf.cell(50, 8, "Marks", border=1, align="C")
    pdf.cell(50, 8, "Out Of", border=1, align="C", ln=True)
    pdf.set_font("Arial", "", 11)
    for sub, mark in student["Marks"].items():
        pdf.cell(90, 8, clean_text(sub), border=1)
        pdf.cell(50, 8, str(mark), border=1, align="C")
        pdf.cell(50, 8, "100", border=1, align="C", ln=True)

    pdf.ln(6)
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 8, "AI Generated Remark", ln=True)
    pdf.set_font("Arial", "", 11)
    pdf.multi_cell(0, 7, clean_text(student["Remark"]), border=1)

    pdf.ln(4)
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 8, "Improvement Action Plan", ln=True)
    pdf.set_font("Arial", "", 11)
    pdf.multi_cell(0, 7, clean_text(student["Action Plan"]), border=1)

    pdf.ln(4)
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 8, "Parent Message", ln=True)
    pdf.set_font("Arial", "", 11)
    pdf.multi_cell(0, 7, clean_text(student["Parent Message"]), border=1)

    pdf.ln(12)
    pdf.set_font("Arial", "", 11)
    pdf.cell(90, 8, clean_text(f"Created By: {teacher_name}"), ln=False)
    pdf.cell(0, 8, "Principal / Teacher Signature: __________________", ln=True)

    out = pdf.output(dest="S")
    if isinstance(out, str):
        return out.encode("latin-1")
    return bytes(out)

def create_combined_pdf(results, school_name, exam_name, teacher_name):
    pdf = ReportPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    for student in results:
        pdf.add_page()
        pdf.set_fill_color(31, 78, 121)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Arial", "B", 18)
        pdf.cell(0, 14, clean_text(school_name), ln=True, align="C", fill=True)

        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Arial", "B", 14)
        pdf.cell(0, 10, clean_text("Personalized Student Report Card"), ln=True, align="C")
        pdf.set_font("Arial", "", 11)
        pdf.cell(0, 8, clean_text(f"{exam_name} | Generated on {datetime.now().strftime('%d-%m-%Y')}"), ln=True, align="C")
        pdf.ln(5)

        pdf.set_font("Arial", "B", 12)
        pdf.cell(45, 8, "Student Name:", border=1)
        pdf.set_font("Arial", "", 12)
        pdf.cell(0, 8, clean_text(student["Student Name"]), border=1, ln=True)
        pdf.set_font("Arial", "B", 12)
        pdf.cell(45, 8, "Percentage:", border=1)
        pdf.set_font("Arial", "", 12)
        pdf.cell(45, 8, f"{student['Percentage']}%", border=1)
        pdf.set_font("Arial", "B", 12)
        pdf.cell(35, 8, "Grade:", border=1)
        pdf.set_font("Arial", "", 12)
        pdf.cell(0, 8, clean_text(student["Grade"]), border=1, ln=True)
        pdf.ln(5)

        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, "Subject-wise Marks", ln=True)
        pdf.set_font("Arial", "B", 11)
        pdf.cell(90, 8, "Subject", border=1, align="C")
        pdf.cell(50, 8, "Marks", border=1, align="C")
        pdf.cell(50, 8, "Out Of", border=1, align="C", ln=True)
        pdf.set_font("Arial", "", 11)
        for sub, mark in student["Marks"].items():
            pdf.cell(90, 8, clean_text(sub), border=1)
            pdf.cell(50, 8, str(mark), border=1, align="C")
            pdf.cell(50, 8, "100", border=1, align="C", ln=True)
        pdf.ln(5)
        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, "AI Remark", ln=True)
        pdf.set_font("Arial", "", 11)
        pdf.multi_cell(0, 7, clean_text(student["Remark"]), border=1)
        pdf.ln(4)
        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, "Action Plan", ln=True)
        pdf.set_font("Arial", "", 11)
        pdf.multi_cell(0, 7, clean_text(student["Action Plan"]), border=1)
        pdf.ln(4)
        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, "Parent Message", ln=True)
        pdf.set_font("Arial", "", 11)
        pdf.multi_cell(0, 7, clean_text(student["Parent Message"]), border=1)
        pdf.ln(10)
        pdf.cell(90, 8, clean_text(f"Created By: {teacher_name}"), ln=False)
        pdf.cell(0, 8, "Signature: __________________", ln=True)
    out = pdf.output(dest="S")
    if isinstance(out, str):
        return out.encode("latin-1")
    return bytes(out)

def create_excel_report(results):
    wb = Workbook()
    ws = wb.active
    ws.title = "AI Analysis"
    headers = ["Student Name", "Total", "Max Total", "Percentage", "Grade", "Attendance", "Strongest Subject", "Weakest Subject", "Remark", "Parent Message", "Action Plan"]
    ws.append(headers)
    for s in results:
        ws.append([s.get(h, "") for h in headers])
    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()

def create_zip_individual_pdfs(results, school_name, exam_name, teacher_name):
    bio = BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for student in results:
            safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", student["Student Name"]).strip("_")
            z.writestr(f"{safe_name}_Report_Card.pdf", create_student_pdf(student, school_name, exam_name, teacher_name))
    bio.seek(0)
    return bio.getvalue()

uploaded = st.file_uploader("Upload Student Marks File", type=["csv", "xlsx"])

with st.expander("Download sample Excel format"):
    sample_wb = Workbook()
    sample_ws = sample_wb.active
    sample_ws.append(["Student Name", "Maths", "Science", "English", "Attendance"])
    sample_ws.append(["Rahul Sharma", 85, 78, 90, "95%"])
    sample_ws.append(["Priya Patil", 62, 70, 68, "88%"])
    sample_ws.append(["Amit Deshmukh", 35, 42, 39, "80%"])
    sample_io = BytesIO()
    sample_wb.save(sample_io)
    sample_io.seek(0)
    st.download_button("Download Sample Excel", sample_io.getvalue(), "sample_student_marks.xlsx")

if uploaded:
    rows = read_uploaded_file(uploaded)
    results, headers, name_col, subject_cols = analyze_rows(rows)

    if not name_col:
        st.error("Name column not found. Please use column name: Student Name or Name")
    elif not results:
        st.error("No valid subject marks found. Please keep subject marks as numbers out of 100.")
    else:
        st.success(f"Analysis completed for {len(results)} students.")

        avg = round(sum(s["Percentage"] for s in results) / len(results), 2)
        topper = max(results, key=lambda x: x["Percentage"])
        weakest = min(results, key=lambda x: x["Percentage"])

        c1, c2, c3 = st.columns(3)
        c1.metric("Class Average", f"{avg}%")
        c2.metric("Topper", f"{topper['Student Name']} ({topper['Percentage']}%)")
        c3.metric("Needs Support", f"{weakest['Student Name']} ({weakest['Percentage']}%)")

        st.subheader("Student Analysis")
        for s in results:
            with st.expander(f"{s['Student Name']} - {s['Percentage']}% - Grade {s['Grade']}"):
                st.write("**Strongest Subject:**", s["Strongest Subject"])
                st.write("**Weakest Subject:**", s["Weakest Subject"])
                st.write("**Remark:**", s["Remark"])
                st.write("**Parent Message:**", s["Parent Message"])
                st.write("**Action Plan:**", s["Action Plan"])
                st.download_button(
                    f"Download {s['Student Name']} Report Card PDF",
                    data=create_student_pdf(s, school_name, exam_name, teacher_name),
                    file_name=f"{s['Student Name'].replace(' ', '_')}_Report_Card.pdf",
                    mime="application/pdf"
                )

        st.subheader("Downloads")
        col1, col2, col3 = st.columns(3)

        with col1:
            st.download_button(
                "Download Combined PDF Report Cards",
                data=create_combined_pdf(results, school_name, exam_name, teacher_name),
                file_name="All_Student_Report_Cards.pdf",
                mime="application/pdf"
            )

        with col2:
            st.download_button(
                "Download Individual PDFs ZIP",
                data=create_zip_individual_pdfs(results, school_name, exam_name, teacher_name),
                file_name="Individual_Report_Cards.zip",
                mime="application/zip"
            )

        with col3:
            st.download_button(
                "Download Excel Analysis",
                data=create_excel_report(results),
                file_name="AI_Student_Analysis.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
