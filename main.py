import pdfplumber
import re
from openpyxl import Workbook

# Create Workbook
wb = Workbook()
ws = wb.active
ws.title = "Student Marks"

# Header
ws.append([
    "Register No",
    "Student Name",
    "Semester",
    "Subject Code",
    "Subject Name",
    "Credit",
    "Grade",
    "Grade Point",
    "Exam Month",
    "Exam Year"
])

# Subject Pattern
subject_pattern = re.compile(
    r'^(\d{2})\s+'                  # Semester
    r'([A-Z0-9*]+)\s+'              # Subject Code
    r'(.+?)\s+'                     # Subject Name
    r'(\d+(?:\.\d+)?)\s+'           # Credit
    r'(O|A\+|A|B\+|B|C|U|RA)\s+'    # Grade
    r'(\d+)\s+'                     # Grade Point
    r'([A-Z]{3})\s+'                # Exam Month
    r'(\d{4})$'                     # Exam Year
)

with pdfplumber.open("consolidate_marksheet IT.pdf") as pdf:

    for page_no, page in enumerate(pdf.pages, start=1):

        text = page.extract_text()

        if not text:
            print(f"Skipping Page {page_no} (No text)")
            continue

        lines = [line.strip() for line in text.split("\n") if line.strip()]

        reg_no = ""
        student_name = ""

        # ---------------------------
        # Register Number
        # ---------------------------
        for line in lines:
            if re.fullmatch(r"IGC\d{8}", line):
                reg_no = line
                break

        # ---------------------------
        # Student Name
        # ---------------------------
        if reg_no:

            for i, line in enumerate(lines):

                if line == reg_no and i + 1 < len(lines):

                    name_line = lines[i + 1]

                    match = re.match(
                        r"(.+?)\s+\d{12}\s+\d{4}-FT",
                        name_line
                    )

                    if match:
                        student_name = match.group(1).strip()

                    break

        # Skip if student details not found
        if reg_no == "" or student_name == "":
            print(f"Skipping Page {page_no} (Student details not found)")
            continue

        # ---------------------------
        # Subjects
        # ---------------------------
        subject_count = 0

        for line in lines:

            match = subject_pattern.match(line)

            if match:

                semester = match.group(1)
                subject_code = match.group(2)
                subject_name = match.group(3)
                credit = match.group(4)
                grade = match.group(5)
                grade_point = match.group(6)
                exam_month = match.group(7)
                exam_year = match.group(8)

                ws.append([
                    reg_no,
                    student_name,
                    semester,
                    subject_code,
                    subject_name,
                    credit,
                    grade,
                    grade_point,
                    exam_month,
                    exam_year
                ])

                subject_count += 1

        print(f"Page {page_no} : {reg_no} - {student_name} --> {subject_count} subjects")

# Auto Width
for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter

    for cell in column:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass

    ws.column_dimensions[column_letter].width = max_length + 2

# Save
wb.save("output.xlsx")

print("\n✅ output.xlsx generated successfully!")