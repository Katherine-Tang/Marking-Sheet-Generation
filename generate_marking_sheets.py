from docx import Document
import pandas as pd
import os
import re
import subprocess
import zipfile

# File paths
TEMPLATE_PATH = "template.docx"
EXCEL_PATH = "marks.xlsx"
DOCX_DIR = "output_docx"
PDF_DIR = "output_pdf"

os.makedirs(DOCX_DIR, exist_ok=True) #if directory does not exist， create it
os.makedirs(PDF_DIR, exist_ok=True)


def clean_filename(text):
    text = str(text)
    return re.sub(r'[\\/*?:"<>|]', "_", text)


def replace_text_in_paragraph(paragraph, replacements):
    full_text = "".join(run.text for run in paragraph.runs)

    changed = False
    for key, value in replacements.items():
        if key in full_text:
            full_text = full_text.replace(key, str(value))
            changed = True

    if changed and paragraph.runs:
        for run in paragraph.runs:
            run.text = ""
        paragraph.runs[0].text = full_text


def replace_text_in_doc(doc, replacements):
    for paragraph in doc.paragraphs:
        replace_text_in_paragraph(paragraph, replacements)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_text_in_paragraph(paragraph, replacements)

# Load marking criteria from Excel
def load_criteria(criteria_df):
    criteria_dict = {}

    for _, row in criteria_df.iterrows():
        key = str(row["criteria_key"]).strip()

        criteria_dict[f"{{{{{key}_criteria}}}}"] = row["Marking_criteria"]
        criteria_dict[f"{{{{{key}_description}}}}"] = row["Descriptions"]
        criteria_dict[f"{{{{{key}_full_mark}}}}"] = row["Full_mark"]

    return criteria_dict

# Convert Word to PDF
def docx_to_pdf(docx_path):
    pdf_name = os.path.basename(docx_path).replace(".docx", ".pdf")
    pdf_path = os.path.join(PDF_DIR, pdf_name)

    script = f'''
    tell application "Microsoft Word"
        open POSIX file "{os.path.abspath(docx_path)}"
        save as active document file name POSIX file "{os.path.abspath(pdf_path)}" file format format PDF
        close active document saving no
    end tell
    '''

    subprocess.run(["osascript", "-e", script], check=True)

    return pdf_path

# Compress all generated PDFs into one ZIP file
def zip_pdfs():
    zip_name = "all_marking_sheets.zip"

    with zipfile.ZipFile(zip_name, "w") as z:
        for file in os.listdir(PDF_DIR):
            if file.endswith(".pdf"):
                z.write(
                    os.path.join(PDF_DIR, file),
                    arcname=file
                )

    print(f"ZIP : {zip_name}")


def main():
    scores_df = pd.read_excel(EXCEL_PATH, sheet_name="Score")
    criteria_df = pd.read_excel(EXCEL_PATH, sheet_name="Criteria")

    scores_df = scores_df.dropna(subset=["Name", "Student_id"])
    criteria_df = criteria_df.dropna(subset=["criteria_key"])

    criteria_replacements = load_criteria(criteria_df)

    # Generate one marking sheet per student
    for _, row in scores_df.iterrows():
        name = row["Name"]
        student_id = row["Student_id"]

        replacements = {
            "{{name}}": name,
            "{{student_id}}": student_id,
        }

        total = 0

        for _, c_row in criteria_df.iterrows():
            key = str(c_row["criteria_key"]).strip()
            score_column = str(c_row["score_column"]).strip()

            score = row[score_column]

            if pd.isna(score):
                score = 0

            total += float(score)

            replacements[f"{{{{{key}}}}}"] = score

        if total.is_integer():
            total = int(total)

        replacements["{{total}}"] = total
        replacements["{{total_score}}"] = total

        replacements.update(criteria_replacements)

        doc = Document(TEMPLATE_PATH)
        replace_text_in_doc(doc, replacements)

        docx_name = f"{clean_filename(name)}_{clean_filename(student_id)}.docx"
        docx_path = os.path.join(DOCX_DIR, docx_name)

        doc.save(docx_path)

        pdf_path = docx_to_pdf(docx_path)

        print(f"Word: {docx_path}")
        print(f"PDF : {pdf_path}")

    zip_pdfs()


if __name__ == "__main__":
    main()