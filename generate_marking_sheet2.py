#generate the marking sheet based on different level of scores
from docx import Document
import pandas as pd
import os
import re
import subprocess
import zipfile

TEMPLATE_PATH = "template.docx"
EXCEL_PATH = "marks_2.xlsx"
DOCX_DIR = "output_docx"
PDF_DIR = "output_pdf"

os.makedirs(DOCX_DIR, exist_ok=True)
os.makedirs(PDF_DIR, exist_ok=True)


def clean_filename(text):
    text = str(text)
    return re.sub(r'[\\/*?:"<>|]', "_", text)


def safe_value(value):
    if pd.isna(value):
        return ""
    return value


def format_score(value):
    if pd.isna(value):
        return 0

    value = float(value)

    if value.is_integer():
        return int(value)

    return value


def replace_text_in_paragraph(paragraph, replacements):
    full_text = "".join(run.text for run in paragraph.runs)

    changed = False
    for key, value in replacements.items():
        if key in full_text:
            full_text = full_text.replace(key, str(safe_value(value)))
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


def load_criteria_basic(criteria_df):
    criteria_dict = {}

    basic_df = criteria_df.drop_duplicates(subset=["criteria_key"])

    for _, row in basic_df.iterrows():
        key = str(row["criteria_key"]).strip()

        criteria_dict[f"{{{{{key}_criteria}}}}"] = row["Marking_criteria"]
        criteria_dict[f"{{{{{key}_full_mark}}}}"] = format_score(row["Full_mark"])

    return criteria_dict


def get_level_description(criteria_df, key, score):
    key = str(key).strip()
    score = float(score)

    matched_rows = criteria_df[
        (criteria_df["criteria_key"].astype(str).str.strip() == key)
        & (criteria_df["min_score"] <= score)
        & (criteria_df["max_score"] >= score)
    ]

    if matched_rows.empty:
        return ""

    return matched_rows.iloc[0]["Descriptions"]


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


def zip_pdfs():
    zip_name = "all_marking_sheets.zip"

    with zipfile.ZipFile(zip_name, "w") as z:
        for file in os.listdir(PDF_DIR):
            if file.endswith(".pdf"):
                z.write(os.path.join(PDF_DIR, file), arcname=file)

    print(f"ZIP : {zip_name}")


def main():
    scores_df = pd.read_excel(EXCEL_PATH, sheet_name="Score")
    criteria_df = pd.read_excel(EXCEL_PATH, sheet_name="Criteria")

    scores_df = scores_df.dropna(subset=["Name", "Student_id"])
    criteria_df = criteria_df.dropna(
        subset=["criteria_key", "score_column", "min_score", "max_score"]
    )

    criteria_replacements = load_criteria_basic(criteria_df)

    criteria_basic_df = criteria_df.drop_duplicates(subset=["criteria_key"])

    for _, row in scores_df.iterrows():
        name = row["Name"]
        student_id = row["Student_id"]

        replacements = {
            "{{name}}": name,
            "{{student_id}}": student_id,
        }

        total = 0

        for _, c_row in criteria_basic_df.iterrows():
            key = str(c_row["criteria_key"]).strip()
            score_column = str(c_row["score_column"]).strip()

            score = row[score_column]

            if pd.isna(score):
                score = 0

            score = format_score(score)
            total += float(score)

            description = get_level_description(criteria_df, key, score)

            replacements[f"{{{{{key}}}}}"] = score
            replacements[f"{{{{{key}_description}}}}"] = description

        if float(total).is_integer():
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