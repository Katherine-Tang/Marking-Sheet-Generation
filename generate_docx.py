from docx import Document
import pandas as pd
import os
import re

# File paths
TEMPLATE_PATH = "template.docx"
EXCEL_PATH = "marks.xlsx"
DOCX_DIR = "output_docx"

os.makedirs(DOCX_DIR, exist_ok=True)


def clean_filename(text):
    text = str(text)
    return re.sub(r'[\\/*?:"<>|]', "_", text)


def safe_value(value):
    if pd.isna(value):
        return ""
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

# Load marking criteria from Excel
def load_criteria(criteria_df):
    criteria_dict = {}

    for _, row in criteria_df.iterrows():
        key = str(row["criteria_key"]).strip()

        criteria_dict[f"{{{{{key}_criteria}}}}"] = safe_value(row["Marking_criteria"])
        criteria_dict[f"{{{{{key}_description}}}}"] = safe_value(row["Descriptions"])
        criteria_dict[f"{{{{{key}_full_mark}}}}"] = safe_value(row["Full_mark"])

    return criteria_dict


def main():
    scores_df = pd.read_excel(EXCEL_PATH, sheet_name="Score")
    criteria_df = pd.read_excel(EXCEL_PATH, sheet_name="Criteria")

    scores_df = scores_df.dropna(subset=["Name", "Student_id"])
    criteria_df = criteria_df.dropna(subset=["criteria_key", "score_column"])

    criteria_replacements = load_criteria(criteria_df)

    for _, row in scores_df.iterrows():
        name = row["Name"]
        student_id = row["Student_id"]

        replacements = {
            "{{name}}": name,
            "{{student_id}}": student_id,
        }

        total = 0

        # Generate one Word file for each student
        for _, c_row in criteria_df.iterrows():
            key = str(c_row["criteria_key"]).strip()
            score_column = str(c_row["score_column"]).strip()

            if score_column not in scores_df.columns:
                print(f"Warning: Score sheet missing column: {score_column}")
                score = 0
            else:
                score = row[score_column]

            if pd.isna(score):
                score = 0

            total += float(score)

            replacements[f"{{{{{key}}}}}"] = score
            replacements[f"{{{{{score_column.lower()}}}}}"] = score

        if total.is_integer():
            total = int(total)

        replacements["{{total}}"] = total
        replacements["{{total_score}}"] = total

        replacements.update(criteria_replacements)

        doc = Document(TEMPLATE_PATH)
        replace_text_in_doc(doc, replacements)

        docx_name = f"{clean_filename(name)}_{clean_filename(student_id)}.docx"
        docx_path = os.path.join(DOCX_DIR, docx_name)

        # Save generated Word file
        doc.save(docx_path)
        print(f"Generated DOCX: {docx_path}")


if __name__ == "__main__":
    main()