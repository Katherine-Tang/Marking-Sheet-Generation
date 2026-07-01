from docx import Document
import pandas as pd
import os
import re

# File paths
TEMPLATE_PATH = "template.docx"
EXCEL_PATH = "marks_2.xlsx"
DOCX_DIR = "output_docx"

os.makedirs(DOCX_DIR, exist_ok=True)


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


# =========================
# ⭐ 核心：分数区间匹配 description
# =========================
def get_level_description(criteria_df, key, score):
    key = str(key).strip()
    score = format_score(score)

    matched_rows = criteria_df[
        (criteria_df["criteria_key"].astype(str).str.strip() == key) &
        (criteria_df["min_score"] <= score) &
        (criteria_df["max_score"] >= score)
    ]

    if matched_rows.empty:
        return ""

    return matched_rows.iloc[0]["Descriptions"]


# =========================
# 基础 rubric（不含 description）
# =========================
def load_criteria_basic(criteria_df):
    criteria_dict = {}

    basic_df = criteria_df.drop_duplicates(subset=["criteria_key"])

    for _, row in basic_df.iterrows():
        key = str(row["criteria_key"]).strip()

        criteria_dict[f"{{{{{key}_criteria}}}}"] = safe_value(row["Marking_criteria"])
        criteria_dict[f"{{{{{key}_full_mark}}}}"] = safe_value(row["Full_mark"])

    return criteria_dict


# =========================
# 主程序
# =========================
def main():
    scores_df = pd.read_excel(EXCEL_PATH, sheet_name="Score")
    criteria_df = pd.read_excel(EXCEL_PATH, sheet_name="Criteria")

    scores_df = scores_df.dropna(subset=["Name", "Student_id"])
    criteria_df = criteria_df.dropna(
        subset=["criteria_key", "score_column", "min_score", "max_score"]
    )

    # 固定 rubric（title + full mark）
    criteria_basic_replacements = load_criteria_basic(criteria_df)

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

            score = row.get(score_column, 0)

            if pd.isna(score):
                score = 0

            score = format_score(score)
            total += score

            # score
            replacements[f"{{{{{key}}}}}"] = score

            # ⭐ 动态 description（关键改动）
            description = get_level_description(criteria_df, key, score)
            replacements[f"{{{{{key}_description}}}}"] = description

        # total score
        if float(total).is_integer():
            total = int(total)

        replacements["{{total}}"] = total
        replacements["{{total_score}}"] = total

        # add static rubric info
        replacements.update(criteria_basic_replacements)

        # generate doc
        doc = Document(TEMPLATE_PATH)
        replace_text_in_doc(doc, replacements)

        docx_name = f"{clean_filename(name)}_{clean_filename(student_id)}.docx"
        docx_path = os.path.join(DOCX_DIR, docx_name)

        doc.save(docx_path)

        print(f"Generated: {docx_path}")


if __name__ == "__main__":
    main()