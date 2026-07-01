# Marking Sheet Generator User Manual

This tool automatically generates marking sheets for each student based on an Excel grade sheet and a Word template. Two usage modes are supported:

1. Generate all Word, PDF, and ZIP files in one go.
2. Generate Word files first, then convert them to PDF and package into ZIP.

## I. Project File Description

Before use, ensure the following files are present in the folder:

| File | Purpose |
| --- | --- |
| `marks.xlsx` | Stores student grades and marking criteria |
| `template.docx` | Word template containing placeholders to be replaced |
| `generate_marking_sheets.py` | One‑stop generation of Word, PDF, and ZIP |
| `generate_docx.py` | Generates Word files only |
| `convert_docx_to_pdf.py` | Converts Word files to PDF and packages into ZIP |

Generated outputs are saved to:

| Folder or File | Contents |
| --- | --- |
| `output_docx` | Generated Word files |
| `output_pdf` | Generated PDF files |
| `all_marking_sheets.zip` | Compressed archive of all PDFs |

## II. Environment Requirements

Before running this project, verify that your system meets the following requirements:

| Item | Requirement |
| --- | --- |
| Operating System | macOS recommended |
| Python | Python 3 must be installed |
| Python Libraries | `pandas`, `python-docx`, `openpyxl` are required |
| Microsoft Word | Required for PDF generation; must be installed and able to launch normally |
| Excel File | `marks.xlsx` must be placed in the project folder |
| Word Template | `template.docx` must be placed in the project folder |

Install the required Python libraries in the project folder using:

```bash
pip install pandas python-docx openpyxl
```

You may also activate a virtual environment before running the program.


**Note:** PDF conversion uses macOS AppleScript to invoke Microsoft Word. Therefore, if Word is not installed or cannot open properly, you can only generate Word files and cannot automatically generate PDFs.

## III. Excel File Format

`marks.xlsx` must contain two sheets:

1. `Score`
2. `Criteria`

### 1. Score Sheet

The `Score` sheet records each student's marks.

It must include:

| Column Name | Description |
| --- | --- |
| `Name` | Student name |
| `Student_id` | Student ID |

Other grading columns can be added as needed for different assessments, for example:

| Name | Student_id | Problem_motivation | Background | Experimental_design |
| --- | --- | --- | --- | --- |
| Alice Zhang | 20250001 | 8 | 9 | 17 |

### 2. Criteria Sheet

The `Criteria` sheet defines the standards for each question or grading item.

It must contain the following columns:

| Column Name | Description |
| --- | --- |
| `criteria_key` | Grading item number, e.g., `1`, `2`, `3` |
| `Marking_criteria` | Grading item title |
| `Descriptions` | Grading description |
| `Full_mark` | Maximum score |
| `score_column` | Corresponding column name in the `Score` sheet |

For example:

| criteria_key | Marking_criteria | Descriptions | Full_mark | score_column |
| --- | --- | --- | --- | --- |
| 1 | Problem and Motivation | Grading description | 10 | Problem_motivation |

**`score_column` must exactly match the column name in the `Score` sheet.**

## IV. Word Template Placeholders

`template.docx` uses placeholders for automatic content filling.

Basic placeholders:

| Placeholder | Replaced With |
| --- | --- |
| `{{name}}` | Student name |
| `{{student_id}}` | Student ID |
| `{{total}}` | Automatically calculated total score |
| `{{total_score}}` | Automatically calculated total score |

For each grading item, the following placeholders are available:

| Placeholder Format | Description |
| --- | --- |
| `{{1}}` | Student's score for grading item 1 |
| `{{1_criteria}}` | Grading title for item 1 |
| `{{1_description}}` | Grading description for item 1 |
| `{{1_full_mark}}` | Full mark for item 1 |

If `criteria_key` is `2`, the corresponding placeholders are:

| Placeholder | Description |
| --- | --- |
| `{{2}}` | Student's score for grading item 2 |
| `{{2_criteria}}` | Grading title for item 2 |
| `{{2_description}}` | Grading description for item 2 |
| `{{2_full_mark}}` | Full mark for item 2 |


## V. Usage Mode 1: One‑stop Generation of Word, PDF, and ZIP

Use this mode after confirming that the Excel file and Word template are correctly prepared.

Run:

```bash
python generate_marking_sheets.py
```

The script will automatically:

1. Read `marks.xlsx`
2. Read `template.docx`
3. Generate one Word file for each student
4. Convert each Word file to PDF
5. Package all PDFs into `all_marking_sheets.zip`

Outputs:

| Location | Contents |
| --- | --- |
| `output_docx` | Word marking sheet for each student |
| `output_pdf` | PDF marking sheet for each student |
| `all_marking_sheets.zip` | Compressed archive of all PDFs |

## VI. Usage Mode 2: Generate Word First, Then PDF and ZIP

Use this mode to review the Word files before deciding whether to generate PDFs.

### Step 1: Generate Word Files

Run:

```bash
python generate_docx.py
```

After execution, Word files for each student will be generated in the `output_docx` folder.

### Step 2: Review Word Files

Open the `output_docx` folder and check whether the generated Word files are correct.

### Step 3: Generate PDFs and Package into ZIP

After confirming the Word files are correct, run:

```bash
python convert_docx_to_pdf.py
```

The script will automatically:

1. Read all Word files from `output_docx`.
2. Convert them to PDF and save to `output_pdf`.
3. Package all PDFs into `all_marking_sheets.zip`.

## VII. Adding New Grading Items for Different Assessments

If a new assessment has an additional question or grading item, for example adding item 6, follow these steps.

### Step 1: Add a Column in the Score Sheet

Add a new column in the `Score` sheet of `marks.xlsx` to record student scores for item 6.

For example, add:

```text
Question_6
```

Then fill in the score for each student in that column.

### Step 2: Add a Row in the Criteria Sheet

Add a new row in the `Criteria` sheet with the grading information for item 6.

Example:

| criteria_key | Marking_criteria | Descriptions | Full_mark | score_column |
| --- | --- | --- | --- | --- |
| 6 | Question 6 | Enter grading description for item 6 here | 10 | Question_6 |

Note:

`score_column` must exactly match the new column name added in the `Score` sheet, e.g., `Question_6`.

### Step 3: Add Corresponding Placeholders in the Word Template

In `template.docx`, add the following placeholders where item 6 should be displayed:

```text
{{6}}
{{6_criteria}}
{{6_description}}
{{6_full_mark}}
```

These placeholders will be replaced with:

| Placeholder | Replaced With |
| --- | --- |
| `{{6}}` | Student's score for item 6 |
| `{{6_criteria}}` | Grading title for item 6 |
| `{{6_description}}` | Grading description for item 6 |
| `{{6_full_mark}}` | Full mark for item 6 |

After completing these three steps, you can regenerate marking sheets using either Mode 1 or Mode 2.

## VIII. Pre‑run Checklist

Before running, confirm the following:

1. `marks.xlsx` file name has not been changed.
2. `template.docx` file name has not been changed.
3. `Score` and `Criteria` sheet names have not been changed.
4. `Score` sheet contains `Name` and `Student_id`.
5. `Criteria` sheet contains `criteria_key`, `Marking_criteria`, `Descriptions`, `Full_mark`, and `score_column`.
6. Each `score_column` in the `Criteria` sheet can be found as a column in the `Score` sheet.
7. Placeholders in the Word template are correctly formatted, e.g., `{{6_description}}`.
8. For PDF generation, Microsoft Word must be able to launch normally on your computer.

## IX. Frequently Asked Questions

### 1. Generated Word still contains `{{...}}` placeholders that were not replaced

This is usually because the placeholders in the Word template do not match the `criteria_key` or column names in the Excel file.

Please check:

1. Whether `criteria_key` in the `Criteria` sheet is correct.
2. Whether the placeholder is written in the correct format in the Word template, e.g., `{{6}}`, `{{6_criteria}}`.
3. Whether the curly braces are complete.

### 2. A particular score is generated incorrectly

Please check:

1. Whether `score_column` in the `Criteria` sheet exactly matches the column name in the `Score` sheet.
2. Whether the corresponding student's score in the `Score` sheet is empty.
3. Whether the score column contains text or other non‑numeric content.

### 3. PDFs were not generated

PDF conversion requires calling Microsoft Word.

Please check:

1. Whether Microsoft Word is installed on your computer.
2. Whether Word can launch normally.
3. Whether Word files have already been generated in `output_docx`.

### 4. The ZIP file does not contain any PDFs

First verify whether PDFs have been generated in the `output_pdf` folder. If not, you need to run the PDF conversion step first.