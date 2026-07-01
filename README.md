# 📄 Marking Sheet Generation

An automated marking sheet generation tool built with **Python** that reads assessment data from Excel and generates personalized **Word (.docx)** and **PDF** marking sheets for each student.

This project is designed to reduce manual work for educators by automatically filling marking templates, inserting score-based feedback, and exporting printable reports.

---

## ✨ Features

- 📊 Read student marks directly from Excel
- 📝 Automatically generate personalized Word marking sheets
- 📄 Export marking sheets as PDF
- 🎯 Support different feedback descriptions based on score ranges
- 🔄 Automatically replace placeholders in Word templates
- 📂 Batch generate reports for all students
- ➕ Easily extend marking criteria without modifying core logic

---

## 📁 Project Structure

```
Marking-Sheet-Generation/
│
├── User Manual/                  # User documentation
│
├── generate_marking_sheets.py    # Original marking sheet generator
├── generate_marking_sheet2.py    # Enhanced version with score-level feedback
│
├── generate_docx.py              # DOCX generation
├── generate_docx2.py             # Enhanced DOCX generation
│
├── convert_docx_to_pdf.py        # Convert DOCX to PDF
│
├── marks.xlsx                    # Original marking data
├── marks_2.xlsx                  # Enhanced marking criteria
│
├── template.docx                 # Word template
│
└── README.md
```

---

## ⚙️ Workflow

The workflow of the system is shown below.

```
Excel Marks
      │
      ▼
Read Student Scores
      │
      ▼
Match Assessment Criteria
      │
      ▼
Select Feedback Description
(Based on Score Range)
      │
      ▼
Replace Template Placeholders
      │
      ▼
Generate DOCX
      │
      ▼
Convert to PDF
```

---

## 📊 Excel Format

The project uses two Excel sheets.

### Student Scores

Contains individual student information and marks.

| Name | Student ID | Problem Motivation | Background | ... |
|------|------------|-------------------|------------|-----|

---

### Assessment Criteria

Contains marking criteria and score-level descriptions.

Example:

| Criteria | Full Mark | Excellent | Good | Pass | Poor |
|----------|-----------|-----------|------|------|------|

The generated feedback is automatically selected according to the student's score percentage.

---

## 📄 Template

The project uses a Microsoft Word template (`template.docx`).

Example placeholders:

```
{{name}}

{{student_id}}

{{total}}

{{1}}

{{1_criteria}}

{{1_description}}

{{1_full_mark}}
```

These placeholders are automatically replaced during generation.

---

## 🚀 How to Run

### 1. Install dependencies

```bash
pip install pandas python-docx openpyxl
```

If PDF conversion is required, install LibreOffice.

---

### 2. Prepare files

Place the following files in the project directory:

- `marks.xlsx` or `marks_2.xlsx`
- `template.docx`

---

### 3. Generate Word marking sheets

```bash
python generate_marking_sheet2.py
```

---

### 4. Convert to PDF

```bash
python convert_docx_to_pdf.py
```

---

## 📌 Key Functions

### Automatic Placeholder Replacement

Automatically fills student information and scores into the Word template.

### Score-Level Feedback

Instead of using a fixed description, the system automatically selects different feedback according to the achieved score.

For example:

- Excellent (90–100%)
- Good (75–89%)
- Pass (60–74%)
- Poor (<60%)

---

### Easy Extension

To add a new assessment criterion:

1. Add a new row in `marks_2.xlsx`
2. Add corresponding placeholders in `template.docx`
3. No changes to the main program are required

---

## 🛠 Technologies

- Python
- pandas
- python-docx
- openpyxl
- LibreOffice (PDF conversion)

---

## 📚 Future Improvements

- Streamlit web interface
- Upload Excel directly from browser
- One-click DOCX/PDF download
- Automatic ZIP packaging
- Editable PDF output
- Cloud deployment

---

## 👤 Author

**Zhiying Tang**

