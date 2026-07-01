import os
import subprocess
import zipfile

# Define Input and output folders
DOCX_DIR = "output_docx"
PDF_DIR = "output_pdf"
ZIP_NAME = "all_marking_sheets.zip"

os.makedirs(PDF_DIR, exist_ok=True)

# Convert one Word document to PDF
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

# Compress all PDFs into one ZIP file
def zip_pdfs():
    with zipfile.ZipFile(ZIP_NAME, "w") as z:
        for file in os.listdir(PDF_DIR):
            if file.endswith(".pdf"):
                z.write(
                    os.path.join(PDF_DIR, file),
                    arcname=file
                )

    print(f"ZIP generated: {ZIP_NAME}")


def main():
    # Convert every DOCX file in the folder
    for file in os.listdir(DOCX_DIR):
        if file.endswith(".docx"):
            docx_path = os.path.join(DOCX_DIR, file)

            try:
                pdf_path = docx_to_pdf(docx_path)
                print(f"PDF generated: {pdf_path}")

            except Exception as e:
                print(f"Failed to convert: {docx_path}")
                print(e)

    # Create ZIP
    zip_pdfs()


if __name__ == "__main__":
    main()