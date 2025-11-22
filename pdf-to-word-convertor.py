# universal_converter.py
import os
import shutil
import win32com.client as win32
from pdf2docx import Converter

# -----------------------------
# Constants
# -----------------------------
TEMP_FOLDER = r"C:\temp"
os.makedirs(TEMP_FOLDER, exist_ok=True)

# -----------------------------
# Function: Move file to safe temp folder
# -----------------------------
def move_to_temp(file_path):
    abs_path = os.path.abspath(file_path)
    filename = os.path.basename(file_path)
    temp_path = os.path.join(TEMP_FOLDER, filename)
    if abs_path != temp_path:
        shutil.copy(abs_path, temp_path)
        print(f"Copied {abs_path} → {temp_path}")
    return temp_path

# -----------------------------
# Function: Convert DOC → DOCX
# -----------------------------
def doc_to_docx(input_file):
    if input_file.lower().endswith(".doc") and not input_file.lower().endswith(".docx"):
        print(f"Converting {input_file} → DOCX...")
        word = win32.Dispatch('Word.Application')
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(input_file))
        new_file = os.path.abspath(input_file) + "x"  # sample.doc → sample.docx
        doc.SaveAs(new_file, FileFormat=16)  # DOCX
        doc.Close()
        word.Quit()
        print(f"DOCX saved as: {new_file}")
        return new_file
    return input_file

# -----------------------------
# Function: Convert Word → PDF
# -----------------------------
def convert_word_to_pdf(input_file, output_pdf):
    print(f"Converting {input_file} → PDF...")
    word = win32.Dispatch('Word.Application')
    word.Visible = False
    doc = word.Documents.Open(os.path.abspath(input_file))
    doc.SaveAs(os.path.abspath(output_pdf), FileFormat=17)  # PDF
    doc.Close()
    word.Quit()
    print(f"PDF saved as: {output_pdf}")

# -----------------------------
# Function: Convert PDF → DOCX
# -----------------------------
def convert_pdf_to_docx(input_pdf, output_docx):
    print(f"Converting {input_pdf} → DOCX...")
    cv = Converter(os.path.abspath(input_pdf))
    cv.convert(os.path.abspath(output_docx))
    cv.close()
    print(f"DOCX saved as: {output_docx}")

# -----------------------------
# MAIN
# -----------------------------
if __name__ == "__main__":
    # Input file (can be .doc/.docx or .pdf)
    original_file = "sample.pdf"  # replace with your file
    safe_file = move_to_temp(original_file)

    filename_no_ext = os.path.splitext(os.path.basename(safe_file))[0]

    # Case 1: Input is Word
    if safe_file.lower().endswith((".doc", ".docx")):
        word_file = doc_to_docx(safe_file)
        pdf_file = os.path.join(TEMP_FOLDER, f"{filename_no_ext}.pdf")
        convert_word_to_pdf(word_file, pdf_file)
        output_docx = os.path.join(TEMP_FOLDER, f"{filename_no_ext}_from_pdf.docx")
        convert_pdf_to_docx(pdf_file, output_docx)

    # Case 2: Input is PDF
    elif safe_file.lower().endswith(".pdf"):
        output_docx = os.path.join(TEMP_FOLDER, f"{filename_no_ext}.docx")
        convert_pdf_to_docx(safe_file, output_docx)

    else:
        print("Unsupported file type. Please use .doc, .docx, or .pdf")

    print("\nConversion completed!")
