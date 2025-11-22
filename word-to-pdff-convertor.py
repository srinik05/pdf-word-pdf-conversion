# word_pdf_converter.py
import os
import shutil
import win32com.client as win32
from pdf2docx import Converter

# -----------------------------
# Constants
# -----------------------------
TEMP_FOLDER = r"C:\temp"  # Temporary folder to avoid COM path issues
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
# Function: Convert DOC → DOCX (if needed)
# -----------------------------
def doc_to_docx(input_file):
    if input_file.lower().endswith(".doc") and not input_file.lower().endswith(".docx"):
        print(f"Converting {input_file} → DOCX first...")
        word = win32.Dispatch('Word.Application')
        word.Visible = False
        abs_path = os.path.abspath(input_file)
        doc = word.Documents.Open(abs_path)
        new_file = abs_path + "x"  # sample.doc → sample.docx
        doc.SaveAs(new_file, FileFormat=16)  # 16 = wdFormatDocumentDefault (.docx)
        doc.Close()
        word.Quit()
        print(f"DOCX saved as: {new_file}")
        return new_file
    return input_file  # Already .docx

# -----------------------------
# Function: Convert DOCX → PDF
# -----------------------------
def convert_word_to_pdf(input_file, output_pdf):
    print(f"Converting {input_file} → PDF...")
    word = win32.Dispatch('Word.Application')
    word.Visible = False
    doc = word.Documents.Open(os.path.abspath(input_file))
    doc.SaveAs(os.path.abspath(output_pdf), FileFormat=17)  # 17 = PDF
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
    # Input file (can be .doc or .docx)
    original_file = "sample.doc"  # replace with your file
    # Move file to safe temp folder to avoid COM errors
    safe_file = move_to_temp(original_file)

    # Convert DOC → DOCX if needed
    word_file = doc_to_docx(safe_file)

    # Prepare output paths
    pdf_file = os.path.join(TEMP_FOLDER, "sample.pdf")
    output_word = os.path.join(TEMP_FOLDER, "converted_output.docx")

    # Convert Word → PDF
    convert_word_to_pdf(word_file, pdf_file)

    # Convert PDF → DOCX
    convert_pdf_to_docx(pdf_file, output_word)

    print("\nAll conversions completed successfully!")
    print(f"PDF: {pdf_file}")
    print(f"DOCX: {output_word}")
