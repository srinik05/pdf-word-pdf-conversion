# pdf-word-pdf-conversion

📄 PDF ↔ Word Converter (Python | PDF to DOCX | Word to PDF)

A universal document converter built with Python, supporting:

✅ PDF → DOCX
✅ Word (.doc/.docx) → PDF
✅ DOC → DOCX (auto-conversion)
✅ Safe temp-folder handling for Microsoft Word COM automation
✅ Windows-optimized (uses MS Word for high-quality conversion)

🚀 Features

Convert PDF to editable Word (.docx)
Convert Word to PDF with Microsoft Word
Automatically fix .doc files by converting them to .docx
Uses a safe TEMP folder to avoid COM automation errors
High-quality conversion using:
win32com.client (MS Word automation)
pdf2docx (PDF → DOCX conversion)

📦 Technologies Used

Python 3
pywin32 (COM automation for Word)
pdf2docx
Microsoft Word (required for DOC/DOCX → PDF)

📥 Installation
1️⃣ Install Python
https://www.python.org/downloads/

2️⃣ Install Dependencies
Open CMD / PowerShell:
pip install pdf2docx pywin32

📂 Project Files
document-converter/
├── universal_converter.py     # Converts PDF <==> Word
├── word_pdf_converter.py      # Converts Word → PDF → Word
├── README.md                  # Documentation
└── sample.doc / sample.pdf    # (your input files)

▶ How to Use
1. Universal Converter

Supports:
PDF → DOCX
DOC → DOCX → PDF → DOCX
DOCX → PDF → DOCX

Run:
python universal_converter.py
Default input file inside script:
original_file = "sample.pdf"
Change it to any .pdf, .doc, or .docx.

2. Word → PDF Converter
Converts:
.doc → .docx
.docx → .pdf
.pdf → .docx (optional extra conversion)

Run:
python word_pdf_converter.py
Default input file:
original_file = "sample.doc"
🧠 Execution Flow (Universal Converter)
🔁 If input is .pdf

Copy file to C:\temp
Convert PDF → DOCX
Output saved as:
C:\temp\<filename>.docx

🔁 If input is .doc
Copy file to C:\temp
Convert DOC → DOCX
Convert DOCX → PDF
Convert PDF → DOCX

Output file saved as:
C:\temp\<filename>_from_pdf.docx

🔁 If input is .docx
Copy file to C:\temp
Convert DOCX → PDF
Convert PDF → DOCX
Output generated inside C:\temp

⚙ Requirements
✔ Mandatory
Windows OS
Microsoft Word installed
Python 3.8+

✔ Python modules
pywin32
pdf2docx

📝 Code Reference (Universal Converter)

(Provided for documentation purposes — do not paste into GitHub README if not needed)
Your GitHub repo will look cleaner.

⚠ Important Notes

Microsoft Word must be installed for DOC/DOCX → PDF conversion.
Conversions happen inside:
C:\temp

PDF → DOCX conversion quality depends on PDF layout.
.doc format is old; automatic .doc → .docx is recommended (already handled in your script).