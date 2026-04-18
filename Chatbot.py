import os
import glob
import fitz                          # PDF files
import docx                          # Word files
import openpyxl                      # Excel files
from PIL import Image                # Images (UI/flow diagrams)
import google.generativeai as genai
from dotenv import load_dotenv

# Load API key
load_dotenv()
genai.configure(api_key=os.getenv("GEMINI_API_KEY"))

SYSTEM_PROMPT = """You are an expert Business Analyst and QA Engineer with deep experience in:
- Reading and interpreting SRD (Software Requirements Documents)
- Reading and interpreting BRD (Business Requirements Documents)
- Reading and interpreting STM (State Transition Matrices)
- Analysing column mapping documents and data dictionaries
- Understanding UI wireframes and flow diagrams

Your job is to:
1. Carefully analyse all documents and images provided
2. Identify and list every functional and non-functional requirement
3. Ask clarifying questions where requirements are ambiguous
4. Generate comprehensive test cases covering:

   HAPPY PATH — the normal successful flow
   INVALID PATH — wrong inputs, missing data, unauthorised access
   BOUNDARY VALUES — min, max, just outside limits
   EDGE CASES — unusual but valid scenarios

Format every test case exactly like this:

   Test ID     : TC_001
   Module      : (e.g. Login, Payment, Registration)
   Type        : Happy Path / Invalid / Boundary / Edge Case
   Description : What this test verifies
   Preconditions: What must be true before the test
   Steps       : Numbered list of actions
   Test Data   : Specific values to use
   Expected Result: What should happen
   
Always be thorough. A real QA engineer should be able to execute your test cases without asking questions."""

# ── Document readers ────────────────────────────────────────────

def read_pdf(path):
    """Extract text from a PDF file."""
    text = ""
    try:
        doc = fitz.open(path)
        for page in doc:
            text += page.get_text()
    except Exception as e:
        text = f"[Could not read PDF: {e}]"
    return text

def read_word(path):
    """Extract text from a Word (.docx) file."""
    text = ""
    try:
        document = docx.Document(path)
        for para in document.paragraphs:
            if para.text.strip():
                text += para.text + "\n"
        # Also read tables inside Word docs
        for table in document.tables:
            for row in table.rows:
                row_text = " | ".join(
                    cell.text.strip() for cell in row.cells if cell.text.strip()
                )
                if row_text:
                    text += row_text + "\n"
    except Exception as e:
        text = f"[Could not read Word file: {e}]"
    return text

def read_excel(path):
    """Extract all sheet data from an Excel (.xlsx) file."""
    text = ""
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            text += f"\n-- Sheet: {sheet_name} --\n"
            for row in ws.iter_rows(values_only=True):
                # Skip completely empty rows
                row_values = [str(cell) if cell is not None else "" for cell in row]
                if any(v.strip() for v in row_values):
                    text += " | ".join(row_values) + "\n"
    except Exception as e:
        text = f"[Could not read Excel file: {e}]"
    return text

def load_image(path):
    """Load an image file to send to Gemini for visual analysis."""
    try:
        img = Image.open(path)
        return img
    except Exception as e:
        print(f"  Could not load image {path}: {e}")
        return None

# ── Document loader ──────────────────────────────────────────────

def read_documents(docs_folder="docs"):
    """
    Read all supported files from the docs folder.
    Returns text content and a list of images separately
    because Gemini handles them differently.
    """
    text_content = ""
    images = []

    # File type mapping
    readers = {
        "pdf":  ("PDF",   read_pdf),
        "docx": ("Word",  read_word),
        "doc":  ("Word",  read_word),
        "xlsx": ("Excel", read_excel),
        "xls":  ("Excel", read_excel),
    }

    image_extensions = ["png", "jpg", "jpeg", "bmp", "gif", "tiff", "webp"]

    all_files = glob.glob(f"{docs_folder}/**/*", recursive=True) + \
                glob.glob(f"{docs_folder}/*")

    # Deduplicate
    seen = set()
    unique_files = []
    for f in all_files:
        if os.path.isfile(f) and f not in seen:
            seen.add(f)
            unique_files.append(f)

    if not unique_files:
        return text_content, images

    for filepath in unique_files:
        filename = os