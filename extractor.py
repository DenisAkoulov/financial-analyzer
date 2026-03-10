"""
חילוץ נתונים פיננסיים אוטומטי מ-PDF של דוח כספי.
תומך גם ב-PDF עם טקסט וגם ב-PDF מבוסס תמונה (OCR).
"""

import re
import io
import pdfplumber
import pypdfium2 as pdfium
import numpy as np


# מילות מפתח לכל שדה פיננסי
KEYWORDS = {
    "revenue": [
        "net revenues", "total revenues", "total revenue", "net revenue",
        "revenues", "net sales", "total sales", "sales",
        "הכנסות ממכירות", "סך הכנסות", "הכנסות"
    ],
    "gross_profit": [
        "gross profit", "gross income",
        "רווח גולמי"
    ],
    "ebit": [
        "income from operations", "operating income", "operating profit", "ebit",
        "רווח תפעולי", "הכנסה תפעולית"
    ],
    "interest_expense": [
        "interest expense", "net interest expense", "finance costs", "financing costs",
        "הוצאות מימון", "הוצאות ריבית"
    ],
    "net_income": [
        "net income attributable", "net income", "net profit", "net earnings",
        "profit for the year", "profit for the period",
        "income attributable to", "net loss",
        "רווח נקי", "רווח לשנה", "הפסד נקי"
    ],
    "current_assets": [
        "total current assets",
        "סך נכסים שוטפים", "נכסים שוטפים"
    ],
    "inventory": [
        "inventories", "inventory",
        "מלאי"
    ],
    "total_assets": [
        "total assets",
        "סך כל הנכסים", "סך נכסים", "סך הנכסים"
    ],
    "current_liabilities": [
        "total current liabilities",
        "סך התחייבויות שוטפות", "התחייבויות שוטפות"
    ],
    "total_debt": [
        "total liabilities and", "total liabilities",
        "סך כל ההתחייבויות", "סך התחייבויות"
    ],
    "total_equity": [
        "total teva shareholders equity", "total shareholders equity",
        "total stockholders equity", "total equity",
        "הון עצמי", "סך הון"
    ],
    "cash": [
        "cash and cash equivalents", "cash and short-term investments",
        "מזומנים"
    ],
    "long_term_debt": [
        "long-term debt", "long term debt", "long-term borrowings",
        "חוב לזמן ארוך"
    ],
}


def extract_raw_text(pdf_file) -> str:
    """מחלץ טקסט גולמי מ-PDF."""
    text = ""
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text


def ocr_pdf(pdf_file) -> str:
    """מחלץ טקסט מ-PDF מבוסס תמונה באמצעות OCR."""
    import easyocr

    if not isinstance(pdf_file, bytes):
        pdf_file = pdf_file.read()

    reader = easyocr.Reader(["en"], gpu=False, verbose=False)
    doc = pdfium.PdfDocument(io.BytesIO(pdf_file))
    full_text = ""

    for page_index in range(len(doc)):
        page = doc[page_index]
        bitmap = page.render(scale=2.0)
        pil_image = bitmap.to_pil()
        img_array = np.array(pil_image)
        results = reader.readtext(img_array, detail=0)
        full_text += " ".join(results) + "\n"

    return full_text


def extract_raw_tables(pdf_file) -> list[list]:
    """מחלץ טבלאות מ-PDF."""
    all_rows = []
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                for row in table:
                    if row:
                        all_rows.append(row)
    return all_rows


def parse_number(text) -> float | None:
    """ממיר מחרוזת מספרית לפלואט. תומך בפורמט אמריקאי (1,234.56) ואירופאי (1.234,56)."""
    if text is None:
        return None
    text = str(text).strip()
    if not text or text in ["-", "–", "—", ""]:
        return None

    # סוגריים = שלילי
    text = re.sub(r"^\((.+)\)$", r"-\1", text)
    # הסר סימני מטבע ורווחים
    text = re.sub(r"[₪$€£\s]", "", text)
    # הסר תוויות טקסט
    text = re.sub(r"[א-ת]+", "", text)
    text = re.sub(r"[a-zA-Z]+", "", text)
    text = text.strip()

    if not text:
        return None

    # זיהוי פורמט: אירופאי (1.234,56) או אמריקאי (1,234.56)
    has_comma = "," in text
    has_dot   = "." in text

    if has_comma and has_dot:
        # אירופאי: הנקודה היא מפריד אלפים, הפסיק עשרוני
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        # אמריקאי: הפסיק הוא מפריד אלפים, הנקודה עשרונית
        else:
            text = text.replace(",", "")
    elif has_comma:
        # בדוק אם פסיק הוא מפריד אלפים (3 ספרות אחריו) או עשרוני
        parts = text.split(",")
        if len(parts) == 2 and len(parts[1]) == 3:
            text = text.replace(",", "")   # מפריד אלפים
        else:
            text = text.replace(",", ".")  # עשרוני
    # אם רק נקודה - פורמט אמריקאי רגיל, אין מה לשנות

    try:
        val = float(text)
        return val if val != 0 else None
    except ValueError:
        return None


def search_in_tables(rows: list[list], keyword: str) -> float | None:
    """מחפש ערך ליד מילת מפתח בטבלאות."""
    keyword_lower = keyword.lower()
    for row in rows:
        row_text = " ".join(str(c) for c in row if c).lower()
        if keyword_lower in row_text:
            # חפש את המספר הראשון בשורה
            for cell in reversed(row):
                val = parse_number(cell)
                if val is not None and abs(val) > 0:
                    return val
    return None


def search_in_text(text: str, keyword: str) -> float | None:
    """מחפש ערך ליד מילת מפתח בטקסט חופשי."""
    keyword_lower = keyword.lower()
    text_lower = text.lower()

    idx = text_lower.find(keyword_lower)
    if idx == -1:
        return None

    # קח 150 תווים אחרי מילת המפתח
    snippet = text[idx:idx + 150]
    numbers = re.findall(r"[\-\(]?[\d,]+\.?\d*\)?", snippet)
    for num_str in numbers:
        val = parse_number(num_str)
        if val is not None and abs(val) > 1:
            return val
    return None


def extract_financial_data(pdf_file) -> tuple[dict, str, list, bool]:
    """
    מחלץ נתונים פיננסיים מ-PDF.
    מחזיר: (data_dict, raw_text, raw_tables, used_ocr)
    """
    # קרא את כל הבתים פעם אחת
    pdf_bytes = pdf_file.read()

    raw_text   = extract_raw_text(io.BytesIO(pdf_bytes))
    raw_tables = extract_raw_tables(io.BytesIO(pdf_bytes))
    used_ocr   = False

    # אם לא נמצא טקסט מספיק - השתמש ב-OCR (fallback בלבד)
    # סף של 500 תווים מבטיח שלא נפעיל OCR על PDFs עם טקסט חלקי
    if len(raw_text.strip()) < 500:
        raw_text = ocr_pdf(pdf_bytes)
        used_ocr = True

    data = {}
    for field, keywords in KEYWORDS.items():
        value = None
        for kw in keywords:
            value = search_in_tables(raw_tables, kw)
            if value is not None:
                break
            value = search_in_text(raw_text, kw)
            if value is not None:
                break
        data[field] = value

    return data, raw_text, raw_tables, used_ocr
