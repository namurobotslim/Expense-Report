"""
Expense Report Application
Parses PDF receipts and populates an Excel expense reimbursement form.
"""

import os
import re
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime, date

import io

import easyocr
import pdfplumber
import openpyxl

# Initialize EasyOCR reader once (slow first load, fast after)
_ocr_reader = None


def get_ocr_reader():
    global _ocr_reader
    if _ocr_reader is None:
        _ocr_reader = easyocr.Reader(['en'], gpu=False, verbose=False)
    return _ocr_reader


# ---------------------------------------------------------------------------
# PDF Receipt Parser
# ---------------------------------------------------------------------------

PAYMENT_KEYWORDS = {
    "visa": "Visa",
    "mastercard": "Mastercard",
    "master card": "Mastercard",
    "mc": "Mastercard",
    "amex": "AMEX",
    "american express": "AMEX",
    "debit": "Debit",
    "interac": "Debit",
    "cash": "Cash",
    "cheque": "Cheque",
    "check": "Cheque",
    "e-transfer": "E-Transfer",
    "etransfer": "E-Transfer",
    "paypal": "PayPal",
    "apple pay": "Apple Pay",
    "google pay": "Google Pay",
}

CATEGORY_KEYWORDS = {
    "gas": "Automobile Expenses",
    "fuel": "Automobile Expenses",
    "petro": "Automobile Expenses",
    "shell": "Automobile Expenses",
    "esso": "Automobile Expenses",
    "parking": "Automobile Expenses",
    "uber": "Business Travel",
    "lyft": "Business Travel",
    "airline": "Business Travel",
    "air canada": "Business Travel",
    "westjet": "Business Travel",
    "hotel": "Business Travel",
    "marriott": "Business Travel",
    "hilton": "Business Travel",
    "flight": "Business Travel",
    "restaurant": "Meals & Entertainment",
    "cafe": "Meals & Entertainment",
    "coffee": "Meals & Entertainment",
    "starbucks": "Meals & Entertainment",
    "tim horton": "Meals & Entertainment",
    "mcdonald": "Meals & Entertainment",
    "pizza": "Meals & Entertainment",
    "food": "Meals & Entertainment",
    "dining": "Meals & Entertainment",
    "lunch": "Meals & Entertainment",
    "dinner": "Meals & Entertainment",
    "breakfast": "Meals & Entertainment",
    "doordash": "Meals & Entertainment",
    "skip the dishes": "Meals & Entertainment",
    "uber eats": "Meals & Entertainment",
    "staples": "Office Supplies",
    "office depot": "Office Supplies",
    "amazon": "Office Supplies",
    "best buy": "Office Expenses",
    "microsoft": "Software & Subscriptions",
    "adobe": "Software & Subscriptions",
    "google workspace": "Software & Subscriptions",
    "zoom": "Software & Subscriptions",
    "slack": "Software & Subscriptions",
    "github": "Software & Subscriptions",
    "bell": "Telecommunications",
    "rogers": "Telecommunications",
    "telus": "Telecommunications",
    "fido": "Telecommunications",
    "phone": "Telecommunications",
    "internet": "Telecommunications",
}


def _expand_year(y):
    """Expand 2-digit year to 4-digit (e.g., 26 -> 2026)."""
    if y < 100:
        return 2000 + y
    return y


def parse_date(text):
    """Extract the most likely transaction date from receipt text."""
    date_patterns = [
        # MM/DD/YYYY or MM-DD-YYYY (4-digit year)
        (r'\b(\d{1,2})[/\-](\d{1,2})[/\-](20\d{2})\b', lambda m: _safe_date(int(m.group(3)), int(m.group(1)), int(m.group(2)))),
        # MM/DD/YY (2-digit year, e.g., 02/04/26)
        (r'\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{2})\b', lambda m: _safe_date(_expand_year(int(m.group(3))), int(m.group(1)), int(m.group(2)))),
        # YYYY/MM/DD or YYYY-MM-DD
        (r'\b(20\d{2})[/\-](\d{1,2})[/\-](\d{1,2})\b', lambda m: _safe_date(int(m.group(1)), int(m.group(2)), int(m.group(3)))),
        # Month DD, YYYY  (e.g., January 15, 2025 or March 9, 2026)
        (r'\b(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{1,2}),?\s+(20\d{2})\b',
         lambda m: _parse_month_name(m.group(1), int(m.group(2)), int(m.group(3)))),
        # DD Month YYYY  (e.g., 15 January 2025)
        (r'\b(\d{1,2})\s+(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(20\d{2})\b',
         lambda m: _parse_month_name(m.group(2), int(m.group(1)), int(m.group(3)))),
    ]
    for pattern, converter in date_patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            result = converter(match)
            if result:
                return result
    return None


def _safe_date(year, month, day):
    try:
        return date(year, month, day)
    except ValueError:
        return None


MONTH_MAP = {
    "jan": 1, "january": 1, "feb": 2, "february": 2,
    "mar": 3, "march": 3, "apr": 4, "april": 4,
    "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
    "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def _parse_month_name(month_str, day, year):
    month = MONTH_MAP.get(month_str.lower())
    if month:
        return _safe_date(year, month, day)
    return None


def parse_amount(text, label_pattern):
    """Find a dollar amount following a label pattern."""
    pattern = label_pattern + r'[\s:$]*(\d{1,7}(?:[,]\d{3})*\.\d{2})\b'
    match = re.search(pattern, text, re.IGNORECASE)
    if match:
        return float(match.group(1).replace(",", ""))
    return None


def parse_total(text):
    """Extract total amount - try several common labels."""
    lines = text.strip().split('\n')
    bottom_text = '\n'.join(lines[-20:]) if len(lines) > 20 else text

    # Same-line patterns for total
    total_patterns = [
        r'(?:grand\s+)?total\s*(?:amount)?\s*\(?(?:CAD)?\)?[\s:$]*(\d{1,7}(?:[,]\d{3})*\.\d{2})',
        r'amount\s+(?:due|charged|paid)[\s:$]*(\d{1,7}(?:[,]\d{3})*\.\d{2})',
        r'balance\s+due[\s:$]*(\d{1,7}(?:[,]\d{3})*\.\d{2})',
    ]

    for pattern in total_patterns:
        for line in reversed(lines):
            line_stripped = line.strip()
            if re.search(r'sub[\s-]?total', line_stripped, re.IGNORECASE):
                continue
            if re.search(r'\bnet\b', line_stripped, re.IGNORECASE):
                continue
            if re.search(r'\bpayment', line_stripped, re.IGNORECASE):
                continue
            match = re.search(pattern, line_stripped, re.IGNORECASE)
            if match:
                return float(match.group(1).replace(",", ""))

    # Multi-line: label on one line, amount on the NEXT line (common in OCR)
    # Check "Grand Total" first (highest priority), then "Gross total", etc.
    total_labels = ['grand total', 'total amount', 'gross total', 'gross']
    for label in total_labels:
        for i, line in enumerate(lines):
            stripped = line.strip().lower().rstrip(':')
            if stripped == label:
                # Check the immediately following line for an amount
                if i + 1 < len(lines):
                    amt = re.search(r'\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', lines[i + 1])
                    if amt:
                        return float(amt.group(1).replace(",", ""))
                # Also check same line (in case amount is on same line)
                amt = re.search(r'\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', line)
                if amt:
                    return float(amt.group(1).replace(",", ""))

    # Fallback: find the largest dollar amount in the bottom portion
    amounts = re.findall(r'\$?\s*(\d{1,7}(?:[,]\d{3})*\.\d{2})', bottom_text)
    if amounts:
        values = [float(a.replace(",", "")) for a in amounts]
        return max(values)
    return None


def parse_subtotal(text):
    """Extract pre-tax subtotal."""
    # First try standard labels on same line
    labels = [
        r'sub[\s-]?total',
        r'pre[\s-]?tax',
        r'net\s+amount',
        r'amount\s+before\s+tax',
        r'(?:total\s+)?before\s+tax',
    ]
    for label in labels:
        amount = parse_amount(text, label)
        if amount and amount > 0:
            return amount

    # Multi-line: "Net" and "total" on nearby lines followed by amount (OCR parking receipts)
    lines = text.split('\n')
    for i, line in enumerate(lines):
        stripped = line.strip().lower()
        if stripped in ('net', 'net total', 'item(s) subtotal:'):
            # Look at nearby lines for amount
            for j in range(max(0, i - 2), min(i + 3, len(lines))):
                if j == i:
                    continue
                amt = re.search(r'\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', lines[j])
                if amt:
                    val = float(amt.group(1).replace(",", ""))
                    if val > 0:
                        return val

    # Also handle "Item(s) Subtotal: $189.99" (Amazon style)
    match = re.search(r'Item\(?s?\)?\s+Subtotal[\s:$]*(\d{1,7}(?:[,]\d{3})*\.\d{2})', text, re.IGNORECASE)
    if match:
        return float(match.group(1).replace(",", ""))

    return None


def parse_tax(text):
    """Extract GST and/or HST amounts from receipt text.
    Returns (gst_amount, hst_amount) - one or both may be None.
    """
    gst = None
    hst = None
    lines = text.split('\n')

    # Strategy: search line-by-line for explicit HST amount patterns
    # Prioritize "HST 13% $X.XX" over "(HST)" which often labels the gross section
    for i, line in enumerate(lines):
        stripped = line.strip()
        # Skip "(HST)" label lines - these mark the tax-inclusive section, not the tax amount
        if re.match(r'^\(HST\)$', stripped, re.IGNORECASE):
            continue
        # Skip "HST No." (tax registration number)
        if re.search(r'HST\s*No\.', stripped, re.IGNORECASE):
            continue
        if re.search(r'\bHST\b', stripped, re.IGNORECASE):
            # Same line: "HST 13% $1.38" or "Estimated GST/HST: $24.70"
            amt = re.search(r'HST[\s#:%0-9]*\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', stripped, re.IGNORECASE)
            if amt:
                hst = float(amt.group(1).replace(",", ""))
                break
            # Multi-line: HST on one line, amount on next
            for j in range(i + 1, min(i + 3, len(lines))):
                amt = re.search(r'\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', lines[j])
                if amt:
                    hst = float(amt.group(1).replace(",", ""))
                    break
            if hst is not None:
                break

    # Look for GST (only if HST not found)
    if hst is None:
        for i, line in enumerate(lines):
            stripped = line.strip()
            if re.search(r'\bGST\b', stripped, re.IGNORECASE) and not re.search(r'GST/', stripped, re.IGNORECASE):
                amt = re.search(r'GST[\s#:%0-9]*\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', stripped, re.IGNORECASE)
                if amt:
                    gst = float(amt.group(1).replace(",", ""))
                    break
                for j in range(i + 1, min(i + 3, len(lines))):
                    amt = re.search(r'\$?(\d{1,7}(?:[,]\d{3})*\.\d{2})', lines[j])
                    if amt:
                        gst = float(amt.group(1).replace(",", ""))
                        break
                if gst is not None:
                    break

    return gst, hst


def parse_payment_method(text):
    """Detect payment method from receipt text."""
    text_lower = text.lower()
    for keyword, method in PAYMENT_KEYWORDS.items():
        if keyword in text_lower:
            return method
    return None


def _date_from_filename(filename):
    """Extract date from filename like '02032026_Humber College.pdf' (MMDDYYYY)."""
    match = re.match(r'^(\d{2})(\d{2})(\d{4})', filename)
    if match:
        month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        return _safe_date(year, month, day)
    return None


def _vendor_from_filename(filename):
    """Extract vendor name from filename like '02042026_Humber College.pdf'."""
    name = os.path.splitext(filename)[0]
    # Remove leading date portion (e.g., "02042026_")
    name = re.sub(r'^\d{6,8}[_\-\s]*', '', name)
    # Remove trailing _001, _002 suffixes
    name = re.sub(r'[_\-]\d{3}$', '', name)
    # Clean up commas, dots, and extra spaces from filenames
    name = name.replace(',', '').replace('.', ' ')
    name = re.sub(r'_', ' ', name)
    name = re.sub(r'\s+', ' ', name).strip()
    return name if name else "Unknown Vendor"


def parse_vendor(text):
    """Extract vendor name - typically the first meaningful line of the receipt."""
    lines = text.strip().split('\n')
    for line in lines:
        cleaned = line.strip()
        # Skip very short lines, pure numbers, or common non-vendor lines
        if len(cleaned) < 2:
            continue
        if re.match(r'^[\d\s\-/:.,$]+$', cleaned):
            continue
        if re.match(r'(?:receipt|invoice|transaction|date|time|order|tel|phone|fax|www\.|http)', cleaned, re.IGNORECASE):
            continue
        # Likely the vendor/store name
        return cleaned[:80]  # Cap at 80 chars
    return "Unknown Vendor"


def guess_category(vendor, text):
    """Guess expense category based on vendor name and receipt content."""
    combined = (vendor + " " + text).lower()
    for keyword, category in CATEGORY_KEYWORDS.items():
        if keyword in combined:
            return category
    return "Other (Requires Approval)"


def normalize_ocr_text(text):
    """Clean up common OCR artifacts in receipt text."""
    # Fix dollar amounts with spaces: "$12 . 00" -> "$12.00", "$10 _ 62" -> "$10.62"
    text = re.sub(r'(\d)\s*[._]\s*(\d{2})\b', r'\1.\2', text)
    # Fix S used instead of $ (common OCR error): "S25.00" -> "$25.00"
    text = re.sub(r'\bS(\d+\.\d{2})\b', r'$\1', text)
    # Fix "tota7" -> "total" (common OCR for l -> 7)
    text = re.sub(r'\btota[l7]\b', 'total', text, flags=re.IGNORECASE)
    # Fix "so.oo" -> "$0.00"
    text = re.sub(r'\bso\.oo\b', '$0.00', text, flags=re.IGNORECASE)
    return text


def ocr_pdf(pdf_path):
    """Extract text from a scanned PDF using OCR (easyocr)."""
    reader = get_ocr_reader()
    full_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            img = page.to_image(resolution=300)
            buf = io.BytesIO()
            img.save(buf, format='PNG')
            buf.seek(0)
            results = reader.readtext(buf.getvalue())
            # Sort by vertical position (top to bottom), then horizontal
            results.sort(key=lambda r: (r[0][0][1], r[0][0][0]))
            page_text = "\n".join(text for _, text, _ in results)
            full_text += page_text + "\n"
    return full_text


def parse_receipt(pdf_path, log_callback=None):
    """Parse a single PDF receipt and return extracted data."""
    text = ""
    ocr_used = False
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        return {"error": str(e), "filename": os.path.basename(pdf_path)}

    # If no embedded text, fall back to OCR
    if not text.strip():
        if log_callback:
            log_callback("  No embedded text, running OCR...")
        try:
            text = ocr_pdf(pdf_path)
            ocr_used = True
        except Exception as e:
            return {"error": f"OCR failed: {e}", "filename": os.path.basename(pdf_path)}

    if not text.strip():
        return {"error": "No text extracted even with OCR", "filename": os.path.basename(pdf_path)}

    # Clean up OCR artifacts: normalize spaces in dollar amounts and S -> $
    if ocr_used:
        text = normalize_ocr_text(text)

    vendor = parse_vendor(text)
    # For OCR receipts, prefer filename vendor since OCR often garbles store names
    if ocr_used:
        fname_vendor = _vendor_from_filename(os.path.basename(pdf_path))
        if fname_vendor and fname_vendor != "Unknown Vendor":
            vendor = fname_vendor
    total = parse_total(text)
    subtotal = parse_subtotal(text)
    gst, hst = parse_tax(text)
    # For OCR receipts, prefer filename date (more reliable than OCR'd dates which may
    # pick up print timestamps instead of transaction dates)
    transaction_date = _date_from_filename(os.path.basename(pdf_path))
    if transaction_date is None:
        transaction_date = parse_date(text)
    payment_method = parse_payment_method(text)
    category = guess_category(vendor, text)

    # Cross-validate amounts: if total and tax are known, derive subtotal
    # This is more reliable than OCR'd subtotal which often has errors
    if total is not None and hst is not None and total > hst:
        calculated_sub = round(total - hst, 2)
        if subtotal is None or abs(subtotal - calculated_sub) > 1.0:
            subtotal = calculated_sub
    elif total is not None and gst is not None and total > gst:
        calculated_sub = round(total - gst, 2)
        if subtotal is None or abs(subtotal - calculated_sub) > 1.0:
            subtotal = calculated_sub

    # Sanity check: if HST exceeds 15% of subtotal, it's likely an OCR error
    if hst is not None and subtotal is not None and subtotal > 0:
        if hst > subtotal * 0.15:
            if total is not None and total > subtotal:
                hst = round(total - subtotal, 2)
            else:
                hst = round(subtotal * 0.13, 2)
    if gst is not None and subtotal is not None and subtotal > 0:
        if gst > subtotal * 0.06:
            if total is not None and total > subtotal:
                gst = round(total - subtotal, 2)
            else:
                gst = round(subtotal * 0.05, 2)

    # If we have total and tax but no subtotal, back-calculate
    if subtotal is None and total is not None:
        tax_sum = (gst or 0) + (hst or 0)
        if tax_sum > 0:
            subtotal = round(total - tax_sum, 2)
        else:
            # No tax found - assume total is the pre-tax amount
            subtotal = total

    # If we have subtotal and tax but no total, calculate it
    if total is None and subtotal is not None:
        tax_sum = (gst or 0) + (hst or 0)
        if tax_sum > 0:
            total = round(subtotal + tax_sum, 2)

    return {
        "filename": os.path.basename(pdf_path),
        "date": transaction_date,
        "vendor": vendor,
        "category": category,
        "subtotal": subtotal,
        "gst": gst,
        "hst": hst,
        "total": total,
        "payment_method": payment_method,
        "ocr_used": ocr_used,
        "raw_text": text[:500],  # Keep snippet for debugging
    }


# ---------------------------------------------------------------------------
# Excel Writer
# ---------------------------------------------------------------------------

def generate_report(employee_name, receipts, template_path, output_dir):
    """Copy template and populate with parsed receipt data."""
    today_str = datetime.now().strftime("%Y%m%d")
    safe_name = re.sub(r'[^\w\s-]', '', employee_name).strip().replace(' ', '_')
    output_filename = f"{today_str}_{safe_name}.xlsx"
    output_path = os.path.join(output_dir, output_filename)

    shutil.copy2(template_path, output_path)

    wb = openpyxl.load_workbook(output_path)
    ws = wb["Expense Form"]

    # Fill header
    ws["B3"] = employee_name
    ws["B6"] = datetime.now().strftime("%Y-%m-%d")

    # Fill expense rows (starting at row 11, max 20 rows)
    start_row = 11
    max_rows = 20

    for i, receipt in enumerate(receipts[:max_rows]):
        if "error" in receipt:
            continue

        row = start_row + i

        # Date
        if receipt.get("date"):
            ws[f"A{row}"] = receipt["date"].strftime("%Y-%m-%d")

        # Vendor
        if receipt.get("vendor"):
            ws[f"B{row}"] = receipt["vendor"]

        # Category
        if receipt.get("category"):
            ws[f"C{row}"] = receipt["category"]

        # Pre-tax amount
        if receipt.get("subtotal") is not None:
            ws[f"D{row}"] = receipt["subtotal"]

        # GST - only populate if GST was found on receipt
        if receipt.get("gst") is not None:
            ws[f"E{row}"] = receipt["gst"]

        # HST - only populate if HST was found on receipt
        if receipt.get("hst") is not None:
            ws[f"F{row}"] = receipt["hst"]

        # Total - write actual total if we have it, otherwise leave formula
        if receipt.get("total") is not None:
            ws[f"G{row}"] = receipt["total"]

        # Payment method
        if receipt.get("payment_method"):
            ws[f"H{row}"] = receipt["payment_method"]

        # Receipt attached
        ws[f"I{row}"] = "Y"

    wb.save(output_path)
    return output_path


# ---------------------------------------------------------------------------
# GUI Application
# ---------------------------------------------------------------------------

class ExpenseApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Expense Report Generator")
        self.root.geometry("700x550")
        self.root.resizable(True, True)

        self.folder_path = tk.StringVar()
        self.employee_name = tk.StringVar()

        self._build_ui()

    def _build_ui(self):
        # Main frame with padding
        main = ttk.Frame(self.root, padding=15)
        main.pack(fill=tk.BOTH, expand=True)

        # Title
        ttk.Label(main, text="Expense Report Generator", font=("Segoe UI", 16, "bold")).pack(anchor=tk.W)
        ttk.Separator(main, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(5, 15))

        # Employee Name
        name_frame = ttk.Frame(main)
        name_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(name_frame, text="Employee Name:", width=16, anchor=tk.W).pack(side=tk.LEFT)
        ttk.Entry(name_frame, textvariable=self.employee_name, width=40).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Folder picker
        folder_frame = ttk.Frame(main)
        folder_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(folder_frame, text="Receipts Folder:", width=16, anchor=tk.W).pack(side=tk.LEFT)
        ttk.Entry(folder_frame, textvariable=self.folder_path, width=40, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(folder_frame, text="Browse...", command=self._browse_folder).pack(side=tk.LEFT)

        # Generate button
        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill=tk.X, pady=(5, 10))
        self.generate_btn = ttk.Button(btn_frame, text="Generate Report", command=self._generate)
        self.generate_btn.pack(side=tk.LEFT)

        # Status area
        ttk.Label(main, text="Status:", anchor=tk.W).pack(anchor=tk.W)
        self.status_text = tk.Text(main, height=18, wrap=tk.WORD, font=("Consolas", 9))
        self.status_text.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        scrollbar = ttk.Scrollbar(self.status_text, command=self.status_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.status_text.configure(yscrollcommand=scrollbar.set)

    def _browse_folder(self):
        folder = filedialog.askdirectory(title="Select Receipts Folder")
        if folder:
            self.folder_path.set(folder)

    def _log(self, message):
        self.status_text.insert(tk.END, message + "\n")
        self.status_text.see(tk.END)
        self.root.update_idletasks()

    def _generate(self):
        self.status_text.delete("1.0", tk.END)

        name = self.employee_name.get().strip()
        folder = self.folder_path.get().strip()

        if not name:
            messagebox.showwarning("Missing Info", "Please enter the employee name.")
            return
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("Missing Info", "Please select a valid receipts folder.")
            return

        # Locate template
        script_dir = os.path.dirname(os.path.abspath(__file__))
        template_path = os.path.join(script_dir, "Expense_Reimbursement_Template.xlsx")
        if not os.path.exists(template_path):
            messagebox.showerror("Template Missing", f"Cannot find template:\n{template_path}")
            return

        # Find PDF files
        pdf_files = sorted([
            os.path.join(folder, f)
            for f in os.listdir(folder)
            if f.lower().endswith(".pdf")
        ])

        if not pdf_files:
            messagebox.showwarning("No PDFs", "No PDF files found in the selected folder.")
            return

        self._log(f"Found {len(pdf_files)} PDF file(s) in: {folder}")
        self._log(f"Employee: {name}")
        self._log("Initializing OCR engine (first run may take a moment)...")
        self._log("-" * 60)

        # Parse each receipt
        self.generate_btn.configure(state="disabled")
        receipts = []
        for pdf_path in pdf_files:
            self._log(f"\nParsing: {os.path.basename(pdf_path)}")
            result = parse_receipt(pdf_path, log_callback=self._log)
            receipts.append(result)

            if "error" in result:
                self._log(f"  ERROR: {result['error']}")
            else:
                ocr_tag = " [OCR]" if result.get("ocr_used") else ""
                self._log(f"  Date:    {result.get('date', 'N/A')}{ocr_tag}")
                self._log(f"  Vendor:  {result.get('vendor', 'N/A')}")
                self._log(f"  Pre-tax: ${result.get('subtotal', 'N/A')}")
                gst_str = f"${result['gst']:.2f}" if result.get('gst') else "N/A"
                hst_str = f"${result['hst']:.2f}" if result.get('hst') else "N/A"
                self._log(f"  GST:     {gst_str}")
                self._log(f"  HST:     {hst_str}")
                self._log(f"  Total:   ${result.get('total', 'N/A')}")
                self._log(f"  Payment: {result.get('payment_method', 'N/A')}")

        self.generate_btn.configure(state="normal")

        # Filter out errored receipts for the report
        valid_receipts = [r for r in receipts if "error" not in r]

        if not valid_receipts:
            self._log("\nNo receipts could be parsed successfully.")
            messagebox.showwarning("No Data", "Could not extract data from any PDF files.")
            return

        if len(valid_receipts) > 20:
            self._log(f"\nWARNING: {len(valid_receipts)} receipts found but template only has 20 rows. Only first 20 will be included.")

        # Generate Excel report
        self._log("\n" + "-" * 60)
        self._log("Generating Excel report...")

        try:
            output_path = generate_report(name, valid_receipts, template_path, script_dir)
            self._log(f"\nReport saved to:\n{output_path}")
            self._log(f"\n{len(valid_receipts)} expense(s) written successfully.")
            messagebox.showinfo("Success", f"Report generated:\n{output_path}")
        except Exception as e:
            self._log(f"\nERROR generating report: {e}")
            messagebox.showerror("Error", f"Failed to generate report:\n{e}")


def main():
    root = tk.Tk()
    ExpenseApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
