"""
Email & Invoice Organizer — Small Business Automation
Supports : Gmail + Outlook
Features : Email organising, Invoice generation (PDF + Excel),
           Auto payment reminders for overdue invoices

Install:
    pip install -r requirements.txt
"""

import os
import sys
import json
import imaplib
import smtplib
import email
import getpass
import re
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime, timedelta
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("❌  Run: pip install openpyxl"); sys.exit(1)

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.units import cm
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                         Paragraph, Spacer)
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.enums import TA_RIGHT, TA_CENTER
except ImportError:
    print("❌  Run: pip install reportlab"); sys.exit(1)


# ── paths ─────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
INVOICES_DIR = BASE_DIR / "invoices"
DATA_DIR = BASE_DIR / "data"
CONFIG_FILE = DATA_DIR / "config.json"
INVOICES_FILE = DATA_DIR / "invoices.json"

for d in [INVOICES_DIR, DATA_DIR,
          INVOICES_DIR / "pdf", INVOICES_DIR / "excel"]:
    d.mkdir(parents=True, exist_ok=True)


# ── config helpers ────────────────────────────────────────────────────────────

def load_config():
    if CONFIG_FILE.exists():
        return json.loads(CONFIG_FILE.read_text())
    return {}

def save_config(cfg):
    CONFIG_FILE.write_text(json.dumps(cfg, indent=2))

def load_invoices():
    if INVOICES_FILE.exists():
        return json.loads(INVOICES_FILE.read_text())
    return []

def save_invoices(invoices):
    INVOICES_FILE.write_text(json.dumps(invoices, indent=2))


# ── provider settings ─────────────────────────────────────────────────────────

PROVIDERS = {
    "gmail": {
        "imap_host": "imap.gmail.com",
        "imap_port": 993,
        "smtp_host": "smtp.gmail.com",
        "smtp_port": 587,
        "note": (
            "Gmail requires an App Password.\n"
            "Go to: myaccount.google.com → Security → "
            "2-Step Verification → App Passwords\n"
            "Generate one for 'Mail' and paste it as your password."
        ),
    },
    "outlook": {
        "imap_host": "outlook.office365.com",
        "imap_port": 993,
        "smtp_host": "smtp.office365.com",
        "smtp_port": 587,
        "note": (
            "Outlook: use your full email and account password.\n"
            "If 2FA is on, create an App Password in your Microsoft account."
        ),
    },
}

EMAIL_CATEGORIES = {
    "Invoices":   ["invoice", "payment", "receipt", "billing", "bill", "due"],
    "Clients":    ["client", "project", "proposal", "quote", "contract"],
    "Suppliers":  ["supplier", "vendor", "purchase", "order", "delivery"],
    "Important":  ["urgent", "asap", "important", "priority", "deadline"],
    "Spam":       ["unsubscribe", "newsletter", "promotion", "deal", "offer"],
}


# ── utilities ─────────────────────────────────────────────────────────────────

def print_banner():
    print("=" * 62)
    print("  EMAIL & INVOICE ORGANIZER  —  Small Business Automation")
    print("=" * 62)

def print_section(title):
    print(f"\n{'─' * 62}\n  {title}\n{'─' * 62}")

def next_invoice_number(invoices):
    if not invoices:
        return "INV-0001"
    nums = []
    for inv in invoices:
        m = re.search(r"\d+", inv.get("invoice_number", "0"))
        if m:
            nums.append(int(m.group()))
    return f"INV-{(max(nums) + 1):04d}"

def fmt_currency(amount, symbol="$"):
    return f"{symbol}{amount:,.2f}"


# ── email connection ──────────────────────────────────────────────────────────

class EmailClient:

    def __init__(self, provider, email_addr, password):
        self.provider = provider
        self.email_addr = email_addr
        self.password = password
        self.cfg = PROVIDERS[provider]
        self.imap = None
        self.smtp = None

    def connect_imap(self):
        try:
            self.imap = imaplib.IMAP4_SSL(
                self.cfg["imap_host"], self.cfg["imap_port"]
            )
            self.imap.login(self.email_addr, self.password)
            print(f"  ✓ Connected to {self.provider.capitalize()} (IMAP)")
            return True
        except Exception as e:
            print(f"  ❌ IMAP connection failed: {e}")
            return False

    def connect_smtp(self):
        try:
            self.smtp = smtplib.SMTP(
                self.cfg["smtp_host"], self.cfg["smtp_port"]
            )
            self.smtp.starttls()
            self.smtp.login(self.email_addr, self.password)
            print(f"  ✓ Connected to {self.provider.capitalize()} (SMTP)")
            return True
        except Exception as e:
            print(f"  ❌ SMTP connection failed: {e}")
            return False

    def disconnect(self):
        try:
            if self.imap:
                self.imap.logout()
            if self.smtp:
                self.smtp.quit()
        except Exception:
            pass


# ── email organizer ───────────────────────────────────────────────────────────

class EmailOrganizer:

    def __init__(self, client: EmailClient):
        self.client = client

    def fetch_emails(self, folder="INBOX", limit=50):
        imap = self.client.imap
        if not imap:
            print("  ❌ Not connected.")
            return []

        imap.select(folder)
        _, data = imap.search(None, "ALL")
        ids = data[0].split()
        ids = ids[-limit:]   # most recent N

        messages = []
        print(f"  Fetching {len(ids)} emails from {folder} …")

        for eid in reversed(ids):
            _, msg_data = imap.fetch(eid, "(RFC822)")
            raw = msg_data[0][1]
            msg = email.message_from_bytes(raw)

            subject = email.header.decode_header(msg["Subject"] or "")[0]
            subject = (subject[0].decode(subject[1] or "utf-8")
                       if isinstance(subject[0], bytes) else subject[0])

            sender  = msg.get("From", "")
            date = msg.get("Date", "")
            body = ""

            if msg.is_multipart():
                for part in msg.walk():
                    if part.get_content_type() == "text/plain":
                        try:
                            body = part.get_payload(decode=True).decode(
                                errors="replace"
                            )
                        except Exception:
                            pass
                        break
            else:
                try:
                    body = msg.get_payload(decode=True).decode(errors="replace")
                except Exception:
                    pass

            messages.append({
                "id":      eid.decode(),
                "subject": subject,
                "from":    sender,
                "date":    date,
                "body":    body[:500],
            })

        return messages

    def categorise(self, messages):
        categorised = {cat: [] for cat in EMAIL_CATEGORIES}
        categorised["Other"] = []

        for msg in messages:
            text = (msg["subject"] + " " + msg["body"]).lower()
            placed = False
            for cat, keywords in EMAIL_CATEGORIES.items():
                if any(kw in text for kw in keywords):
                    categorised[cat].append(msg)
                    placed = True
                    break
            if not placed:
                categorised["Other"].append(msg)

        return categorised

    def create_gmail_label(self, label):
        try:
            self.client.imap.create(label)
        except Exception:
            pass   # label may already exist

    def move_to_label_gmail(self, msg_id, label):
        """Move email to a Gmail label."""
        try:
            self.client.imap.select("INBOX")
            self.create_gmail_label(label)
            self.client.imap.copy(msg_id, label)
            self.client.imap.store(msg_id, "+FLAGS", "\\Deleted")
            self.client.imap.expunge()
        except Exception as e:
            print(f"    ⚠ Could not move email {msg_id}: {e}")

    def display_summary(self, categorised):
        print_section("Email Summary")
        total = sum(len(v) for v in categorised.values())
        print(f"  Total emails fetched: {total}\n")
        for cat, msgs in categorised.items():
            if msgs:
                print(f"  [{cat:12s}]  {len(msgs):3d} email(s)")
                for m in msgs[:3]:
                    subj = (m["subject"] or "(no subject)")[:55]
                    print(f"              • {subj}")
                if len(msgs) > 3:
                    print(f"              … and {len(msgs) - 3} more")

    def auto_organise(self, messages):
        """Categorise and optionally move emails on Gmail."""
        categorised = self.categorise(messages)
        self.display_summary(categorised)

        if self.client.provider == "gmail":
            move = input(
                "\n  Auto-move emails to Gmail labels? [y/N]: "
            ).strip().lower()
            if move == "y":
                moved = 0
                for cat, msgs in categorised.items():
                    for msg in msgs:
                        self.move_to_label_gmail(
                            msg["id"].encode(), f"Organised/{cat}"
                        )
                        moved += 1
                print(f"  ✓ Moved {moved} emails to labels")

        return categorised

    def send_email(self, to, subject, body, attachment_paths=None):
        smtp = self.client.smtp
        if not smtp:
            print("  ❌ SMTP not connected.")
            return False

        msg = MIMEMultipart()
        msg["From"] = self.client.email_addr
        msg["To"] = to
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "plain"))

        if attachment_paths:
            for path in attachment_paths:
                path = Path(path)
                if path.exists():
                    with open(path, "rb") as f:
                        part = MIMEBase("application", "octet-stream")
                        part.set_payload(f.read())
                    encoders.encode_base64(part)
                    part.add_header(
                        "Content-Disposition",
                        f"attachment; filename={path.name}"
                    )
                    msg.attach(part)

        try:
            smtp.sendmail(self.client.email_addr, to, msg.as_string())
            print(f"  ✓ Email sent to {to}")
            return True
        except Exception as e:
            print(f"  ❌ Failed to send email: {e}")
            return False


# ── PDF invoice generator ─────────────────────────────────────────────────────

class PDFInvoiceGenerator:

    def generate(self, invoice, output_path):
        doc = SimpleDocTemplate(str(output_path), pagesize=A4,
                                   topMargin=1.5*cm, bottomMargin=2*cm)
        styles = getSampleStyleSheet()
        story  = []

        # ── colour palette
        dark = colors.HexColor("#1a1a1a")
        accent = colors.HexColor("#2563eb")
        light = colors.HexColor("#f8fafc")
        mid = colors.HexColor("#e2e8f0")

        title_style = ParagraphStyle(
            "Title", parent=styles["Normal"],
            fontSize=28, textColor=accent, fontName="Helvetica-Bold",
            spaceAfter=2
        )
        sub_style = ParagraphStyle(
            "Sub", parent=styles["Normal"],
            fontSize=9, textColor=colors.HexColor("#64748b")
        )
        right_style = ParagraphStyle(
            "Right", parent=styles["Normal"],
            fontSize=9, alignment=TA_RIGHT
        )
        bold_style = ParagraphStyle(
            "Bold", parent=styles["Normal"],
            fontSize=10, fontName="Helvetica-Bold"
        )

        # ── header row
        biz = invoice.get("business", {})
        inv_date = invoice.get("date", datetime.now().strftime("%Y-%m-%d"))
        due_date = invoice.get("due_date", "")

        header_data = [[
            Paragraph(f"INVOICE", title_style),
            Paragraph(
                f"<b>{biz.get('name','Your Business')}</b><br/>"
                f"{biz.get('address','')}<br/>"
                f"{biz.get('email','')}<br/>"
                f"{biz.get('phone','')}",
                right_style
            )
        ]]
        header_tbl = Table(header_data, colWidths=[9*cm, 9*cm])
        header_tbl.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "TOP"),
            ("BOTTOMPADDING", (0,0), (-1,-1), 12),
        ]))
        story.append(header_tbl)
        story.append(Spacer(1, 0.3*cm))

        # ── invoice meta + bill to
        client = invoice.get("client", {})
        meta_data = [[
            Paragraph(
                f"<b>Bill To:</b><br/>"
                f"{client.get('name','')}<br/>"
                f"{client.get('company','')}<br/>"
                f"{client.get('email','')}<br/>"
                f"{client.get('address','')}",
                styles["Normal"]
            ),
            Paragraph(
                f"<b>Invoice #:</b> {invoice.get('invoice_number','')}<br/>"
                f"<b>Date:</b> {inv_date}<br/>"
                f"<b>Due Date:</b> {due_date}<br/>"
                f"<b>Status:</b> {invoice.get('status','Unpaid')}",
                right_style
            )
        ]]
        meta_tbl = Table(meta_data, colWidths=[9*cm, 9*cm])
        meta_tbl.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "TOP"),
            ("BACKGROUND", (0,0), (-1,-1), light),
            ("BOX", (0,0), (-1,-1), 0.5, mid),
            ("PADDING", (0,0), (-1,-1), 10),
        ]))
        story.append(meta_tbl)
        story.append(Spacer(1, 0.5*cm))

        # ── line items table
        currency = invoice.get("currency", "$")
        items = invoice.get("items", [])

        tbl_data = [["Description", "Qty", "Unit Price", "Amount"]]
        for item in items:
            qty = item.get("qty", 1)
            price = item.get("unit_price", 0)
            tbl_data.append([
                item.get("description", ""),
                str(qty),
                fmt_currency(price, currency),
                fmt_currency(qty * price, currency),
            ])

        subtotal = sum(i.get("qty",1) * i.get("unit_price",0) for i in items)
        tax_rate = invoice.get("tax_rate", 0)
        tax_amt = subtotal * tax_rate / 100
        discount = invoice.get("discount", 0)
        total = subtotal + tax_amt - discount

        tbl_data += [
            ["", "", "Subtotal",  fmt_currency(subtotal, currency)],
            ["", "", f"Tax ({tax_rate}%)", fmt_currency(tax_amt, currency)],
            ["", "", "Discount",  fmt_currency(discount, currency)],
            ["", "", "TOTAL DUE", fmt_currency(total, currency)],
        ]

        col_w = [10*cm, 2*cm, 3*cm, 3*cm]
        items_tbl = Table(tbl_data, colWidths=col_w)
        items_tbl.setStyle(TableStyle([
            # Header row
            ("BACKGROUND",    (0,0), (-1,0), accent),
            ("TEXTCOLOR",     (0,0), (-1,0), colors.white),
            ("FONTNAME",      (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE",      (0,0), (-1,0), 10),
            ("ALIGN",         (1,0), (-1,0), "RIGHT"),
            # Body
            ("FONTSIZE",      (0,1), (-1,-5), 9),
            ("ALIGN",         (1,1), (-1,-1), "RIGHT"),
            ("ROWBACKGROUNDS",(0,1), (-1,-5), [colors.white, light]),
            # Summary rows
            ("FONTNAME",      (0,-1), (-1,-1), "Helvetica-Bold"),
            ("FONTSIZE",      (0,-1), (-1,-1), 11),
            ("TEXTCOLOR",     (2,-1), (-1,-1), accent),
            ("LINEABOVE",     (2,-1), (-1,-1), 1, accent),
            # Grid
            ("GRID",          (0,0), (-1,-5), 0.3, mid),
            ("PADDING",       (0,0), (-1,-1), 7),
        ]))
        story.append(items_tbl)
        story.append(Spacer(1, 0.7*cm))

        # ── notes
        notes = invoice.get("notes", "")
        if notes:
            story.append(Paragraph("<b>Notes:</b>", bold_style))
            story.append(Paragraph(notes, styles["Normal"]))
            story.append(Spacer(1, 0.3*cm))

        # ── bank details
        bank = invoice.get("bank_details", "")
        if bank:
            story.append(Paragraph("<b>Payment Details:</b>", bold_style))
            story.append(Paragraph(bank.replace("\n", "<br/>"), styles["Normal"]))

        doc.build(story)
        return output_path


# ── Excel invoice generator ───────────────────────────────────────────────────

class ExcelInvoiceGenerator:

    def generate(self, invoice, output_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Invoice"

        ws.column_dimensions["A"].width = 42
        ws.column_dimensions["B"].width = 8
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 14

        accent_fill = PatternFill("solid", fgColor="2563EB")
        light_fill = PatternFill("solid", fgColor="F8FAFC")
        mid_fill = PatternFill("solid", fgColor="E2E8F0")
        white_fill = PatternFill("solid", fgColor="FFFFFF")

        thin = Side(style="thin", color="E2E8F0")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        def cell(row, col, value="", bold=False, size=10, color="1a1a1a",
                 fill=None, align="left", num_fmt=None):
            c = ws.cell(row=row, column=col, value=value)
            c.font = Font(bold=bold, size=size,
                               color=color.replace("#",""),
                               name="Calibri")
            c.alignment = Alignment(horizontal=align, vertical="center",
                                    wrap_text=True)
            if fill:
                c.fill = fill
            if num_fmt:
                c.number_format = num_fmt
            c.border = border
            return c

        biz = invoice.get("business", {})
        client = invoice.get("client", {})
        items = invoice.get("items", [])
        currency = invoice.get("currency", "$")

        # Row 1 — title
        ws.row_dimensions[1].height = 40
        c = cell(1, 1, "INVOICE", bold=True, size=22,
                 color="FFFFFF", fill=accent_fill, align="left")
        ws.merge_cells("A1:D1")

        # Row 2-5 — business info
        for i, line in enumerate([
            biz.get("name","Your Business"),
            biz.get("address",""),
            biz.get("email",""),
            biz.get("phone",""),
        ], start=2):
            cell(i, 1, line, size=9, fill=light_fill)
            ws.merge_cells(f"A{i}:D{i}")

        ws.row_dimensions[2].height = 16
        cell(2, 1, biz.get("name",""), bold=True, size=12, fill=light_fill)

        # Row 7 — Bill To header
        ws.row_dimensions[7].height = 20
        cell(7, 1, "BILL TO", bold=True, size=9,
             color="FFFFFF", fill=accent_fill)
        cell(7, 3, "INVOICE DETAILS", bold=True, size=9,
             color="FFFFFF", fill=accent_fill, align="center")
        cell(7, 4, "", fill=accent_fill)

        rows_info = [
            (client.get("name",""),    "Invoice #",  invoice.get("invoice_number","")),
            (client.get("company",""), "Date",       invoice.get("date","")),
            (client.get("email",""),   "Due Date",   invoice.get("due_date","")),
            (client.get("address",""), "Status",     invoice.get("status","Unpaid")),
        ]
        for i, (left, key, val) in enumerate(rows_info, start=8):
            cell(i, 1, left, size=9, fill=white_fill)
            ws.merge_cells(f"A{i}:B{i}")
            cell(i, 3, key,  bold=True, size=9, fill=light_fill, align="right")
            cell(i, 4, val,  size=9, fill=white_fill)

        # Row 13 — items header
        ROW = 13
        ws.row_dimensions[ROW].height = 20
        for col, hdr in enumerate(["Description","Qty","Unit Price","Amount"], 1):
            cell(ROW, col, hdr, bold=True, size=10,
                 color="FFFFFF", fill=accent_fill,
                 align="right" if col > 1 else "left")

        # Line items
        for i, item in enumerate(items):
            r = ROW + 1 + i
            qty = item.get("qty", 1)
            up = item.get("unit_price", 0)
            bg = white_fill if i % 2 == 0 else light_fill
            ws.row_dimensions[r].height = 18
            cell(r, 1, item.get("description",""), fill=bg)
            cell(r, 2, qty,    fill=bg, align="right")
            cell(r, 3, up,     fill=bg, align="right", num_fmt=f'"{currency}"#,##0.00')
            cell(r, 4, qty*up, fill=bg, align="right", num_fmt=f'"{currency}"#,##0.00')

        # Summary
        subtotal = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
        tax_rate = invoice.get("tax_rate", 0)
        tax_amt = subtotal * tax_rate / 100
        discount = invoice.get("discount", 0)
        total = subtotal + tax_amt - discount

        SR = ROW + len(items) + 2
        for label, val, bold in [
            ("Subtotal",          subtotal, False),
            (f"Tax ({tax_rate}%)", tax_amt, False),
            ("Discount",          discount, False),
            ("TOTAL DUE",         total,    True),
        ]:
            ws.row_dimensions[SR].height = 22 if bold else 18
            cell(SR, 3, label, bold=bold, size=10 if bold else 9,
                 fill=mid_fill, align="right")
            cell(SR, 4, val, bold=bold,
                 size=11 if bold else 9,
                 color="2563EB" if bold else "1a1a1a",
                 fill=mid_fill, align="right",
                 num_fmt=f'"{currency}"#,##0.00')
            SR += 1

        # Notes + bank
        SR += 1
        notes = invoice.get("notes","")
        if notes:
            cell(SR, 1, "Notes:", bold=True)
            SR += 1
            cell(SR, 1, notes, size=9)
            ws.merge_cells(f"A{SR}:D{SR}")
            SR += 1

        bank = invoice.get("bank_details","")
        if bank:
            cell(SR, 1, "Payment Details:", bold=True)
            SR += 1
            cell(SR, 1, bank, size=9)
            ws.merge_cells(f"A{SR}:D{SR}")

        wb.save(output_path)
        return output_path


# ── invoice manager ───────────────────────────────────────────────────────────

class InvoiceManager:

    def __init__(self, email_client: EmailClient = None):
        self.email_client = email_client
        self.pdf_gen = PDFInvoiceGenerator()
        self.excel_gen = ExcelInvoiceGenerator()
        self.organizer = EmailOrganizer(email_client) if email_client else None
        self.invoices = load_invoices()
        self.config = load_config()

    def _get_business_info(self):
        cfg = self.config.get("business", {})
        if cfg:
            return cfg
        print("\n  Enter your business details (saved for future use):")
        cfg = {
            "name":    input("  Business name  : ").strip(),
            "address": input("  Address        : ").strip(),
            "email":   input("  Email          : ").strip(),
            "phone":   input("  Phone          : ").strip(),
        }
        self.config["business"] = cfg
        save_config(self.config)
        return cfg

    def create_invoice(self):
        print_section("Create New Invoice")

        business = self._get_business_info()

        print("\n  Client details:")
        client = {
            "name":    input("  Client name    : ").strip(),
            "company": input("  Company        : ").strip(),
            "email":   input("  Client email   : ").strip(),
            "address": input("  Client address : ").strip(),
        }

        inv_date = datetime.now().strftime("%Y-%m-%d")
        days = input("  Payment due in how many days? [default 30]: ").strip()
        days = int(days) if days.isdigit() else 30
        due_date = (datetime.now() + timedelta(days=days)).strftime("%Y-%m-%d")
        currency = input("  Currency symbol [default $]: ").strip() or "$"

        print("\n  Add line items (press Enter with blank description to finish):")
        items = []
        while True:
            desc = input(f"  Item {len(items)+1} description : ").strip()
            if not desc:
                break
            qty = input("    Quantity      : ").strip()
            price = input("    Unit price    : ").strip()
            try:
                items.append({
                    "description": desc,
                    "qty":         float(qty),
                    "unit_price":  float(price),
                })
            except ValueError:
                print("    ⚠ Invalid qty/price — skipping item")

        if not items:
            print("  ❌ No items added. Invoice cancelled.")
            return

        tax_rate = input("  Tax rate % [default 0]: ").strip()
        discount = input("  Discount amount [default 0]: ").strip()
        notes = input("  Notes / payment terms      : ").strip()
        bank = input("  Bank/payment details       : ").strip()

        inv_number = next_invoice_number(self.invoices)

        invoice = {
            "invoice_number": inv_number,
            "date":           inv_date,
            "due_date":       due_date,
            "status":         "Unpaid",
            "currency":       currency,
            "business":       business,
            "client":         client,
            "items":          items,
            "tax_rate":       float(tax_rate) if tax_rate else 0,
            "discount":       float(discount) if discount else 0,
            "notes":          notes,
            "bank_details":   bank,
        }

        # Generate files
        pdf_path = INVOICES_DIR / "pdf"   / f"{inv_number}.pdf"
        excel_path = INVOICES_DIR / "excel" / f"{inv_number}.xlsx"

        print(f"\n  Generating {inv_number} …")
        self.pdf_gen.generate(invoice, pdf_path)
        self.excel_gen.generate(invoice, excel_path)
        print(f"  ✓ PDF   → {pdf_path}")
        print(f"  ✓ Excel → {excel_path}")

        # Save to records
        invoice["pdf_path"] = str(pdf_path)
        invoice["excel_path"] = str(excel_path)
        self.invoices.append(invoice)
        save_invoices(self.invoices)

        # Send by email?
        if client.get("email") and self.organizer:
            send = input(
                f"\n  Send invoice to {client['email']}? [y/N]: "
            ).strip().lower()
            if send == "y":
                subtotal = sum(i["qty"]*i["unit_price"] for i in items)
                tax_amt = subtotal * invoice["tax_rate"] / 100
                total = subtotal + tax_amt - invoice["discount"]
                body = (
                    f"Dear {client['name']},\n\n"
                    f"Please find attached invoice {inv_number} "
                    f"for {fmt_currency(total, currency)}.\n"
                    f"Due date: {due_date}\n\n"
                    f"{notes}\n\n"
                    f"Best regards,\n{business['name']}"
                )
                self.organizer.send_email(
                    to=client["email"],
                    subject=f"Invoice {inv_number} from {business['name']}",
                    body=body,
                    attachment_paths=[pdf_path, excel_path],
                )

        print(f"\n  ✅ Invoice {inv_number} created successfully!")
        return invoice

    def list_invoices(self):
        print_section("All Invoices")
        if not self.invoices:
            print("  No invoices yet.")
            return

        print(f"  {'#':<12} {'Client':<20} {'Date':<12} {'Due':<12} {'Total':<12} Status")
        print("  " + "─" * 72)
        for inv in self.invoices:
            items = inv.get("items", [])
            subtotal = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
            tax = subtotal * inv.get("tax_rate",0) / 100
            total = subtotal + tax - inv.get("discount",0)
            cur = inv.get("currency","$")
            print(
                f"  {inv['invoice_number']:<12} "
                f"{inv['client'].get('name','')[:18]:<20} "
                f"{inv['date']:<12} "
                f"{inv['due_date']:<12} "
                f"{fmt_currency(total,cur):<12} "
                f"{inv.get('status','Unpaid')}"
            )

    def mark_paid(self):
        print_section("Mark Invoice as Paid")
        self.list_invoices()
        num = input("\n  Enter invoice number to mark paid: ").strip().upper()
        for inv in self.invoices:
            if inv["invoice_number"] == num:
                inv["status"] = "Paid"
                inv["paid_date"] = datetime.now().strftime("%Y-%m-%d")
                save_invoices(self.invoices)
                print(f"  ✓ {num} marked as Paid")
                return
        print(f"  ❌ Invoice {num} not found")

    def send_reminders(self):
        print_section("Payment Reminders")
        if not self.organizer:
            print("  ❌ Email not connected — can't send reminders.")
            return

        today = datetime.now().date()
        overdue = []
        for inv in self.invoices:
            if inv.get("status") == "Paid":
                continue
            try:
                due = datetime.strptime(inv["due_date"], "%Y-%m-%d").date()
                if due < today:
                    days_late = (today - due).days
                    overdue.append((inv, days_late))
            except Exception:
                pass

        if not overdue:
            print("  ✓ No overdue invoices. All good!")
            return

        print(f"  Found {len(overdue)} overdue invoice(s):\n")
        biz = self._get_business_info()

        for inv, days_late in overdue:
            client = inv.get("client", {})
            to = client.get("email","")
            num = inv["invoice_number"]
            items = inv.get("items",[])
            sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
            tax = sub * inv.get("tax_rate",0) / 100
            total = sub + tax - inv.get("discount",0)
            cur = inv.get("currency","$")

            print(f"  {num} — {client.get('name','')} — "
                  f"{fmt_currency(total,cur)} — {days_late} days overdue")

            if not to:
                print("    ⚠ No email on file — skipping")
                continue

            send = input(f"    Send reminder to {to}? [y/N]: ").strip().lower()
            if send != "y":
                continue

            body = (
                f"Dear {client.get('name','')},\n\n"
                f"This is a friendly reminder that invoice {num} "
                f"for {fmt_currency(total, cur)} was due on {inv['due_date']} "
                f"and is now {days_late} day(s) overdue.\n\n"
                f"Please arrange payment at your earliest convenience.\n\n"
                f"Best regards,\n{biz.get('name','')}"
            )
            self.organizer.send_email(
                to=to,
                subject=f"Payment Reminder — Invoice {num} Overdue",
                body=body,
                attachment_paths=[inv.get("pdf_path")],
            )
            inv["last_reminder"] = datetime.now().strftime("%Y-%m-%d")

        save_invoices(self.invoices)


# ── account setup ─────────────────────────────────────────────────────────────

def setup_email_account():
    print_section("Email Account Setup")
    print("  [1] Gmail")
    print("  [2] Outlook / Hotmail")
    print("  [3] Skip (invoice-only mode)")

    choice = input("\n  Choose provider: ").strip()
    if choice == "3":
        return None

    provider = "gmail" if choice == "1" else "outlook"
    cfg = PROVIDERS[provider]
    print(f"\n  {cfg['note']}\n")

    addr = input("  Email address : ").strip()
    pwd = getpass.getpass("  Password/Token: ")

    client = EmailClient(provider, addr, pwd)
    imap_ok = client.connect_imap()
    smtp_ok = client.connect_smtp()

    if not imap_ok or not smtp_ok:
        print("  ⚠ Continuing in invoice-only mode")
        return None

    return client


# ── main menu ─────────────────────────────────────────────────────────────────

def main():
    print_banner()

    client = setup_email_account()
    manager = InvoiceManager(email_client=client)

    while True:
        print("\n" + "=" * 62)
        print("  MAIN MENU")
        print("  [1] Organise emails")
        print("  [2] Create new invoice")
        print("  [3] View all invoices")
        print("  [4] Mark invoice as paid")
        print("  [5] Send payment reminders (overdue)")
        print("  [6] Reconnect email account")
        print("  [0] Exit")
        print("=" * 62)

        choice = input("\n  Choose option: ").strip()

        if choice == "1":
            if not client:
                print("  ❌ No email account connected.")
                continue
            org = EmailOrganizer(client)
            if org.client.connect_imap():
                msgs = org.fetch_emails(limit=50)
                org.auto_organise(msgs)

        elif choice == "2":
            manager.create_invoice()

        elif choice == "3":
            manager.list_invoices()

        elif choice == "4":
            manager.mark_paid()

        elif choice == "5":
            manager.send_reminders()

        elif choice == "6":
            if client:
                client.disconnect()
            client = setup_email_account()
            manager = InvoiceManager(email_client=client)

        elif choice == "0":
            if client:
                client.disconnect()
            print("\n  Goodbye!\n")
            break

        else:
            print("  Invalid option.")


if __name__ == "__main__":
    main()

