# Email & Invoice Organizer

A small business automation tool built with Python.
Connects to **Gmail and Outlook**, organises your inbox automatically, generates professional **PDF and Excel invoices**, and sends **payment reminders** for overdue invoices — all from the terminal.

---

## Features

| Feature | Description |
|---|---|
| Email organising | Auto-categorises inbox into Invoices, Clients, Suppliers, Important, Spam |
| Gmail labels | Moves emails into organised Gmail labels automatically |
| Invoice generation | Creates professional invoices as PDF and Excel |
| Invoice tracking | Tracks all invoices with status (Unpaid / Paid) |
| Send invoices | Emails invoice PDF + Excel directly to clients |
| Payment reminders | Auto-detects overdue invoices and sends reminder emails |
| Business profile | Saves your business details once — reused on every invoice |

---

## Supported Email Providers

| Provider | Read & Organise | Send Invoices | Send Reminders |
|---|---|---|---|
| Gmail | ✅ | ✅ | ✅ |
| Outlook / Hotmail | ✅ | ✅ | ✅ |

---

## Installation

```bash
git clone https://github.com/Evughe/email-invoice-organizer.git
cd email-invoice-organizer
pip install -r requirements.txt
```

> Requires Python 3.8+

---

## Usage

```bash
python main.py
```

On first run you will be prompted to connect your email account, then a menu appears:

```
  MAIN MENU
  [1] Organise emails
  [2] Create new invoice
  [3] View all invoices
  [4] Mark invoice as paid
  [5] Send payment reminders (overdue)
  [6] Reconnect email account
  [0] Exit
```

---

## Gmail Setup (Important)

Gmail requires an **App Password** — your regular password will not work.

1. Go to myaccount.google.com
2. Security → 2-Step Verification (enable if not already on)
3. Security → App Passwords
4. Select app: Mail → Generate
5. Copy the 16-character password and use it when prompted

---

## Outlook Setup

Use your full Outlook email address and account password.
If you have 2-factor authentication enabled, create an App Password at account.microsoft.com → Security.

---

## Invoice Output

Invoices are saved automatically in organised subfolders:

```
invoices/
├── pdf/
│   ├── INV-0001.pdf
│   └── INV-0002.pdf
└── excel/
    ├── INV-0001.xlsx
    └── INV-0002.xlsx
```

Each invoice includes: business details, client details, line items, tax, discount, total due, notes, and payment/bank details.

---

## Email Categories

The organiser automatically sorts emails into these categories:

| Category | Keywords detected |
|---|---|
| Invoices | invoice, payment, receipt, billing, bill, due |
| Clients | client, project, proposal, quote, contract |
| Suppliers | supplier, vendor, purchase, order, delivery |
| Important | urgent, asap, important, priority, deadline |
| Spam | unsubscribe, newsletter, promotion, deal, offer |
| Other | everything else |

---

## Project Structure

```
email-invoice-organizer/
├── main.py             # main application
├── requirements.txt    # Python dependencies
├── .gitignore          # files excluded from git
├── README.md           # this file
├── invoices/
│   ├── pdf/            # generated PDF invoices
│   └── excel/          # generated Excel invoices
└── data/
    ├── config.json     # your business profile (auto-created)
    └── invoices.json   # invoice records (auto-created)
```

---

## Legal Notice

This tool accesses your email via standard IMAP/SMTP protocols using your own credentials.
No data is sent to any third party. Everything runs locally on your machine.

