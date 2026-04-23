# AI Email Organizer

An intelligent email management and invoicing tool for small businesses.
Uses **rule-based AI scoring** to automatically sort your inbox into categories, generates professional **PDF and Excel invoices**, tracks payments, sends **overdue reminders**, and produces a **visual web dashboard** — all from the terminal.

---

## What's New in v2 (AI Upgrade)

| Feature | v1 | v2 |
|---|---|---|
| Email sorting | Basic keywords | AI scoring with confidence % |
| Categories | 5 basic | Work, Personal, Spam, Finance, Social, Newsletter |
| Priority detection | ❌ | ✅ High / Medium / Low |
| Terminal dashboard | ❌ | ✅ Live stats + bar charts |
| Web dashboard | ❌ | ✅ Visual charts (opens in browser) |
| Email log | ❌ | ✅ Full history saved to JSON |

---

## How the AI Sorting Works

Each email is scored against 6 categories using a weighted keyword engine:

- **Subject line hits** count double (most important signal)
- **Body text hits** count once
- **Sender address patterns** give a strong bonus score
- Each category has a custom weight multiplier
- The highest scoring category wins
- A **confidence %** is shown for every decision

Priority is detected separately using urgency keywords (urgent, asap, deadline, overdue, etc.)

### Categories

| Category | Example signals |
|---|---|
| Work | meeting, deadline, project, contract, client, zoom |
| Personal | hey, family, birthday, party, weekend, friend |
| Finance | invoice, payment, receipt, bank, statement, tax |
| Social | LinkedIn, Twitter, tagged you, new follower |
| Newsletter | digest, subscribe, view in browser, weekly edition |
| Spam | free money, winner, claim your, wire transfer |

---

## Features

- AI email sorting with confidence score and priority level
- Gmail label auto-organisation (moves emails into folders)
- Terminal dashboard — category breakdown, priority stats, top senders
- Web dashboard — pie chart, bar chart, recent emails table, invoice summary
- Professional PDF and Excel invoice generation
- Invoice tracking (Unpaid / Paid)
- Auto overdue payment reminders with PDF attachment
- Email log saved to JSON for history and dashboard

---

## Installation

```bash
git clone https://github.com/Evughe/email-organizer.git
cd email-organizer
pip install -r requirements.txt
```

> Requires Python 3.8+

---

## Usage

```bash
python main.py
```

### Main Menu

```
  [1] Sort emails with AI
  [2] View dashboard (terminal)
  [3] Generate web dashboard
  [4] Create invoice
  [5] View all invoices
  [6] Mark invoice as paid
  [7] Send overdue reminders
  [8] Reconnect email account
  [0] Exit
```

### Web Dashboard

Select option 3 — it generates `dashboard.html` in your project folder.
Open it in any browser to see:
- Category distribution pie chart
- Priority breakdown bar chart
- Recent 20 emails table with category badges
- Invoice summary table

---

## Gmail Setup

Gmail requires an **App Password** — your regular password will not work.

1. Go to myaccount.google.com
2. Security → 2-Step Verification → enable
3. Security → App Passwords → generate for Mail
4. Use the 16-character code as your password when prompted

---

## Project Structure

```
email-organizer/
├── main.py             # main application + AI classifier
├── requirements.txt    # Python dependencies
├── .gitignore          # files excluded from git
├── README.md           # this file
├── dashboard.html      # generated web dashboard (auto-created)
├── invoices/
│   ├── pdf/            # generated PDF invoices
│   └── excel/          # generated Excel invoices
└── data/
    ├── config.json     # business profile (auto-created)
    ├── invoices.json   # invoice records (auto-created)
    └── email_log.json  # email sort history (auto-created)
```

---

## Legal Notice

This tool accesses your email using standard IMAP/SMTP with your own credentials.
No data is sent to any third party. Everything runs locally on your machine.

