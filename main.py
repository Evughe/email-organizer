"""
AI Email Organizer — Smart Sorting + Invoice Manager
Categorises: Work, Personal, Spam, Finance, Social, Newsletter
Method:      Rule-based keyword scoring
Dashboard:   Terminal stats + web dashboard (dashboard.html)

Install:
    pip install -r requirements.txt
"""

import os
import sys
import json
import imaplib
import smtplib
import email
import email.header
import getpass
import re
from datetime import datetime, timedelta
from pathlib import Path
from collections import Counter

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
    from reportlab.lib.enums import TA_RIGHT
except ImportError:
    print("❌  Run: pip install reportlab"); sys.exit(1)


# ── paths ─────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
INVOICES_DIR = BASE_DIR / "invoices"
DATA_DIR = BASE_DIR / "data"
CONFIG_FILE = DATA_DIR / "config.json"
INVOICES_FILE = DATA_DIR / "invoices.json"
EMAIL_LOG = DATA_DIR / "email_log.json"

for d in [INVOICES_DIR / "pdf", INVOICES_DIR / "excel", DATA_DIR]:
    d.mkdir(parents=True, exist_ok=True)


# ── config / invoice / log helpers ────────────────────────────────────────────

def load_config():
    if CONFIG_FILE.exists():
        try:
            content = CONFIG_FILE.read_text(encoding="utf-8").strip()
            if not content:
                return {}
            return json.loads(content)
        except (json.JSONDecodeError, Exception):
            return {}
    return {}


def save_config(cfg):
    CONFIG_FILE.write_text(json.dumps(cfg, indent=2), encoding="utf-8")


def load_invoices():
    if INVOICES_FILE.exists():
        try:
            content = INVOICES_FILE.read_text(encoding="utf-8").strip()
            if not content:
                return []
            return json.loads(content)
        except (json.JSONDecodeError, Exception):
            print("  ⚠ Invoice file was corrupted — resetting it.")
            return []
    return []


def save_invoices(data):
    INVOICES_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def load_email_log():
    if EMAIL_LOG.exists():
        try:
            content = EMAIL_LOG.read_text(encoding="utf-8").strip()
            if not content:
                return []
            return json.loads(content)
        except (json.JSONDecodeError, Exception):
            print("  ⚠ Email log was corrupted — resetting it.")
            return []
    return []


def save_email_log(log):
    EMAIL_LOG.write_text(
        json.dumps(log, indent=2, ensure_ascii=False), encoding="utf-8"
    )


# ── AI classifier ─────────────────────────────────────────────────────────────

CATEGORY_RULES = {
    "Spam": {
        "weight": 1.5,
        "keywords": [
            "unsubscribe", "click here", "limited offer", "act now",
            "free money", "winner", "congratulations", "claim your",
            "you have been selected", "make money", "earn from home",
            "100% free", "risk free", "no obligation", "opt out",
            "bulk email", "mlm", "multi level", "lottery", "prize",
            "nigerian", "inheritance", "wire transfer", "dear friend",
            "secret shopper", "work from home", "extra income",
        ],
        "sender_patterns": [
            r"noreply@", r"no-reply@", r"donotreply@",
            r"promo@", r"deals@", r"offers@", r"newsletter@",
        ],
    },
    "Newsletter": {
        "weight": 1.2,
        "keywords": [
            "newsletter", "weekly digest", "monthly update", "subscribe",
            "view in browser", "email preferences", "manage subscription",
            "digest", "roundup", "edition", "issue #",
            "this week in", "top stories", "curated for you",
        ],
        "sender_patterns": [
            r"news@", r"updates@", r"digest@", r"info@", r"hello@",
        ],
    },
    "Finance": {
        "weight": 1.3,
        "keywords": [
            "invoice", "payment", "receipt", "transaction", "bank",
            "account statement", "billing", "due date", "amount due",
            "credit card", "debit", "transfer", "refund", "paypal",
            "stripe", "balance", "statement", "tax", "vat", "salary",
            "payslip", "overdue", "reminder", "purchase", "order",
            "subscription charge", "renewal", "quote", "estimate",
        ],
        "sender_patterns": [
            r"billing@", r"payments@", r"accounts@", r"finance@",
            r"paypal\.com", r"stripe\.com", r"quickbooks",
        ],
    },
    "Social": {
        "weight": 1.1,
        "keywords": [
            "linkedin", "twitter", "facebook", "instagram", "tiktok",
            "mentioned you", "tagged you", "sent you a message",
            "friend request", "connection request", "commented on",
            "liked your", "started following", "new follower",
            "joined your", "invitation to connect", "people you may know",
        ],
        "sender_patterns": [
            r"linkedin\.com", r"twitter\.com", r"facebook\.com",
            r"instagram\.com", r"tiktok\.com", r"notification@",
        ],
    },
    "Work": {
        "weight": 1.4,
        "keywords": [
            "meeting", "call scheduled", "project update", "deadline",
            "proposal", "contract", "client", "report", "deliverable",
            "attached", "please find", "as discussed", "follow up",
            "action required", "urgent", "asap", "task", "milestone",
            "sprint", "standup", "review", "approval", "sign off",
            "onboarding", "interview", "job offer", "salary", "hr",
            "team", "colleague", "manager", "department", "office",
            "zoom", "teams meeting", "google meet", "calendar invite",
        ],
        "sender_patterns": [
            r"@(?!gmail|yahoo|hotmail|outlook)[a-z0-9\-]+\.(com|io|co|org|ng)",
        ],
    },
    "Personal": {
        "weight": 1.0,
        "keywords": [
            "hey", "hi there", "hope you", "how are you", "catch up",
            "family", "birthday", "wedding", "party", "dinner",
            "weekend", "vacation", "holiday", "miss you", "love you",
            "kids", "school", "mum", "dad", "brother", "sister",
            "friend", "hang out", "see you soon", "get together",
        ],
        "sender_patterns": [
            r"@gmail\.com", r"@yahoo\.com",
            r"@hotmail\.com", r"@icloud\.com",
        ],
    },
}

PRIORITY_RULES = {
    "High": [
        "urgent", "asap", "immediately", "action required",
        "overdue", "deadline today", "critical", "important",
        "time sensitive", "respond by", "expires today",
    ],
    "Medium": [
        "follow up", "reminder", "please review", "approval needed",
        "response requested", "by end of week", "by friday",
    ],
    "Low": [],
}


class AIEmailClassifier:

    def classify(self, subject, sender, body):
        text = f"{subject} {body}".lower()
        sender_lower = sender.lower()
        scores = {}

        for cat, rules in CATEGORY_RULES.items():
            score = 0
            weight = rules["weight"]
            for kw in rules["keywords"]:
                if kw in subject.lower():
                    score += 2 * weight
                elif kw in text:
                    score += 1 * weight
            for pattern in rules.get("sender_patterns", []):
                if re.search(pattern, sender_lower):
                    score += 3 * weight
                    break
            scores[cat] = round(score, 2)

        if not any(scores.values()):
            return "Personal", 50, "Low"

        total = sum(scores.values())
        winner = max(scores, key=scores.get)
        top_score = scores[winner]
        confidence = min(99, int((top_score / total) * 100)) if total > 0 else 50

        priority = "Low"
        for level, keywords in PRIORITY_RULES.items():
            if any(kw in text for kw in keywords):
                priority = level
                break

        return winner, confidence, priority


# ── provider settings ─────────────────────────────────────────────────────────

PROVIDERS = {
    "gmail": {
        "imap_host": "imap.gmail.com",  "imap_port": 993,
        "smtp_host": "smtp.gmail.com",  "smtp_port": 587,
        "note": (
            "Gmail needs an App Password.\n"
            "  myaccount.google.com → Security → "
            "2-Step Verification → App Passwords"
        ),
    },
    "outlook": {
        "imap_host": "outlook.office365.com", "imap_port": 993,
        "smtp_host": "smtp.office365.com",    "smtp_port": 587,
        "note": "Use your full Outlook email and account password.",
    },
}


# ── email helpers ─────────────────────────────────────────────────────────────

def decode_header_value(value):
    if not value:
        return ""
    parts = email.header.decode_header(value)
    decoded = []
    for part, enc in parts:
        if isinstance(part, bytes):
            decoded.append(part.decode(enc or "utf-8", errors="replace"))
        else:
            decoded.append(str(part))
    return " ".join(decoded)


def get_body(msg):
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/plain":
                try:
                    body = part.get_payload(decode=True).decode(errors="replace")
                    break
                except Exception:
                    pass
    else:
        try:
            body = msg.get_payload(decode=True).decode(errors="replace")
        except Exception:
            pass
    return body[:1000]


# ── terminal display helpers ──────────────────────────────────────────────────

CATEGORY_ICONS = {
    "Work": "WORK", "Personal": "PERS", "Spam": "SPAM",
    "Finance": "FIN ", "Social": "SOC ", "Newsletter": "NEWS",
}

CATEGORY_COLORS = {
    "Work": "blue", "Personal": "green", "Spam": "red",
    "Finance": "yellow", "Social": "purple", "Newsletter": "gray",
}

PRIORITY_ICONS = {"High": "[!!!]", "Medium": "[!] ", "Low": "     "}


def print_banner():
    print("=" * 64)
    print("  AI EMAIL ORGANIZER  —  Smart Sorting + Invoice Manager")
    print("=" * 64)


def print_section(title):
    print(f"\n{'─'*64}\n  {title}\n{'─'*64}")


def bar(value, total, width=20):
    if total == 0:
        return "─" * width
    filled = int((value / total) * width)
    return "█" * filled + "░" * (width - filled)


def fmt_currency(amount, symbol="$"):
    return f"{symbol}{amount:,.2f}"


# ── terminal dashboard ────────────────────────────────────────────────────────

def show_terminal_dashboard(email_log, invoices):
    print_section("DASHBOARD")

    if not email_log:
        print("  No emails processed yet. Run option [1] first.")
    else:
        total = len(email_log)
        cat_counts = Counter(e["category"] for e in email_log)
        pri_counts = Counter(e.get("priority", "Low") for e in email_log)
        today = datetime.now().strftime("%Y-%m-%d")
        today_ct = sum(1 for e in email_log
                         if e.get("date", "").startswith(today))

        print(f"\n  Total emails processed : {total}")
        print(f"  Processed today        : {today_ct}")

        print(f"\n  -- Category Breakdown --")
        for cat in ["Work","Personal","Finance","Social","Newsletter","Spam"]:
            n = cat_counts.get(cat, 0)
            pct = int(n / total * 100) if total else 0
            tag = f"[{CATEGORY_ICONS.get(cat, cat[:4])}]"
            print(f"  {tag} {cat:<12} {bar(n, total, 22)} {n:>4}  ({pct}%)")

        print(f"\n  -- Priority Breakdown --")
        for pri in ["High", "Medium", "Low"]:
            n = pri_counts.get(pri, 0)
            pct = int(n / total * 100) if total else 0
            print(f"  {PRIORITY_ICONS[pri]} {pri:<8} {bar(n, total, 22)} {n:>4}  ({pct}%)")

        sender_counts = Counter(
            e.get("sender", "").split("<")[-1].strip(">")
            for e in email_log
        )
        print(f"\n  -- Top 5 Senders --")
        for sender, count in sender_counts.most_common(5):
            print(f"  @ {sender[:50]:<50} {count:>3}")

    if invoices:
        unpaid = [i for i in invoices if i.get("status") != "Paid"]
        paid = [i for i in invoices if i.get("status") == "Paid"]
        overdue = []
        today_d = datetime.now().date()
        for inv in unpaid:
            try:
                due = datetime.strptime(inv["due_date"], "%Y-%m-%d").date()
                if due < today_d:
                    overdue.append(inv)
            except Exception:
                pass

        def total_val(lst):
            t = 0
            for inv in lst:
                items = inv.get("items", [])
                sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
                tax = sub * inv.get("tax_rate", 0) / 100
                t += sub + tax - inv.get("discount", 0)
            return t

        print(f"\n  -- Invoice Summary --")
        print(f"  Total    : {len(invoices)}")
        print(f"  Paid     : {len(paid)}   ({fmt_currency(total_val(paid))})")
        print(f"  Unpaid   : {len(unpaid)}   ({fmt_currency(total_val(unpaid))})")
        print(f"  Overdue  : {len(overdue)}   ({fmt_currency(total_val(overdue))})")


# ── web dashboard generator ───────────────────────────────────────────────────

def generate_web_dashboard(email_log, invoices):
    total = len(email_log)
    cat_counts = Counter(e["category"] for e in email_log)
    pri_counts = Counter(e.get("priority", "Low") for e in email_log)

    cat_css = {
        "Work": "#2563eb", "Personal": "#16a34a", "Spam": "#dc2626",
        "Finance": "#ca8a04", "Social": "#9333ea", "Newsletter": "#6b7280",
    }

    # Recent emails table rows
    rows = ""
    for e in (email_log[-20:][::-1]):
        cat = e.get("category", "—")
        pri = e.get("priority", "Low")
        color = cat_css.get(cat, "#6b7280")
        pri_color = {"High": "#dc2626", "Medium": "#ca8a04", "Low": "#6b7280"}[pri]
        subj = e.get("subject", "(no subject)")
        # strip non-ASCII for safe HTML embedding
        subj_safe = subj.encode("ascii", "replace").decode()
        sender = e.get("sender", "")
        rows += f"""
        <tr>
          <td>{e.get('date','')[:16]}</td>
          <td style="max-width:260px;overflow:hidden;text-overflow:ellipsis;
              white-space:nowrap" title="{subj_safe}">{subj_safe[:55]}</td>
          <td style="max-width:160px;overflow:hidden;text-overflow:ellipsis;
              white-space:nowrap">{sender[:30]}</td>
          <td><span style="background:{color};color:#fff;padding:2px 10px;
              border-radius:20px;font-size:12px">{cat}</span></td>
          <td><span style="color:{pri_color};font-weight:600">{pri}</span></td>
          <td>{e.get('confidence', 0)}%</td>
        </tr>"""

    # Invoice rows
    inv_rows = ""
    for inv in invoices[-10:][::-1]:
        items = inv.get("items", [])
        sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
        tax = sub * inv.get("tax_rate", 0) / 100
        total_v = sub + tax - inv.get("discount", 0)
        status = inv.get("status", "Unpaid")
        s_color = "#16a34a" if status == "Paid" else "#dc2626"
        inv_rows += f"""
        <tr>
          <td>{inv.get('invoice_number','')}</td>
          <td>{inv.get('client',{}).get('name','')}</td>
          <td>{inv.get('date','')}</td>
          <td>{inv.get('due_date','')}</td>
          <td>{fmt_currency(total_v, inv.get('currency','$'))}</td>
          <td><span style="color:{s_color};font-weight:600">{status}</span></td>
        </tr>"""

    cat_labels = list(cat_counts.keys()) or ["No data"]
    cat_values = list(cat_counts.values()) or [0]
    chart_cols = [cat_css.get(c, "#6b7280") for c in cat_labels]
    pri_labels = ["High", "Medium", "Low"]
    pri_values = [pri_counts.get(p, 0) for p in pri_labels]
    pri_css = ["#dc2626", "#ca8a04", "#6b7280"]
    now = datetime.now().strftime("%Y-%m-%d %H:%M")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>AI Email Organizer Dashboard</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;
      background:#f1f5f9;color:#1e293b;min-height:100vh}}
header{{background:#1e293b;color:#fff;padding:1.25rem 2rem;
        display:flex;align-items:center;justify-content:space-between;
        flex-wrap:wrap;gap:0.5rem}}
header h1{{font-size:1.15rem;font-weight:600}}
header span{{font-size:0.78rem;opacity:0.5}}
.container{{max-width:1280px;margin:0 auto;padding:2rem 1.5rem}}
.stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(155px,1fr));
        gap:12px;margin-bottom:1.75rem}}
.stat{{background:#fff;border-radius:10px;padding:1rem 1.25rem;
       border:0.5px solid #e2e8f0}}
.stat .label{{font-size:0.7rem;color:#94a3b8;text-transform:uppercase;
              letter-spacing:0.05em;margin-bottom:6px}}
.stat .value{{font-size:1.75rem;font-weight:700}}
.stat .sub{{font-size:0.72rem;color:#94a3b8;margin-top:3px}}
.grid2{{display:grid;grid-template-columns:1fr 1fr;gap:1.5rem;
        margin-bottom:1.5rem}}
@media(max-width:680px){{.grid2{{grid-template-columns:1fr}}}}
.card{{background:#fff;border-radius:12px;padding:1.5rem;
       border:0.5px solid #e2e8f0;margin-bottom:1.5rem}}
.card h2{{font-size:0.78rem;font-weight:600;color:#64748b;
          text-transform:uppercase;letter-spacing:0.05em;margin-bottom:1rem}}
.chart-wrap{{position:relative;height:230px}}
table{{width:100%;border-collapse:collapse;font-size:0.82rem}}
thead th{{text-align:left;padding:0.6rem 0.75rem;font-size:0.7rem;
          font-weight:600;color:#94a3b8;text-transform:uppercase;
          letter-spacing:0.04em;border-bottom:1px solid #f1f5f9}}
tbody tr{{border-bottom:0.5px solid #f8fafc}}
tbody tr:hover{{background:#f8fafc}}
tbody td{{padding:0.6rem 0.75rem;color:#334155}}
.foot{{font-size:0.72rem;color:#94a3b8;text-align:right;
       padding:1rem 0 2rem}}
</style>
</head>
<body>
<header>
  <h1>AI Email Organizer &mdash; Dashboard</h1>
  <span>Updated: {now}</span>
</header>
<div class="container">

  <div class="stats">
    <div class="stat">
      <div class="label">Emails sorted</div>
      <div class="value">{total}</div>
      <div class="sub">all time</div>
    </div>
    <div class="stat">
      <div class="label">Work</div>
      <div class="value">{cat_counts.get('Work',0)}</div>
      <div class="sub">{int(cat_counts.get('Work',0)/total*100) if total else 0}%</div>
    </div>
    <div class="stat">
      <div class="label">Spam blocked</div>
      <div class="value">{cat_counts.get('Spam',0)}</div>
      <div class="sub">{int(cat_counts.get('Spam',0)/total*100) if total else 0}%</div>
    </div>
    <div class="stat">
      <div class="label">High priority</div>
      <div class="value">{pri_counts.get('High',0)}</div>
      <div class="sub">need attention</div>
    </div>
    <div class="stat">
      <div class="label">Invoices</div>
      <div class="value">{len(invoices)}</div>
      <div class="sub">{sum(1 for i in invoices if i.get('status')!='Paid')} unpaid</div>
    </div>
  </div>

  <div class="grid2">
    <div class="card">
      <h2>Category Distribution</h2>
      <div class="chart-wrap"><canvas id="catChart"></canvas></div>
    </div>
    <div class="card">
      <h2>Priority Breakdown</h2>
      <div class="chart-wrap"><canvas id="priChart"></canvas></div>
    </div>
  </div>

  <div class="card">
    <h2>Recent Emails (last 20)</h2>
    <div style="overflow-x:auto">
    <table>
      <thead><tr>
        <th>Date</th><th>Subject</th><th>From</th>
        <th>Category</th><th>Priority</th><th>Confidence</th>
      </tr></thead>
      <tbody>{rows or '<tr><td colspan="6" style="text-align:center;padding:2rem;color:#94a3b8">No emails sorted yet — run option 1 first</td></tr>'}</tbody>
    </table>
    </div>
  </div>

  <div class="card">
    <h2>Invoices</h2>
    <div style="overflow-x:auto">
    <table>
      <thead><tr>
        <th>Invoice #</th><th>Client</th><th>Date</th>
        <th>Due</th><th>Amount</th><th>Status</th>
      </tr></thead>
      <tbody>{inv_rows or '<tr><td colspan="6" style="text-align:center;padding:2rem;color:#94a3b8">No invoices yet</td></tr>'}</tbody>
    </table>
    </div>
  </div>

  <p class="foot">Generated {now} &mdash; re-run option 3 to refresh</p>
</div>

<script>
new Chart(document.getElementById('catChart'),{{
  type:'doughnut',
  data:{{
    labels:{json.dumps(cat_labels)},
    datasets:[{{
      data:{json.dumps(cat_values)},
      backgroundColor:{json.dumps(chart_cols)},
      borderWidth:2,borderColor:'#fff'
    }}]
  }},
  options:{{
    responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{position:'right',
      labels:{{font:{{size:11}},boxWidth:12}}}}}}
  }}
}});
new Chart(document.getElementById('priChart'),{{
  type:'bar',
  data:{{
    labels:{json.dumps(pri_labels)},
    datasets:[{{
      data:{json.dumps(pri_values)},
      backgroundColor:{json.dumps(pri_css)},
      borderRadius:6,borderSkipped:false
    }}]
  }},
  options:{{
    responsive:true,maintainAspectRatio:false,
    plugins:{{legend:{{display:false}}}},
    scales:{{
      y:{{beginAtZero:true,grid:{{color:'#f1f5f9'}}}},
      x:{{grid:{{display:false}}}}
    }}
  }}
}});
</script>
</body>
</html>"""

    out = BASE_DIR / "dashboard.html"
    out.write_text(html, encoding="utf-8")
    return out


# ── email connection ──────────────────────────────────────────────────────────

class EmailClient:
    def __init__(self, provider, addr, pwd):
        self.provider = provider
        self.addr = addr
        self.pwd = pwd
        self.cfg = PROVIDERS[provider]
        self.imap = None
        self.smtp = None

    def connect_imap(self):
        try:
            self.imap = imaplib.IMAP4_SSL(
                self.cfg["imap_host"], self.cfg["imap_port"]
            )
            self.imap.login(self.addr, self.pwd)
            print(f"  ✓ IMAP connected ({self.provider})")
            return True
        except Exception as e:
            print(f"  ❌ IMAP failed: {e}"); return False

    def connect_smtp(self):
        try:
            self.smtp = smtplib.SMTP(
                self.cfg["smtp_host"], self.cfg["smtp_port"]
            )
            self.smtp.starttls()
            self.smtp.login(self.addr, self.pwd)
            print(f"  ✓ SMTP connected ({self.provider})")
            return True
        except Exception as e:
            print(f"  ❌ SMTP failed: {e}"); return False

    def disconnect(self):
        try:
            if self.imap: self.imap.logout()
            if self.smtp: self.smtp.quit()
        except Exception:
            pass


# ── AI email sorter ───────────────────────────────────────────────────────────

class AIEmailSorter:

    def __init__(self, client: EmailClient):
        self.client = client
        self.classifier = AIEmailClassifier()
        self.log = load_email_log()

    def fetch_and_sort(self, limit=50, folder="INBOX"):
        imap = self.client.imap
        imap.select(folder)
        _, data = imap.search(None, "ALL")
        ids = data[0].split()[-limit:]

        print(f"\n  Fetching {len(ids)} emails …\n")
        results = []
        cat_counter = Counter()

        for eid in reversed(ids):
            _, msg_data = imap.fetch(eid, "(RFC822)")
            raw = msg_data[0][1]
            msg = email.message_from_bytes(raw)

            subject = decode_header_value(msg.get("Subject", ""))
            sender = msg.get("From", "")
            date = msg.get("Date", "")
            body = get_body(msg)

            category, confidence, priority = self.classifier.classify(
                subject, sender, body
            )
            cat_counter[category] += 1

            tag = f"[{CATEGORY_ICONS.get(category, category[:4])}]"
            pri_tag = PRIORITY_ICONS.get(priority, "     ")
            # Use ascii-safe subject for terminal display
            subj_display = subject.encode("ascii", "replace").decode()[:45]
            print(
                f"  {tag} {category:<12} {pri_tag} {priority:<7} "
                f"{confidence:>3}%  |  {subj_display}"
            )

            entry = {
                "id":         eid.decode(),
                "subject":    subject,
                "sender":     sender,
                "date":       date,
                "category":   category,
                "priority":   priority,
                "confidence": confidence,
                "sorted_at":  datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            results.append(entry)
            self.log.append(entry)

        # ── FIXED: save with UTF-8 encoding ──────────────────────────────
        save_email_log(self.log)

        print(f"\n  {'─'*50}")
        print(f"  Sorted {len(results)} emails:\n")
        for cat, n in cat_counter.most_common():
            tag = f"[{CATEGORY_ICONS.get(cat, cat[:4])}]"
            print(f"    {tag}  {cat:<14} {n}")

        if self.client.provider == "gmail":
            move = input("\n  Move emails to Gmail labels? [y/N]: ").strip().lower()
            if move == "y":
                self._move_to_labels(results)

        return results

    def _move_to_labels(self, results):
        moved = 0
        for entry in results:
            label = f"AI-Sorted/{entry['category']}"
            try:
                self.client.imap.select("INBOX")
                try:
                    self.client.imap.create(label)
                except Exception:
                    pass
                self.client.imap.copy(entry["id"].encode(), label)
                self.client.imap.store(
                    entry["id"].encode(), "+FLAGS", "\\Deleted"
                )
                moved += 1
            except Exception:
                pass
        self.client.imap.expunge()
        print(f"  ✓ Moved {moved} emails to Gmail labels")

    def send_email(self, to, subject, body, attachments=None):
        from email.mime.multipart import MIMEMultipart
        from email.mime.text import MIMEText
        from email.mime.base import MIMEBase
        from email import encoders as enc

        msg = MIMEMultipart()
        msg["From"] = self.client.addr
        msg["To"] = to
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "plain"))

        for path in (attachments or []):
            p = Path(path)
            if p and p.exists():
                with open(p, "rb") as f:
                    part = MIMEBase("application", "octet-stream")
                    part.set_payload(f.read())
                enc.encode_base64(part)
                part.add_header(
                    "Content-Disposition", f"attachment; filename={p.name}"
                )
                msg.attach(part)

        try:
            self.client.smtp.sendmail(self.client.addr, to, msg.as_string())
            print(f"  ✓ Sent to {to}")
            return True
        except Exception as e:
            print(f"  ❌ Send failed: {e}")
            return False


# ── PDF invoice generator ─────────────────────────────────────────────────────

class PDFInvoiceGenerator:
    def generate(self, invoice, output_path):
        doc = SimpleDocTemplate(str(output_path), pagesize=A4,
                                   topMargin=1.5*cm, bottomMargin=2*cm)
        styles = getSampleStyleSheet()
        story = []
        accent = colors.HexColor("#2563eb")
        light = colors.HexColor("#f8fafc")
        mid = colors.HexColor("#e2e8f0")

        right_style = ParagraphStyle("R", parent=styles["Normal"],
                                     fontSize=9, alignment=TA_RIGHT)
        biz = invoice.get("business", {})
        client = invoice.get("client", {})
        items = invoice.get("items", [])
        cur = invoice.get("currency", "$")

        hdr = Table([[
            Paragraph(
                '<font size="24" color="#2563eb"><b>INVOICE</b></font>',
                styles["Normal"]
            ),
            Paragraph(
                f"<b>{biz.get('name','')}</b><br/>{biz.get('address','')}"
                f"<br/>{biz.get('email','')}<br/>{biz.get('phone','')}",
                right_style
            )
        ]], colWidths=[9*cm, 9*cm])
        hdr.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "TOP"),
            ("BOTTOMPADDING", (0,0), (-1,-1), 12),
        ]))
        story += [hdr, Spacer(1, 0.3*cm)]

        meta = Table([[
            Paragraph(
                f"<b>Bill To:</b><br/>{client.get('name','')}<br/>"
                f"{client.get('company','')}<br/>{client.get('email','')}"
                f"<br/>{client.get('address','')}",
                styles["Normal"]
            ),
            Paragraph(
                f"<b>Invoice #:</b> {invoice.get('invoice_number','')}<br/>"
                f"<b>Date:</b> {invoice.get('date','')}<br/>"
                f"<b>Due:</b> {invoice.get('due_date','')}<br/>"
                f"<b>Status:</b> {invoice.get('status','Unpaid')}",
                right_style
            )
        ]], colWidths=[9*cm, 9*cm])
        meta.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,-1), light),
            ("BOX", (0,0), (-1,-1), 0.5, mid),
            ("PADDING", (0,0), (-1,-1), 10),
            ("VALIGN", (0,0), (-1,-1), "TOP"),
        ]))
        story += [meta, Spacer(1, 0.5*cm)]

        tbl_data = [["Description", "Qty", "Unit Price", "Amount"]]
        for item in items:
            q, p = item.get("qty", 1), item.get("unit_price", 0)
            tbl_data.append([
                item.get("description", ""), str(q),
                fmt_currency(p, cur), fmt_currency(q*p, cur)
            ])

        sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
        tax = sub * invoice.get("tax_rate", 0) / 100
        disc = invoice.get("discount", 0)
        tot = sub + tax - disc
        tbl_data += [
            ["", "", "Subtotal",  fmt_currency(sub, cur)],
            ["", "", f"Tax ({invoice.get('tax_rate',0)}%)", fmt_currency(tax, cur)],
            ["", "", "Discount",  fmt_currency(disc, cur)],
            ["", "", "TOTAL DUE", fmt_currency(tot, cur)],
        ]
        t = Table(tbl_data, colWidths=[10*cm, 2*cm, 3*cm, 3*cm])
        t.setStyle(TableStyle([
            ("BACKGROUND",    (0,0), (-1,0), accent),
            ("TEXTCOLOR",     (0,0), (-1,0), colors.white),
            ("FONTNAME",      (0,0), (-1,0), "Helvetica-Bold"),
            ("ALIGN",         (1,0), (-1,-1), "RIGHT"),
            ("ROWBACKGROUNDS",(0,1), (-1,-5), [colors.white, light]),
            ("FONTNAME",      (0,-1), (-1,-1), "Helvetica-Bold"),
            ("TEXTCOLOR",     (2,-1), (-1,-1), accent),
            ("LINEABOVE",     (2,-1), (-1,-1), 1, accent),
            ("GRID",          (0,0), (-1,-5), 0.3, mid),
            ("PADDING",       (0,0), (-1,-1), 7),
        ]))
        story.append(t)

        if invoice.get("notes"):
            story += [Spacer(1, 0.5*cm),
                      Paragraph(f"<b>Notes:</b> {invoice['notes']}",
                                styles["Normal"])]
        if invoice.get("bank_details"):
            story += [Spacer(1, 0.3*cm),
                      Paragraph(f"<b>Payment Details:</b> {invoice['bank_details']}",
                                styles["Normal"])]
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

        acc = PatternFill("solid", fgColor="2563EB")
        lite = PatternFill("solid", fgColor="F8FAFC")
        thin = Side(style="thin", color="E2E8F0")
        bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

        def c(row, col, val="", bold=False, sz=10, color="1a1a1a",
              fill=None, align="left", nf=None):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(bold=bold, size=sz,
                                  color=color.replace("#",""), name="Calibri")
            cell.alignment = Alignment(horizontal=align, vertical="center",
                                       wrap_text=True)
            if fill: cell.fill = fill
            if nf: cell.number_format = nf
            cell.border = bdr
            return cell

        biz = invoice.get("business", {})
        cli = invoice.get("client", {})
        items = invoice.get("items", [])
        cur = invoice.get("currency", "$")

        ws.row_dimensions[1].height = 40
        c(1,1,"INVOICE", bold=True, sz=22, color="FFFFFF", fill=acc)
        ws.merge_cells("A1:D1")

        for i, line in enumerate([
            biz.get("name",""), biz.get("address",""),
            biz.get("email",""), biz.get("phone","")
        ], 2):
            c(i, 1, line, sz=9, fill=lite)
            ws.merge_cells(f"A{i}:D{i}")
        c(2, 1, biz.get("name",""), bold=True, sz=12, fill=lite)

        c(7,1,"BILL TO",       bold=True, sz=9, color="FFFFFF", fill=acc)
        c(7,3,"INVOICE DETAILS",bold=True, sz=9, color="FFFFFF",
          fill=acc, align="center")
        c(7,4,"", fill=acc)

        info = [
            (cli.get("name",""),    "Invoice #", invoice.get("invoice_number","")),
            (cli.get("company",""), "Date",       invoice.get("date","")),
            (cli.get("email",""),   "Due Date",   invoice.get("due_date","")),
            (cli.get("address",""), "Status",     invoice.get("status","Unpaid")),
        ]
        for i, (left, key, val) in enumerate(info, 8):
            c(i, 1, left, sz=9)
            ws.merge_cells(f"A{i}:B{i}")
            c(i, 3, key, bold=True, sz=9, fill=lite, align="right")
            c(i, 4, val, sz=9)

        R = 13
        ws.row_dimensions[R].height = 20
        for col, hdr in enumerate(["Description","Qty","Unit Price","Amount"], 1):
            c(R, col, hdr, bold=True, sz=10, color="FFFFFF", fill=acc,
              align="right" if col > 1 else "left")

        for i, item in enumerate(items):
            r = R + 1 + i
            qty = item.get("qty", 1)
            up = item.get("unit_price", 0)
            bg = PatternFill("solid",
                              fgColor="FFFFFF" if i % 2 == 0 else "F8FAFC")
            ws.row_dimensions[r].height = 18
            c(r,1,item.get("description",""), fill=bg)
            c(r,2,qty, fill=bg, align="right")
            c(r,3,up,  fill=bg, align="right", nf=f'"{cur}"#,##0.00')
            c(r,4,qty*up, fill=bg, align="right", nf=f'"{cur}"#,##0.00')

        sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
        tax = sub * invoice.get("tax_rate", 0) / 100
        disc = invoice.get("discount", 0)
        tot = sub + tax - disc
        SR = R + len(items) + 2
        mf = PatternFill("solid", fgColor="E2E8F0")

        for label, val, bold in [
            ("Subtotal",   sub,  False),
            (f"Tax ({invoice.get('tax_rate',0)}%)", tax, False),
            ("Discount",   disc, False),
            ("TOTAL DUE",  tot,  True),
        ]:
            ws.row_dimensions[SR].height = 22 if bold else 18
            c(SR, 3, label, bold=bold, sz=10 if bold else 9,
              fill=mf, align="right")
            c(SR, 4, val, bold=bold, sz=11 if bold else 9,
              color="2563EB" if bold else "1a1a1a",
              fill=mf, align="right", nf=f'"{cur}"#,##0.00')
            SR += 1

        wb.save(output_path)
        return output_path


# ── invoice manager ───────────────────────────────────────────────────────────

class InvoiceManager:

    def __init__(self, sorter: AIEmailSorter = None):
        self.sorter = sorter
        self.pdf_gen = PDFInvoiceGenerator()
        self.xl_gen = ExcelInvoiceGenerator()
        self.invoices = load_invoices()
        self.config = load_config()

    def _business(self):
        cfg = self.config.get("business", {})
        if cfg:
            return cfg
        print("\n  Enter your business details (saved for reuse):")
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
        biz = self._business()

        print("\n  Client details:")
        client = {
            "name":    input("  Client name    : ").strip(),
            "company": input("  Company        : ").strip(),
            "email":   input("  Client email   : ").strip(),
            "address": input("  Address        : ").strip(),
        }
        days = input("  Payment due in days? [30]: ").strip()
        days = int(days) if days.isdigit() else 30
        cur = input("  Currency symbol [$]: ").strip() or "$"
        inv_dt = datetime.now().strftime("%Y-%m-%d")
        due_dt = (datetime.now() + timedelta(days=days)).strftime("%Y-%m-%d")

        print("\n  Add items (blank description = done):")
        items = []
        while True:
            desc = input(f"  Item {len(items)+1} description : ").strip()
            if not desc:
                break
            try:
                qty = float(input("    Quantity : ").strip())
                prc = float(input("    Price    : ").strip())
                items.append({"description": desc, "qty": qty, "unit_price": prc})
            except ValueError:
                print("    ⚠ Invalid — skipped")

        if not items:
            print("  ❌ No items — cancelled."); return

        tax = input("  Tax %      [0]: ").strip()
        disc = input("  Discount   [0]: ").strip()
        notes = input("  Notes          : ").strip()
        bank = input("  Payment details: ").strip()
        num = next_invoice_number(self.invoices)

        invoice = {
            "invoice_number": num,
            "date": inv_dt, "due_date": due_dt,
            "status": "Unpaid", "currency": cur,
            "business": biz, "client": client, "items": items,
            "tax_rate": float(tax) if tax else 0,
            "discount": float(disc) if disc else 0,
            "notes": notes, "bank_details": bank,
        }

        pdf_p = INVOICES_DIR / "pdf"/ f"{num}.pdf"
        xl_p = INVOICES_DIR / "excel" / f"{num}.xlsx"

        print(f"\n  Generating {num} …")
        self.pdf_gen.generate(invoice, pdf_p)
        self.xl_gen.generate(invoice, xl_p)
        print(f"  ✓ PDF   → {pdf_p}")
        print(f"  ✓ Excel → {xl_p}")

        invoice.update({"pdf_path": str(pdf_p), "excel_path": str(xl_p)})
        self.invoices.append(invoice)
        save_invoices(self.invoices)

        if client.get("email") and self.sorter:
            if input(f"\n  Email invoice to {client['email']}? [y/N]: ").lower() == "y":
                sub = sum(i["qty"]*i["unit_price"] for i in items)
                tot = sub + sub*invoice["tax_rate"]/100 - invoice["discount"]
                self.sorter.send_email(
                    client["email"],
                    f"Invoice {num} from {biz['name']}",
                    f"Dear {client['name']},\n\nPlease find attached invoice "
                    f"{num} for {fmt_currency(tot, cur)}.\nDue: {due_dt}\n\n"
                    f"{notes}\n\nBest regards,\n{biz['name']}",
                    [pdf_p, xl_p]
                )
        print(f"\n  ✅ Invoice {num} created!")

    def list_invoices(self):
        print_section("All Invoices")
        if not self.invoices:
            print("  No invoices yet."); return
        print(f"  {'#':<12}{'Client':<20}{'Date':<12}{'Due':<12}{'Total':<12}Status")
        print("  " + "─"*68)
        for inv in self.invoices:
            items = inv.get("items", [])
            sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
            tax = sub * inv.get("tax_rate",0) / 100
            tot = sub + tax - inv.get("discount",0)
            cur = inv.get("currency","$")
            print(f"  {inv['invoice_number']:<12}"
                  f"{inv['client'].get('name','')[:18]:<20}"
                  f"{inv['date']:<12}{inv['due_date']:<12}"
                  f"{fmt_currency(tot,cur):<12}{inv.get('status','Unpaid')}")

    def mark_paid(self):
        print_section("Mark Invoice Paid")
        self.list_invoices()
        num = input("\n  Invoice number: ").strip().upper()
        for inv in self.invoices:
            if inv["invoice_number"] == num:
                inv["status"]    = "Paid"
                inv["paid_date"] = datetime.now().strftime("%Y-%m-%d")
                save_invoices(self.invoices)
                print(f"  ✓ {num} marked Paid"); return
        print(f"  ❌ Not found: {num}")

    def send_reminders(self):
        print_section("Overdue Payment Reminders")
        if not self.sorter:
            print("  ❌ Email not connected."); return
        today = datetime.now().date()
        biz = self._business()
        found = 0
        for inv in self.invoices:
            if inv.get("status") == "Paid":
                continue
            try:
                due = datetime.strptime(inv["due_date"], "%Y-%m-%d").date()
                late = (today - due).days
                if late <= 0:
                    continue
                found += 1
                items = inv.get("items", [])
                sub = sum(i.get("qty",1)*i.get("unit_price",0) for i in items)
                tax = sub * inv.get("tax_rate",0) / 100
                tot = sub + tax - inv.get("discount",0)
                cur = inv.get("currency","$")
                to = inv.get("client",{}).get("email","")
                num = inv["invoice_number"]
                print(f"  [!!!] {num}  "
                      f"{inv['client'].get('name',''):<20} "
                      f"{fmt_currency(tot,cur)}  {late}d overdue")
                if to and input(
                    f"      Send reminder to {to}? [y/N]: "
                ).lower() == "y":
                    self.sorter.send_email(
                        to,
                        f"Payment Reminder — {num} Overdue",
                        f"Dear {inv['client'].get('name','')},\n\n"
                        f"Invoice {num} for {fmt_currency(tot,cur)} "
                        f"was due {inv['due_date']} ({late} days ago).\n"
                        f"Please arrange payment at your earliest convenience.\n\n"
                        f"Best regards,\n{biz.get('name','')}",
                        [inv.get("pdf_path")]
                    )
                    inv["last_reminder"] = datetime.now().strftime("%Y-%m-%d")
            except Exception:
                pass

        if not found:
            print("  ✓ No overdue invoices!")
        save_invoices(self.invoices)


# ── setup ─────────────────────────────────────────────────────────────────────

def setup_account():
    print_section("Email Account Setup")
    print("  [1] Gmail\n  [2] Outlook\n  [3] Skip (invoice-only mode)")
    choice = input("\n  Choose: ").strip()
    if choice == "3":
        return None
    provider = "gmail" if choice == "1" else "outlook"
    print(f"\n  {PROVIDERS[provider]['note']}\n")
    addr = input("  Email address : ").strip()
    pwd = getpass.getpass("  Password/Token: ")
    c = EmailClient(provider, addr, pwd)
    ok = c.connect_imap() and c.connect_smtp()
    return c if ok else None


# ── main ──────────────────────────────────────────────────────────────────────

def main():
    print_banner()
    client = setup_account()
    sorter = AIEmailSorter(client) if client else None
    manager = InvoiceManager(sorter)

    while True:
        print("\n" + "="*64)
        print("  MAIN MENU")
        print("  [1] Sort emails with AI")
        print("  [2] View dashboard (terminal)")
        print("  [3] Generate web dashboard")
        print("  [4] Create invoice")
        print("  [5] View all invoices")
        print("  [6] Mark invoice as paid")
        print("  [7] Send overdue reminders")
        print("  [8] Reconnect email account")
        print("  [0] Exit")
        print("="*64)

        choice = input("\n  Choose: ").strip()

        if choice == "1":
            if not sorter:
                print("  ❌ No email connected."); continue
            limit = input("  How many emails to sort? [50]: ").strip()
            sorter.fetch_and_sort(
                limit=int(limit) if limit.isdigit() else 50
            )

        elif choice == "2":
            show_terminal_dashboard(load_email_log(), manager.invoices)

        elif choice == "3":
            path = generate_web_dashboard(
                load_email_log(), manager.invoices
            )
            print(f"\n  ✅ Dashboard saved → {path}")
            print(f"  Open in browser: file:///{str(path).replace(chr(92), '/')}")

        elif choice == "4":
            manager.create_invoice()

        elif choice == "5":
            manager.list_invoices()

        elif choice == "6":
            manager.mark_paid()

        elif choice == "7":
            manager.send_reminders()

        elif choice == "8":
            if client: client.disconnect()
            client = setup_account()
            sorter = AIEmailSorter(client) if client else None
            manager = InvoiceManager(sorter)

        elif choice == "0":
            if client: client.disconnect()
            print("\n  Goodbye!\n"); break

        else:
            print("  Invalid option.")


if __name__ == "__main__":
    main()

