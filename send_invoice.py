from dotenv import load_dotenv
load_dotenv()
import os, sys, json, subprocess, smtplib, mimetypes, argparse
from datetime import date
from email.message import EmailMessage
from pathlib import Path
import requests
from openpyxl import load_workbook

TEMPLATE = Path(__file__).with_name("template.xlsx")
OUT_DIR = Path(__file__).with_name("output")
GRAPH = "https://graph.facebook.com/v21.0"


def fill_invoice(inv):
    wb = load_workbook(TEMPLATE)
    ws = wb.active
    ws["C3"], ws["C4"], ws["C5"] = inv["company"], inv["company_address"], inv["company_contact"]
    ws["G7"] = date.today().strftime("%d-%m-%Y")
    ws["G9"] = inv["invoice_no"]
    ws["E11"] = inv["payment_terms"]
    c = inv["client"]
    ws["B14"], ws["B15"], ws["B16"], ws["B17"], ws["B18"] = c["contact"], c["company"], c["address"], c["phone"], c["email"]
    ws["E14"], ws["E15"], ws["E16"], ws["E17"] = c["contact"], c["company"], c["address"], c["phone"]
    for i, item in enumerate(inv["items"][:11]):
        r = 22 + i
        ws[f"B{r}"], ws[f"E{r}"], ws[f"F{r}"] = item["description"], item["qty"], item["unit_price"]
    ws["G34"] = inv.get("discount", 0)
    ws["G36"] = inv.get("tax_rate", 0)
    ws["G38"] = inv.get("shipping", 0)
    ws["C34"] = inv.get("remarks", "")
    ws["G39"].number_format = '"₹" #,##0.00'
    OUT_DIR.mkdir(exist_ok=True)
    path = OUT_DIR / f"{inv['invoice_no']}.xlsx"
    wb.save(path)
    return path


def to_pdf(xlsx):
    soffice = os.getenv("SOFFICE_BIN", "soffice")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(OUT_DIR), str(xlsx)],
                   check=True, capture_output=True)
    return xlsx.with_suffix(".pdf")


def balance_due(inv):
    sub = sum(i["qty"] * i["unit_price"] for i in inv["items"]) - inv.get("discount", 0)
    return round(sub + sub * inv.get("tax_rate", 0) + inv.get("shipping", 0), 2)


def send_whatsapp(pdf, inv):
    token, pid = os.environ["WA_TOKEN"], os.environ["WA_PHONE_NUMBER_ID"]
    h = {"Authorization": f"Bearer {token}"}
    with open(pdf, "rb") as f:
        up = requests.post(f"{GRAPH}/{pid}/media", headers=h,
                           data={"messaging_product": "whatsapp", "type": "application/pdf"},
                           files={"file": (pdf.name, f, "application/pdf")}, timeout=60)
    up.raise_for_status()
    media_id = up.json()["id"]
    phone = "".join(ch for ch in inv["client"]["phone"] if ch.isdigit())
    if len(phone) == 10:
        phone = "91" + phone
    body = {
        "messaging_product": "whatsapp", "to": phone, "type": "template",
        "template": {
            "name": os.environ["WA_TEMPLATE_NAME"], "language": {"code": os.getenv("WA_TEMPLATE_LANG", "en")},
            "components": [
                {"type": "header", "parameters": [{"type": "document", "document": {"id": media_id, "filename": pdf.name}}]},
                {"type": "body", "parameters": [
                    {"type": "text", "text": inv["client"]["contact"]},
                    {"type": "text", "text": inv["invoice_no"]},
                    {"type": "text", "text": f"{balance_due(inv):,.2f}"}]},
            ],
        },
    }
    r = requests.post(f"{GRAPH}/{pid}/messages", headers=h, json=body, timeout=30)
    r.raise_for_status()
    return r.json()["messages"][0]["id"]


def send_email(pdf, inv):
    msg = EmailMessage()
    msg["From"] = os.environ["SMTP_FROM"]
    msg["To"] = inv["client"]["email"]
    msg["Subject"] = f"Invoice {inv['invoice_no']} from {inv['company']}"
    msg.set_content(f"Hello {inv['client']['contact']},\n\nPlease find attached invoice {inv['invoice_no']} "
                    f"for Rs. {balance_due(inv):,.2f}.\nPayment terms: {inv['payment_terms']}.\n\nRegards,\n{inv['company']}")
    msg.add_attachment(pdf.read_bytes(), maintype="application", subtype="pdf", filename=pdf.name)
    with smtplib.SMTP(os.environ["SMTP_HOST"], int(os.getenv("SMTP_PORT", "587"))) as s:
        s.starttls()
        s.login(os.environ["SMTP_USER"], os.environ["SMTP_PASS"])
        s.send_message(msg)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("invoice_json")
    ap.add_argument("--send", action="store_true", help="actually send; without it only the PDF is made")
    a = ap.parse_args()
    inv = json.load(open(a.invoice_json))
    pdf = to_pdf(fill_invoice(inv))
    print("PDF ready:", pdf)
    if a.send:
        for name, fn in (("WhatsApp", send_whatsapp), ("Email", lambda p, i: send_email(p, i))):
            try:
                print(name, "sent:", fn(pdf, inv) or "ok")
            except Exception as e:
                print(name, "FAILED:", e)
