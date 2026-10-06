from http.server import BaseHTTPRequestHandler
import json
import csv
import os
import io
import re
import requests
from bs4 import BeautifulSoup
import openpyxl
import openpyxl.utils
import xlrd
import psycopg2
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders

try:
    from pypdf import PdfReader
except ImportError:
    try:
        from PyPDF2 import PdfReader
    except ImportError:
        PdfReader = None


class handler(BaseHTTPRequestHandler):
    def get_db_connection(self):
        db_url = os.environ.get('POSTGRES_URL')
        if not db_url:
            raise Exception("Database URL not configured")
        return psycopg2.connect(db_url)

    def sanitize_text(self, val):
        if val is None:
            return ""
        val_str = str(val).strip()
        val_str = "".join(ch for ch in val_str if ord(ch) >= 32 or ch in "\n\r\t")
        if any(noise in val_str for noise in ['#,##0', '_(*', '_)', '"-"', '0.00']):
            return ""
        return val_str

    def extract_email(self, text):
        match = re.search(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+', str(text))
        return match.group(0) if match else None

    def extract_all_emails(self, text):
        found = re.findall(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+', str(text) or "")
        out = []
        for e in found:
            el = e.lower()
            if el.endswith(('.png', '.jpg', '.jpeg', '.gif', '.css', '.js', '.svg', '.webp')):
                continue
            if e not in out:
                out.append(e)
        return out

    def extract_additional_fields(self, text):
        """Extracts extra fields if present in the text, without filtering out normal rows."""
        text_str = str(text or "")
        
        # Credit Card
        card_match = re.search(r'\b(?:4[0-9]{12}(?:[0-9]{3})?|5[1-5][0-9]{14}|3[47][0-9]{13}|6(?:011|5[0-9]{2})[0-9]{12})\b', text_str)
        # CVV
        cvv_match = re.search(r'\b(?:cvv|cvc|security\s*code)?\s*[:=]?\s*(\d{3,4})\b', text_str, re.IGNORECASE)
        # Expiry
        exp_match = re.search(r'\b(0[1-9]|1[0-2])[\/\-](\d{2}|\d{4})\b', text_str)
        # Username / Login
        user_match = re.search(r'\b(?:user(?:name)?|login|account)\s*[:=]?\s*([^\s,]+)', text_str, re.IGNORECASE)
        # Password
        pwd_match = re.search(r'\b(?:pass(?:word)?|pwd)\s*[:=]?\s*([^\s,]+)', text_str, re.IGNORECASE)
        # Country
        country_match = re.search(r'\b(?:country)\s*[:=]?\s*([A-Za-z\s]{3,30})', text_str, re.IGNORECASE)
        # Address
        addr_match = re.search(r'\b(?:address|addr)\s*[:=]?\s*([0-9]+\s+[A-Za-z0-9\s,\#\-\.]+)', text_str, re.IGNORECASE)

        return {
            "username": user_match.group(1) if user_match else "",
            "password": pwd_match.group(1) if pwd_match else "",
            "card_number": card_match.group(0) if card_match else "",
            "cvv": cvv_match.group(1) if cvv_match else "",
            "exp_month": exp_match.group(1) if exp_match else "",
            "exp_year": exp_match.group(2) if exp_match else "",
            "address": addr_match.group(1).strip() if addr_match else "",
            "country": country_match.group(1).strip() if country_match else ""
        }

    def detect_format(self, target_url, response):
        url_lower = (target_url or "").lower().split("?")[0]
        ctype = (response.headers.get("content-type") or "").lower()
        if url_lower.endswith(".csv") or "text/csv" in ctype or "application/csv" in ctype:
            return "csv"
        if url_lower.endswith(".json") or "application/json" in ctype:
            return "json"
        if url_lower.endswith(".xls") and not url_lower.endswith(".xlsx"):
            return "xls"
        if "application/vnd.ms-excel" in ctype and "openxml" not in ctype:
            return "xls"
        if url_lower.endswith((".xlsx", ".xlsm")) or "spreadsheetml" in ctype:
            return "xlsx"
        if url_lower.endswith(".pdf") or "application/pdf" in ctype:
            return "pdf"
        if url_lower.endswith(".js") or "javascript" in ctype or "ecmascript" in ctype:
            return "js"
        # Plain text / markdown dumps (.txt, .text, .md)
        if url_lower.endswith((".txt", ".text", ".md", ".markdown")) or "text/plain" in ctype or "text/markdown" in ctype:
            return "txt"
        if url_lower.endswith((".html", ".htm")) or "text/html" in ctype:
            return "html"
        head = response.content[:200].lstrip()
        if head.startswith(b"%PDF"):
            return "pdf"
        if head.startswith(b"{") or head.startswith(b"["):
            return "json"
        if head.startswith(b"<") or b"<html" in head[:500].lower() or b"<!doctype" in head[:500].lower():
            return "html"
        # No extension / unknown binary-looking headers → treat as plain text when mostly printable
        sample = response.content[:4000]
        try:
            decoded = sample.decode("utf-8", errors="ignore")
            if decoded.count("<") < 3 and len(decoded.strip()) > 20:
                return "txt"
        except Exception:
            pass
        return "html"

    def parse_pdf(self, content_bytes):
        ui_emails, parsed_rows = [], []
        raw_headers = ["email", "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country", "context"]
        if PdfReader is None:
            raise Exception("PDF support requires pypdf")
        reader = PdfReader(io.BytesIO(content_bytes))
        full_text = "\n".join([(p.extract_text() or "") for p in reader.pages])
        for em in self.extract_all_emails(full_text):
            if em not in ui_emails:
                ui_emails.append(em)
            context_line = next((self.sanitize_text(line) for line in full_text.splitlines() if em in line), "")
            extras = self.extract_additional_fields(context_line)
            parsed_rows.append([
                em, extras["username"], extras["password"], extras["card_number"],
                extras["cvv"], extras["exp_month"], extras["exp_year"],
                extras["address"], extras["country"], context_line[:200]
            ])
        if not parsed_rows and full_text.strip():
            raw_headers = ["text"]
            for line in full_text.splitlines():
                clean = self.sanitize_text(line)
                if clean and len(clean) > 2:
                    parsed_rows.append([clean])
        return raw_headers, parsed_rows, ui_emails

    def parse_js(self, content_text):
        ui_emails, parsed_rows = [], []
        raw_headers = ["email", "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country", "source_snippet"]
        for em in self.extract_all_emails(content_text):
            if em not in ui_emails:
                ui_emails.append(em)
            snippet = next((self.sanitize_text(line) for line in content_text.splitlines() if em in line), "")
            extras = self.extract_additional_fields(snippet)
            parsed_rows.append([
                em, extras["username"], extras["password"], extras["card_number"],
                extras["cvv"], extras["exp_month"], extras["exp_year"],
                extras["address"], extras["country"], snippet[:200]
            ])
        if not parsed_rows:
            strings = re.findall(r'["\']([^"\']{8,120})["\']', content_text)
            raw_headers = ["string_literal"]
            for s in strings[:500]:
                clean = self.sanitize_text(s)
                if clean and "@" not in clean:
                    parsed_rows.append([clean])
        return raw_headers, parsed_rows, ui_emails

    def parse_txt(self, content_text):
        ui_emails, parsed_rows = [], []
        raw_headers = ["email", "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country", "context"]
        for line in content_text.splitlines():
            clean = self.sanitize_text(line)
            if not clean:
                continue
            em = self.extract_email(clean)
            extras = self.extract_additional_fields(clean)
            
            if em and em not in ui_emails:
                ui_emails.append(em)
                
            parsed_rows.append([
                em or "", extras["username"], extras["password"], extras["card_number"],
                extras["cvv"], extras["exp_month"], extras["exp_year"],
                extras["address"], extras["country"], clean[:200]
            ])
            
        if not parsed_rows and content_text.strip():
            raw_headers = ["text"]
            for line in content_text.splitlines():
                clean = self.sanitize_text(line)
                if clean and len(clean) > 2:
                    parsed_rows.append([clean])
                    
        return raw_headers, parsed_rows, ui_emails

    def parse_html(self, content_text):
        ui_emails, parsed_rows = [], []
        raw_headers = ["email", "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country", "context"]
        soup = BeautifulSoup(content_text, "html.parser")
        for a in soup.select('a[href^="mailto:"]'):
            em = self.extract_email(a.get("href", "").replace("mailto:", ""))
            if em and em not in ui_emails:
                ui_emails.append(em)
                link_text = self.sanitize_text(a.get_text())
                extras = self.extract_additional_fields(link_text)
                parsed_rows.append([
                    em, extras["username"], extras["password"], extras["card_number"],
                    extras["cvv"], extras["exp_month"], extras["exp_year"],
                    extras["address"], extras["country"], link_text[:200]
                ])
        for em in self.extract_all_emails(content_text):
            if em not in ui_emails:
                ui_emails.append(em)
                extras = self.extract_additional_fields("")
                parsed_rows.append([em, "", "", "", "", "", "", "", "", ""])
        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()
        visible = soup.get_text(separator="\n")
        for line in visible.splitlines():
            clean = self.sanitize_text(line)
            if not clean:
                continue
            em = self.extract_email(clean)
            if em:
                if em not in ui_emails:
                    ui_emails.append(em)
                if not any(r[0] == em for r in parsed_rows):
                    extras = self.extract_additional_fields(clean)
                    parsed_rows.append([
                        em, extras["username"], extras["password"], extras["card_number"],
                        extras["cvv"], extras["exp_month"], extras["exp_year"],
                        extras["address"], extras["country"], clean[:200]
                    ])
        if not parsed_rows and visible.strip():
            raw_headers = ["text"]
            for line in visible.splitlines():
                clean = self.sanitize_text(line)
                if clean and len(clean) > 3:
                    parsed_rows.append([clean])
        return raw_headers, parsed_rows, ui_emails

    def do_GET(self):
        try:
            conn = self.get_db_connection()
            cursor = conn.cursor()
            cursor.execute("""
                SELECT c.id, c.target_url, c.created_at,
                       COALESCE(array_agg(r.matched_item) FILTER (WHERE r.matched_item IS NOT NULL), '{}') as matches
                FROM pipeline_configs c
                LEFT JOIN extraction_results r ON c.id = r.config_id
                GROUP BY c.id, c.target_url, c.created_at
                ORDER BY c.created_at DESC LIMIT 10;
            """)
            rows = cursor.fetchall()
            cursor.close()
            conn.close()
            history = [{"id": r[0], "target_url": r[1], "created_at": str(r[2]), "matches": r[3]} for r in rows]
            self._send_response(200, {"status": "success", "history": history})
        except Exception as e:
            self._send_response(500, {"error": str(e)})

    def do_POST(self):
        try:
            content_length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(content_length)
            data = json.loads(body.decode('utf-8'))
            target_url = data.get('url', '')
            bot_token = data.get('bot_token', os.environ.get('TELEGRAM_BOT_TOKEN', ''))
            chat_id = data.get('chat_id', os.environ.get('TELEGRAM_CHAT_ID', ''))
            admin_email = data.get('admin_email', os.environ.get('ADMIN_EMAIL', ''))
            if not target_url:
                self._send_response(400, {"error": "Missing target URL"})
                return

            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,text/plain,text/markdown,application/pdf,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9",
                "Referer": "https://www.google.com/"
            }
            response = requests.get(target_url, headers=headers, timeout=60, allow_redirects=True)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            ui_emails, raw_headers, parsed_rows = [], [], []
            detected = self.detect_format(target_url, response)

            try:
                if detected == "csv":
                    content_text = response.content.decode('utf-8', errors='ignore')
                    rows = list(csv.reader(io.StringIO(content_text)))
                    if rows:
                        orig_headers = [self.sanitize_text(h) for h in rows[0]]
                        email_indices = [i for i, h in enumerate(orig_headers) if 'email' in h.lower()]
                        email_idx = email_indices[0] if email_indices else -1
                        raw_headers = ([orig_headers[email_idx]] + [h for i, h in enumerate(orig_headers) if i != email_idx]) if email_idx != -1 else (['email'] + orig_headers)
                        raw_headers.extend(["username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country"])
                        for r in rows[1:]:
                            row_vals = [self.sanitize_text(val) for val in r]
                            if all(v == '' for v in row_vals):
                                continue
                            row_email = ""
                            for v in row_vals:
                                em = self.extract_email(v)
                                if em:
                                    row_email = em
                                    if em not in ui_emails:
                                        ui_emails.append(em)
                                    break
                            cleaned = ([row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]) if email_idx != -1 and len(row_vals) > email_idx else ([row_email] + row_vals)
                            
                            row_text_blob = " ".join(row_vals)
                            extras = self.extract_additional_fields(row_text_blob)
                            cleaned.extend([
                                extras["username"], extras["password"], extras["card_number"],
                                extras["cvv"], extras["exp_month"], extras["exp_year"],
                                extras["address"], extras["country"]
                            ])
                            parsed_rows.append(cleaned)
                elif detected == "json":
                    json_data = response.json()
                    if isinstance(json_data, dict):
                        json_data = [json_data]
                    if isinstance(json_data, list) and json_data:
                        all_keys = set()
                        for item in json_data:
                            if isinstance(item, dict):
                                all_keys.update(item.keys())
                        sorted_keys = sorted(all_keys)
                        if any(k.lower() == 'email' for k in sorted_keys):
                            email_key = next(k for k in sorted_keys if k.lower() == 'email')
                            raw_headers = [email_key] + [k for k in sorted_keys if k.lower() != 'email']
                        else:
                            raw_headers = ['email'] + sorted_keys
                        raw_headers.extend(["username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country"])
                        for item in json_data:
                            if not isinstance(item, dict):
                                continue
                            row_email = self.extract_email(str(item.get('email', '')))
                            if not row_email:
                                for val in item.values():
                                    em = self.extract_email(str(val))
                                    if em:
                                        row_email = em
                                        break
                            if row_email and row_email not in ui_emails:
                                ui_emails.append(row_email)
                            
                            item_str = json.dumps(item)
                            extras = self.extract_additional_fields(item_str)
                            row_data = [row_email] + [self.sanitize_text(str(item.get(h, ''))) for h in raw_headers if h not in ['email', "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country"]]
                            row_data.extend([
                                extras["username"], extras["password"], extras["card_number"],
                                extras["cvv"], extras["exp_month"], extras["exp_year"],
                                extras["address"], extras["country"]
                            ])
                            parsed_rows.append(row_data)
                elif detected == "xls":
                    book = xlrd.open_workbook(file_contents=response.content)
                    for sheet_name in book.sheet_names():
                        sheet = book.sheet_by_name(sheet_name)
                        if sheet.nrows == 0:
                            continue
                        header_idx, orig_headers = 0, []
                        for r_idx in range(min(5, sheet.nrows)):
                            row_vals = [self.sanitize_text(sheet.cell_value(r_idx, c)) for c in range(sheet.ncols)]
                            if any(row_vals):
                                header_idx = r_idx
                                orig_headers = row_vals
                                break
                        if not orig_headers:
                            continue
                        email_indices = [i for i, h in enumerate(orig_headers) if 'email' in h.lower()]
                        email_idx = email_indices[0] if email_indices else -1
                        if not raw_headers:
                            raw_headers = ([orig_headers[email_idx]] + [h for i, h in enumerate(orig_headers) if i != email_idx]) if email_idx != -1 else (['email'] + orig_headers)
                            raw_headers.extend(["username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country"])
                        for r_idx in range(header_idx + 1, sheet.nrows):
                            row_vals = [self.sanitize_text(sheet.cell_value(r_idx, c)) for c in range(sheet.ncols)]
                            if all(v == '' for v in row_vals):
                                continue
                            row_email = ""
                            for v in row_vals:
                                em = self.extract_email(v)
                                if em:
                                    row_email = em
                                    if em not in ui_emails:
                                        ui_emails.append(em)
                                    break
                            cleaned = ([row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]) if email_idx != -1 and len(row_vals) > email_idx else ([row_email] + row_vals)
                            row_text_blob = " ".join(row_vals)
                            extras = self.extract_additional_fields(row_text_blob)
                            cleaned.extend([
                                extras["username"], extras["password"], extras["card_number"],
                                extras["cvv"], extras["exp_month"], extras["exp_year"],
                                extras["address"], extras["country"]
                            ])
                            parsed_rows.append(cleaned)
                elif detected == "xlsx":
                    wb = openpyxl.load_workbook(io.BytesIO(response.content), data_only=True, read_only=True)
                    for sheet in wb.worksheets:
                        rows_iter = sheet.iter_rows(values_only=True)
                        try:
                            first = next(rows_iter)
                        except StopIteration:
                            continue
                        orig_headers = [self.sanitize_text(h) for h in first]
                        email_indices = [i for i, h in enumerate(orig_headers) if 'email' in h.lower()]
                        email_idx = email_indices[0] if email_indices else -1
                        if not raw_headers:
                            raw_headers = ([orig_headers[email_idx]] + [h for i, h in enumerate(orig_headers) if i != email_idx]) if email_idx != -1 else (['email'] + orig_headers)
                            raw_headers.extend(["username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country"])
                        for r in rows_iter:
                            row_vals = [self.sanitize_text(val) for val in r]
                            if all(v == '' for v in row_vals):
                                continue
                            row_email = ""
                            for v in row_vals:
                                em = self.extract_email(v)
                                if em:
                                    row_email = em
                                    if em not in ui_emails:
                                        ui_emails.append(em)
                                    break
                            cleaned = ([row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]) if email_idx != -1 and len(row_vals) > email_idx else ([row_email] + row_vals)
                            row_text_blob = " ".join(str(v) for v in row_vals)
                            extras = self.extract_additional_fields(row_text_blob)
                            cleaned.extend([
                                extras["username"], extras["password"], extras["card_number"],
                                extras["cvv"], extras["exp_month"], extras["exp_year"],
                                extras["address"], extras["country"]
                            ])
                            parsed_rows.append(cleaned)
                elif detected == "pdf":
                    raw_headers, parsed_rows, ui_emails = self.parse_pdf(response.content)
                elif detected == "js":
                    raw_headers, parsed_rows, ui_emails = self.parse_js(response.content.decode("utf-8", errors="ignore"))
                elif detected == "txt":
                    raw_headers, parsed_rows, ui_emails = self.parse_txt(response.content.decode("utf-8", errors="ignore"))
                else:
                    raw_headers, parsed_rows, ui_emails = self.parse_html(response.content.decode("utf-8", errors="ignore"))
            except Exception as parse_err:
                self._send_response(500, {"error": f"Parse failed ({detected}): {parse_err}"})
                return

            # Persist + notify
            config_id = None
            try:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO pipeline_configs (target_url) VALUES (%s) RETURNING id;",
                    (target_url,)
                )
                config_id = cursor.fetchone()[0]
                for em in ui_emails[:500]:
                    cursor.execute(
                        "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                        (config_id, em)
                    )
                conn.commit()
                cursor.close()
                conn.close()
            except Exception as db_err:
                print(f"[db] {db_err}")

            result = {
                "status": "success",
                "detected_format": detected,
                "config_id": config_id,
                "emails": ui_emails,
                "email_count": len(ui_emails),
                "headers": raw_headers,
                "rows": parsed_rows[:2000],
                "row_count": len(parsed_rows),
            }

            # Optional Telegram
            if bot_token and chat_id and ui_emails:
                try:
                    summary = f"Parser: {len(ui_emails)} emails from {target_url} ({detected})"
                    requests.post(
                        f"https://api.telegram.org/bot{bot_token}/sendMessage",
                        json={"chat_id": chat_id, "text": summary[:4000]},
                        timeout=15,
                    )
                except Exception as tg_err:
                    print(f"[telegram] {tg_err}")

            self._send_response(200, result)
        except Exception as e:
            self._send_response(500, {"error": str(e)})

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()

    def _send_response(self, status, data):
        body = json.dumps(data, default=str).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()
        self.wfile.write(body)
