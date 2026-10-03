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

    def detect_format(self, target_url, response):
        """Return one of: csv, json, xls, xlsx, pdf, js, html"""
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
        if url_lower.endswith((".html", ".htm")) or "text/html" in ctype:
            return "html"
        head = response.content[:200].lstrip()
        if head.startswith(b"%PDF"):
            return "pdf"
        if head.startswith(b"{") or head.startswith(b"["):
            return "json"
        if head.startswith(b"<") or b"<html" in head[:500].lower() or b"<!doctype" in head[:500].lower():
            return "html"
        return "html"

    def parse_pdf(self, content_bytes):
        ui_emails = []
        parsed_rows = []
        raw_headers = ["email", "context"]

        if PdfReader is None:
            raise Exception("PDF support requires pypdf. Add pypdf to requirements.txt")

        reader = PdfReader(io.BytesIO(content_bytes))
        full_text_parts = []
        for page in reader.pages:
            try:
                t = page.extract_text() or ""
            except Exception:
                t = ""
            full_text_parts.append(t)

        full_text = "\n".join(full_text_parts)
        emails = self.extract_all_emails(full_text)
        for em in emails:
            if em not in ui_emails:
                ui_emails.append(em)
            context = ""
            for line in full_text.splitlines():
                if em in line:
                    context = self.sanitize_text(line)[:200]
                    break
            parsed_rows.append([em, context])

        if not parsed_rows and full_text.strip():
            raw_headers = ["text"]
            for line in full_text.splitlines():
                clean = self.sanitize_text(line)
                if clean and len(clean) > 2:
                    parsed_rows.append([clean])

        return raw_headers, parsed_rows, ui_emails

    def parse_js(self, content_text):
        ui_emails = []
        parsed_rows = []
        raw_headers = ["email", "source_snippet"]

        emails = self.extract_all_emails(content_text)
        for em in emails:
            if em not in ui_emails:
                ui_emails.append(em)
            snippet = ""
            for line in content_text.splitlines():
                if em in line:
                    snippet = self.sanitize_text(line)[:200]
                    break
            parsed_rows.append([em, snippet])

        if not parsed_rows:
            strings = re.findall(r'["\']([^"\']{8,120})["\']', content_text)
            raw_headers = ["string_literal"]
            for s in strings[:500]:
                clean = self.sanitize_text(s)
                if clean and "@" not in clean:
                    parsed_rows.append([clean])

        return raw_headers, parsed_rows, ui_emails

    def parse_html(self, content_text):
        ui_emails = []
        parsed_rows = []
        raw_headers = ["email", "context"]

        soup = BeautifulSoup(content_text, "html.parser")

        for a in soup.select('a[href^="mailto:"]'):
            href = a.get("href", "")
            em = self.extract_email(href.replace("mailto:", ""))
            if em and em not in ui_emails:
                ui_emails.append(em)
                parsed_rows.append([em, self.sanitize_text(a.get_text())[:200]])

        for em in self.extract_all_emails(content_text):
            if em not in ui_emails:
                ui_emails.append(em)
                parsed_rows.append([em, ""])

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
                    parsed_rows.append([em, clean[:200]])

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
                SELECT c.id, c.target_url, c.created_at, COALESCE(array_agg(r.matched_item) FILTER (WHERE r.matched_item IS NOT NULL), '{}') as matches
                FROM pipeline_configs c
                LEFT JOIN extraction_results r ON c.id = r.config_id
                GROUP BY c.id, c.target_url, c.created_at
                ORDER BY c.created_at DESC
                LIMIT 10;
            """)
            rows = cursor.fetchall()
            cursor.close()
            conn.close()
            history = []
            for row in rows:
                history.append({
                    "id": row[0],
                    "target_url": row[1],
                    "created_at": str(row[2]),
                    "matches": row[3]
                })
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
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,application/pdf,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9",
                "Referer": "https://www.google.com/"
            }

            response = requests.get(target_url, headers=headers, timeout=60, allow_redirects=True)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            ui_emails = []
            raw_headers = []
            parsed_rows = []
            detected = self.detect_format(target_url, response)

            try:
                if detected == "csv":
                    content_text = response.content.decode('utf-8', errors='ignore')
                    csv_reader = csv.reader(io.StringIO(content_text))
                    rows = list(csv_reader)
                    if rows:
                        orig_headers = [self.sanitize_text(h) for h in rows[0]]
                        email_indices = [i for i, h in enumerate(orig_headers) if 'email' in h.lower()]
                        email_idx = email_indices[0] if email_indices else -1
                        if email_idx != -1:
                            raw_headers = [orig_headers[email_idx]] + [h for i, h in enumerate(orig_headers) if i != email_idx]
                        else:
                            raw_headers = ['email'] + orig_headers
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
                            if email_idx != -1 and len(row_vals) > email_idx:
                                cleaned_row_vals = [row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]
                            else:
                                cleaned_row_vals = [row_email] + row_vals
                            parsed_rows.append(cleaned_row_vals)

                elif detected == "json":
                    json_data = response.json()
                    if isinstance(json_data, dict):
                        json_data = [json_data]
                    if isinstance(json_data, list) and len(json_data) > 0:
                        all_keys = set()
                        for item in json_data:
                            if isinstance(item, dict):
                                all_keys.update(item.keys())
                        sorted_keys = sorted(list(all_keys))
                        if 'email' in [k.lower() for k in sorted_keys]:
                            email_key = next(k for k in sorted_keys if k.lower() == 'email')
                            other_keys = [k for k in sorted_keys if k.lower() != 'email']
                            raw_headers = [email_key] + other_keys
                        else:
                            raw_headers = ['email'] + sorted_keys
                        for item in json_data:
                            if isinstance(item, dict):
                                row_email = self.extract_email(str(item.get('email', '')))
                                if not row_email:
                                    for val in item.values():
                                        em = self.extract_email(str(val))
                                        if em:
                                            row_email = em
                                            break
                                if row_email and row_email not in ui_emails:
                                    ui_emails.append(row_email)
                                row_vals = [row_email] + [self.sanitize_text(str(item.get(h, ''))) for h in raw_headers if h != 'email']
                                parsed_rows.append(row_vals)

                elif detected == "xls":
                    book = xlrd.open_workbook(file_contents=response.content)
                    for sheet_name in book.sheet_names():
                        sheet = book.sheet_by_name(sheet_name)
                        if sheet.nrows == 0:
                            continue
                        header_idx = 0
                        orig_headers = []
                        for r_idx in range(min(5, sheet.nrows)):
                            row_vals = [self.sanitize_text(sheet.cell_value(r_idx, c)) for c in range(sheet.ncols)]
                            non_empty = [v for v in row_vals if v != '']
                            if len(non_empty) >= 3:
                                header_idx = r_idx
                                orig_headers = row_vals
                                break
                        if not orig_headers:
                            orig_headers = [f"col_{i}" for i in range(sheet.ncols)]
                        email_indices = [i for i, h in enumerate(orig_headers) if 'email' in h.lower()]
                        email_idx = email_indices[0] if email_indices else -1
                        if email_idx != -1:
                            raw_headers = [orig_headers[email_idx]] + [h for i, h in enumerate(orig_headers) if i != email_idx]
                        else:
                            raw_headers = ['email'] + orig_headers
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
                            if email_idx != -1 and len(row_vals) > email_idx:
                                cleaned_row_vals = [row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]
                            else:
                                cleaned_row_vals = [row_email] + row_vals
                            parsed_rows.append(cleaned_row_vals)

                elif detected == "xlsx":
                    wb = openpyxl.load_workbook(io.BytesIO(response.content), data_only=True)
                    for sheet_name in wb.sheetnames:
                        sheet = wb[sheet_name]
                        rows = list(sheet.iter_rows(values_only=True))
                        if not rows:
                            continue
                        header_idx = 0
                        orig_headers = []
                        for idx, r in enumerate(rows[:5]):
                            non_empty = [self.sanitize_text(c) for c in r if c is not None and self.sanitize_text(c) != '']
                            if len(non_empty) >= 3:
                                header_idx = idx
                                orig_headers = [self.sanitize_text(c) if c is not None else f"col_{i}" for i, c in enumerate(r)]
                                break
                        if not orig_headers:
                            orig_headers = [f"col_{i}" for i in range(len(rows[0]))]
                        email_indices = [i for i, h in enumerate(orig_headers) if 'email' in h.lower()]
                        email_idx = email_indices[0] if email_indices else -1
                        if email_idx != -1:
                            raw_headers = [orig_headers[email_idx]] + [h for i, h in enumerate(orig_headers) if i != email_idx]
                        else:
                            raw_headers = ['email'] + orig_headers
                        for r in rows[header_idx + 1:]:
                            if all(c is None or self.sanitize_text(c) == '' for c in r):
                                continue
                            row_vals = [self.sanitize_text(val) for val in r]
                            row_email = ""
                            for v in row_vals:
                                em = self.extract_email(v)
                                if em:
                                    row_email = em
                                    if em not in ui_emails:
                                        ui_emails.append(em)
                                    break
                            if email_idx != -1 and len(row_vals) > email_idx:
                                cleaned_row_vals = [row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]
                            else:
                                cleaned_row_vals = [row_email] + row_vals
                            parsed_rows.append(cleaned_row_vals)

                elif detected == "pdf":
                    raw_headers, parsed_rows, ui_emails = self.parse_pdf(response.content)

                elif detected == "js":
                    content_text = response.content.decode("utf-8", errors="ignore")
                    raw_headers, parsed_rows, ui_emails = self.parse_js(content_text)

                else:
                    content_text = response.content.decode("utf-8", errors="ignore")
                    raw_headers, parsed_rows, ui_emails = self.parse_html(content_text)

            except Exception as parse_err:
                print(f"Multi-format parsing error ({detected}): {parse_err}")
                try:
                    text = response.content.decode("utf-8", errors="ignore")
                    raw_headers = ["email"]
                    for em in self.extract_all_emails(text):
                        if em not in ui_emails:
                            ui_emails.append(em)
                        parsed_rows.append([em])
                except Exception as fallback_err:
                    print(f"Fallback extract failed: {fallback_err}")

            db_url = os.environ.get('POSTGRES_URL')
            if db_url and ui_emails:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO pipeline_configs (target_url, bot_token, chat_id) VALUES (%s, %s, %s) RETURNING id;",
                    (target_url, bot_token, chat_id)
                )
                config_id = cursor.fetchone()[0]
                match_records = [(config_id, email) for email in ui_emails[:25000]]
                cursor.executemany(
                    "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                    match_records
                )
                conn.commit()
                cursor.close()
                conn.close()

            output_excel_io = io.BytesIO()
            out_wb = openpyxl.Workbook()
            out_sheet = out_wb.active
            out_sheet.title = "Extracted Data"
            if not raw_headers:
                raw_headers = ["email"]
            out_sheet.append([self.sanitize_text(h) for h in raw_headers])
            for r_vals in parsed_rows:
                out_sheet.append([self.sanitize_text(v) for v in r_vals])
            for col in out_sheet.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = openpyxl.utils.get_column_letter(col[0].column)
                out_sheet.column_dimensions[col_letter].width = max(max_len * 2, 45)
            out_wb.save(output_excel_io)
            output_excel_io.seek(0)

            admin_email = data.get('admin_email', os.environ.get('ADMIN_EMAIL', ''))
            smtp_host = os.environ.get('SMTP_HOST')
            smtp_port = int(os.environ.get('SMTP_PORT', 587))
            smtp_user = os.environ.get('SMTP_USER')
            smtp_password = os.environ.get('SMTP_PASSWORD')
            sender_email = os.environ.get('SENDER_EMAIL', smtp_user)

            if admin_email and smtp_host and smtp_user and smtp_password:
                try:
                    msg = MIMEMultipart()
                    msg['Subject'] = f"[Max Report] {detected.upper()} extract: {len(parsed_rows):,} rows"
                    msg['From'] = sender_email
                    msg['To'] = admin_email
                    html_body = f"""
                    <html><body style="font-family: Arial, sans-serif; color: #333;">
                        <h2 style="color: #004080;">Extraction Report</h2>
                        <p>Format: <strong>{detected}</strong></p>
                        <p>URL: <a href="{target_url}">{target_url}</a></p>
                        <p>Rows: {len(parsed_rows):,} | Emails: {len(ui_emails):,}</p>
                        <p>Excel attached.</p>
                    </body></html>
                    """
                    msg.attach(MIMEText(html_body, 'html'))
                    attachment = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                    attachment.set_payload(output_excel_io.read())
                    encoders.encode_base64(attachment)
                    attachment.add_header('Content-Disposition', 'attachment', filename='extracted_report.xlsx')
                    msg.attach(attachment)
                    server = smtplib.SMTP(smtp_host, smtp_port)
                    server.starttls()
                    server.login(smtp_user, smtp_password)
                    server.sendmail(sender_email, admin_email, msg.as_string())
                    server.quit()
                except Exception as email_err:
                    print(f"Email dispatch failed: {email_err}")

            self._send_response(200, {
                "status": "success",
                "target": target_url,
                "format": detected,
                "matches": ui_emails,
                "count": len(ui_emails),
                "rows": len(parsed_rows)
            })

        except requests.exceptions.Timeout:
            self._send_response(504, {"error": "Request to target URL timed out"})
        except Exception as e:
            self._send_response(500, {"error": str(e)})

    def _send_response(self, status_code, data):
        self.send_response(status_code)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Access-Control-Allow-Origin', '*')
        self.end_headers()
        self.wfile.write(json.dumps(data).encode('utf-8'))

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()
