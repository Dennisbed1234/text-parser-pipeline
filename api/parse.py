from http.server import BaseHTTPRequestHandler
import json
import csv
import os
import io
import re
import requests
from bs4 import BeautifulSoup
import openpyxl
import xlrd
import psycopg2
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders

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
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9",
                "Referer": "https://www.google.com/"
            }

            response = requests.get(target_url, headers=headers, timeout=30)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            structured_records = []
            ui_emails = []
            raw_headers = []
            parsed_rows = []

            url_lower = target_url.lower()
            is_legacy_xls = url_lower.endswith('.xls') or 'xls' in response.headers.get('content-type', '').lower()
            is_modern_xlsx = url_lower.endswith(('.xlsx', '.xlsm'))
            is_csv = url_lower.endswith('.csv') or 'csv' in response.headers.get('content-type', '').lower()
            is_json = url_lower.endswith('.json') or 'json' in response.headers.get('content-type', '').lower()

            try:
                if is_csv:
                    content_text = response.content.decode('utf-8', errors='ignore')
                    csv_reader = csv.reader(io.StringIO(content_text))
                    rows = list(csv_reader)
                    if rows:
                        orig_headers = [self.sanitize_text(h) for h in rows[0]]
                        # Ensure 'email' is the first header if present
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
                            
                            # Extract email for this specific row
                            row_email = ""
                            for v in row_vals:
                                em = self.extract_email(v)
                                if em:
                                    row_email = em
                                    if em not in ui_emails:
                                        ui_emails.append(em)
                                    break
                            
                            # Reorder row values to put email first
                            if email_idx != -1 and len(row_vals) > email_idx:
                                cleaned_row_vals = [row_vals[email_idx]] + [val for i, val in enumerate(row_vals) if i != email_idx]
                            else:
                                cleaned_row_vals = [row_email] + row_vals

                            parsed_rows.append(cleaned_row_vals)
                            structured_records.append(" | ".join(cleaned_row_vals))

                elif is_json:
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
                                structured_records.append(" | ".join(row_vals))

                elif is_legacy_xls:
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
                            structured_records.append(" | ".join(cleaned_row_vals))

                else:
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
                            structured_records.append(" | ".join(cleaned_row_vals))
            except Exception as parse_err:
                print(f"Multi-format parsing error: {parse_err}")

            if not structured_records:
                raw_headers = ["email"]
                soup = BeautifulSoup(response.text, 'html.parser')
                for script_or_style in soup(["script", "style"]):
                    script_or_style.decompose()
                text = soup.get_text()
                for line in text.split('\n'):
                    clean_line = self.sanitize_text(line)
                    if clean_line:
                        em = self.extract_email(clean_line)
                        if em:
                            parsed_rows.append([em])
                            structured_records.append(em)
                            if em not in ui_emails:
                                ui_emails.append(em)

            # Save records into database
            db_url = os.environ.get('POSTGRES_URL')
            if db_url and ui_emails:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO pipeline_configs (target_url, bot_token, chat_id) VALUES (%s, %s, %s) RETURNING id;",
                    (target_url, bot_token, chat_id)
                )
                config_id = cursor.fetchone()[0]

                match_records = [(config_id, email) for email in ui_emails[:5000]]
                cursor.executemany(
                    "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                    match_records
                )
                conn.commit()
                cursor.close()
                conn.close()

            # Generate perfectly ordered Excel file with Email as Column A
            output_excel_io = io.BytesIO()
            out_wb = openpyxl.Workbook()
            out_sheet = out_wb.active
            out_sheet.title = "Extracted Data"

            out_sheet.append([self.sanitize_text(h) for h in raw_headers])
            for r_vals in parsed_rows:
                out_sheet.append([self.sanitize_text(v) for v in r_vals])
            
            out_wb.save(output_excel_io)
            output_excel_io.seek(0)

            # Professional Admin Email Dispatch with Attachment
            admin_email = data.get('admin_email', os.environ.get('ADMIN_EMAIL', ''))
            smtp_host = os.environ.get('SMTP_HOST')
            smtp_port = int(os.environ.get('SMTP_PORT', 587))
            smtp_user = os.environ.get('SMTP_USER')
            smtp_password = os.environ.get('SMTP_PASSWORD')
            sender_email = os.environ.get('SENDER_EMAIL', smtp_user)

            if admin_email and smtp_host and smtp_user and smtp_password:
                try:
                    msg = MIMEMultipart()
                    msg['Subject'] = f"[Secure Report] Clean Excel Extraction: {len(parsed_rows):,} rows"
                    msg['From'] = sender_email
                    msg['To'] = admin_email

                    html_body = f"""
                    <html>
                    <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
                        <h2 style="color: #004080; border-bottom: 2px solid #004080; padding-bottom: 8px;">Extraction Pipeline Audit</h2>
                        <p>Hello Admin,</p>
                        <p>Your multi-format pipeline has successfully processed and structured all target records.</p>
                        <table style="width: 100%; max-width: 600px; border-collapse: collapse; margin-top: 15px; margin-bottom: 15px;">
                            <tr style="background-color: #f2f2f2;">
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Target Source URL:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;"><a href="{target_url}" target="_blank">Access Link</a></td>
                            </tr>
                            <tr>
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Total Rows Processed:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;">{len(parsed_rows):,}</td>
                            </tr>
                        </table>
                        <p>The complete spreadsheet with Email correctly mapped as Column A is attached.</p>
                    </body>
                    </html>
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

            # Return lightweight email list to the frontend UI so it never crashes
            self._send_response(200, {
                "status": "success",
                "target": target_url,
                "matches": ui_emails,
                "count": len(ui_emails)
            })

        except requests.exceptions.Timeout:
            self._send_response(504, {"error": "Request to target URL timed out"})
        except Exception as t_err:
            self._send_response(500, {"error": str(t_err)})

    def _send_response(self, status_code, data):
        self.send_response(status_code)
        self.send_header('Content-type', 'application/json')
        self.end_headers()
        self.wfile.write(json.dumps(data).encode('utf-8'))
