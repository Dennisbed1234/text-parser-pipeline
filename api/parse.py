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
        # Regex to find valid email addresses in any cell or row text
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
                        raw_headers = [self.sanitize_text(h) for h in rows[0]]
                        for r in rows[1:]:
                            row_vals = [self.sanitize_text(val) for val in r]
                            if all(v == '' for v in row_vals):
                                continue
                            row_dict = {raw_headers[i]: row_vals[i] for i in range(min(len(raw_headers), len(row_vals))) if raw_headers[i] and row_vals[i]}
                            if row_dict:
                                parsed_rows.append(row_vals)
                                formatted_str = " | ".join([f"{k.lower().replace(' ', '_')}: {v}" for k, v in row_dict.items()])
                                structured_records.append(formatted_str)
                                
                                # Extract email for UI display
                                for v in row_vals:
                                    em = self.extract_email(v)
                                    if em and em not in ui_emails:
                                        ui_emails.append(em)

                elif is_json:
                    json_data = response.json()
                    if isinstance(json_data, dict):
                        json_data = [json_data]
                    
                    if isinstance(json_data, list) and len(json_data) > 0:
                        all_keys = set()
                        for item in json_data:
                            if isinstance(item, dict):
                                all_keys.update(item.keys())
                        raw_headers = sorted(list(all_keys))
                        
                        for item in json_data:
                            if isinstance(item, dict):
                                row_vals = [self.sanitize_text(str(item.get(h, ''))) for h in raw_headers]
                                row_dict = {h: self.sanitize_text(str(item.get(h, ''))) for h in raw_headers if str(item.get(h, ''))}
                                if row_dict:
                                    parsed_rows.append(row_vals)
                                    formatted_str = " | ".join([f"{k.lower().replace(' ', '_')}: {v}" for k, v in row_dict.items()])
                                    structured_records.append(formatted_str)
                                    
                                    for v in row_vals:
                                        em = self.extract_email(v)
                                        if em and em not in ui_emails:
                                            ui_emails.append(em)

                elif is_legacy_xls:
                    book = xlrd.open_workbook(file_contents=response.content)
                    for sheet_name in book.sheet_names():
                        sheet = book.sheet_by_name(sheet_name)
                        if sheet.nrows == 0:
                            continue
                        
                        header_idx = 0
                        for r_idx in range(min(5, sheet.nrows)):
                            row_vals = [self.sanitize_text(sheet.cell_value(r_idx, c)) for c in range(sheet.ncols)]
                            non_empty = [v for v in row_vals if v != '']
                            if len(non_empty) >= 3:
                                header_idx = r_idx
                                raw_headers = row_vals
                                break
                        
                        if not raw_headers:
                            raw_headers = [f"col_{i}" for i in range(sheet.ncols)]

                        for r_idx in range(header_idx + 1, sheet.nrows):
                            row_vals = [self.sanitize_text(sheet.cell_value(r_idx, c)) for c in range(sheet.ncols)]
                            if all(v == '' for v in row_vals):
                                continue
                            
                            row_dict = {}
                            for i, val in enumerate(row_vals):
                                if i < len(raw_headers) and val:
                                    row_dict[raw_headers[i]] = val
                            
                            if row_dict:
                                parsed_rows.append(row_vals)
                                formatted_str = " | ".join([f"{k.lower().replace(' ', '_')}: {v}" for k, v in row_dict.items()])
                                structured_records.append(formatted_str)
                                
                                for v in row_vals:
                                    em = self.extract_email(v)
                                    if em and em not in ui_emails:
                                        ui_emails.append(em)

                else:
                    wb = openpyxl.load_workbook(io.BytesIO(response.content), data_only=True)
                    for sheet_name in wb.sheetnames:
                        sheet = wb[sheet_name]
                        rows = list(sheet.iter_rows(values_only=True))
                        if not rows:
                            continue
                        
                        header_idx = 0
                        for idx, r in enumerate(rows[:5]):
                            non_empty = [self.sanitize_text(c) for c in r if c is not None and self.sanitize_text(c) != '']
                            if len(non_empty) >= 3:
                                header_idx = idx
                                raw_headers = [self.sanitize_text(c) if c is not None else f"col_{i}" for i, c in enumerate(r)]
                                break
                        
                        if not raw_headers:
                            raw_headers = [f"col_{i}" for i in range(len(rows[0]))]

                        for r in rows[header_idx + 1:]:
                            if all(c is None or self.sanitize_text(c) == '' for c in r):
                                continue
                            
                            row_dict = {}
                            row_values = []
                            for i, val in enumerate(r):
                                if i < len(raw_headers):
                                    col_name = raw_headers[i]
                                    val_str = self.sanitize_text(val)
                                    row_dict[col_name] = val_str
                                    row_values.append(val_str)
                            
                            if any(row_values):
                                parsed_rows.append(row_values)
                                formatted_str = " | ".join([f"{k.lower().replace(' ', '_')}: {v}" for k, v in row_dict.items() if v])
                                if formatted_str:
                                    structured_records.append(formatted_str)
                                    
                                    for v in row_values:
                                        em = self.extract_email(v)
                                        if em and em not in ui_emails:
                                            ui_emails.append(em)
            except Exception as parse_err:
                print(f"Multi-format parsing error: {parse_err}")

            if not structured_records:
                raw_headers = ["data_line"]
                soup = BeautifulSoup(response.text, 'html.parser')
                for script_or_style in soup(["script", "style"]):
                    script_or_style.decompose()
                text = soup.get_text()
                for line in text.split('\n'):
                    clean_line = self.sanitize_text(line)
                    if clean_line:
                        parsed_rows.append([clean_line])
                        structured_records.append(clean_line)
                        em = self.extract_email(clean_line)
                        if em and em not in ui_emails:
                            ui_emails.append(em)

            # Save full records into Neon PostgreSQL database (storing emails for UI history view)
            db_url = os.environ.get('POSTGRES_URL')
            if db_url and ui_emails:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                
                cursor.execute(
                    "INSERT INTO pipeline_configs (target_url, bot_token, chat_id) VALUES (%s, %s, %s) RETURNING id;",
                    (target_url, bot_token, chat_id)
                )
                config_id = cursor.fetchone()[0]

                # Store extracted emails in db for clean history viewing
                match_records = [(config_id, email) for email in ui_emails[:5000]]
                cursor.executemany(
                    "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                    match_records
                )
                
                conn.commit()
                cursor.close()
                conn.close()

            # Generate full clean Excel file in memory for email attachment
            output_excel_io = io.BytesIO()
            out_wb = openpyxl.Workbook()
            out_sheet = out_wb.active
            out_sheet.title = "Extracted Data"

            out_sheet.append([self.sanitize_text(h) for h in raw_headers])
            for r_vals in parsed_rows:
                out_sheet.append([self.sanitize_text(v) for v in r_vals])
            
            out_wb.save(output_excel_io)
            output_excel_io.seek(0)

            # Optional Telegram Dispatch (Sends email summary)
            if bot_token and chat_id and ui_emails:
                telegram_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
                header_msg = f"🚨 *Extraction Complete* \nTarget: `{target_url}`\nTotal Emails Found: {len(ui_emails):,}"
                try:
                    requests.post(telegram_url, json={"chat_id": chat_id, "text": header_msg, "parse_mode": "Markdown"}, timeout=5)
                except Exception:
                    pass

            # Professional Admin Email Dispatch with Complete Excel Attachment
            smtp_host = os.environ.get('SMTP_HOST')
            smtp_port = int(os.environ.get('SMTP_PORT', 587))
            smtp_user = os.environ.get('SMTP_USER')
            smtp_password = os.environ.get('SMTP_PASSWORD')
            sender_email = os.environ.get('SENDER_EMAIL', smtp_user)

            if admin_email and smtp_host and smtp_user and smtp_password:
                try:
                    msg = MIMEMultipart()
                    msg['Subject'] = f"[Secure Full Report] Extracted Data: {len(structured_records):,} rows"
                    msg['From'] = sender_email
                    msg['To'] = admin_email

                    html_body = f"""
                    <html>
                    <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
                        <h2 style="color: #004080; border-bottom: 2px solid #004080; padding-bottom: 8px;">Automated Full Extraction Audit</h2>
                        <p>Hello Admin,</p>
                        <p>Your data pipeline has successfully parsed, sanitized, and structured all rows from the target source.</p>
                        <table style="width: 100%; max-width: 600px; border-collapse: collapse; margin-top: 15px; margin-bottom: 15px;">
                            <tr style="background-color: #f2f2f2;">
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Target Source URL:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;"><a href="{target_url}" target="_blank">Access Link</a></td>
                            </tr>
                            <tr>
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Total Rows in Full File:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;">{len(structured_records):,}</td>
                            </tr>
                            <tr style="background-color: #f2f2f2;">
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Total Unique Emails Identified:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;">{len(ui_emails):,}</td>
                            </tr>
                        </table>
                        <p>The complete spreadsheet containing all data fields (Names, DOB, Cards, Accounts) is attached to this email.</p>
                        <p style="font-size: 12px; color: #777; margin-top: 30px;">Generated securely by your Admin Pipeline Dashboard.</p>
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
                    print(f"Email attachment dispatch failed: {email_err}")

            # Return ONLY the extracted emails to the web UI so the browser stays fast and clean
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

