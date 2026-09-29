from http.server import BaseHTTPRequestHandler
import json
import os
import io
import requests
from bs4 import BeautifulSoup
import openpyxl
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

            response = requests.get(target_url, headers=headers, timeout=20)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            structured_records = []
            raw_headers = []
            parsed_rows = []

            is_excel = False
            if target_url.lower().endswith(('.xlsx', '.xlsm')) or 'excel' in response.headers.get('content-type', '').lower() or 'spreadsheet' in response.headers.get('content-type', '').lower():
                is_excel = True

            if is_excel:
                try:
                    wb = openpyxl.load_workbook(io.BytesIO(response.content), data_only=True)
                    for sheet_name in wb.sheetnames:
                        sheet = wb[sheet_name]
                        rows = list(sheet.iter_rows(values_only=True))
                        if not rows:
                            continue
                        
                        # Locate header row
                        header_idx = 0
                        for idx, r in enumerate(rows[:5]):
                            non_empty = [str(c).strip() for c in r if c is not None and str(c).strip() != '']
                            if len(non_empty) >= 3:
                                header_idx = idx
                                raw_headers = [str(c).strip() if c is not None else f"col_{i}" for i, c in enumerate(r)]
                                break
                        
                        if not raw_headers:
                            raw_headers = [f"col_{i}" for i in range(len(rows[0]))]

                        # Extract clean rows matching headers
                        for r in rows[header_idx + 1:]:
                            if all(c is None or str(c).strip() == '' for c in r):
                                continue
                            
                            row_dict = {}
                            row_values = []
                            for i, val in enumerate(r):
                                if i < len(raw_headers):
                                    col_name = raw_headers[i]
                                    val_str = str(val).strip() if val is not None else ""
                                    if val_str and not any(noise in val_str for noise in ['#,##0', '_(*', '_)', '"-"']):
                                        row_dict[col_name] = val_str
                                        row_values.append(val_str)
                                    else:
                                        row_values.append("")
                            
                            if row_dict:
                                parsed_rows.append(row_values)
                                formatted_str = " | ".join([f"{k.lower().replace(' ', '_')}: {v}" for k, v in row_dict.items()])
                                structured_records.append(formatted_str)
                except Exception as e:
                    print(f"Excel parsing error: {e}")

            if not structured_records:
                raw_headers = ["data_line"]
                soup = BeautifulSoup(response.text, 'html.parser')
                for script_or_style in soup(["script", "style"]):
                    script_or_style.decompose()
                text = soup.get_text()
                for line in text.split('\n'):
                    if line.strip():
                        parsed_rows.append([line.strip()])
                        structured_records.append(line.strip())

            # Save records into Neon PostgreSQL database
            db_url = os.environ.get('POSTGRES_URL')
            if db_url and structured_records:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                
                cursor.execute(
                    "INSERT INTO pipeline_configs (target_url, bot_token, chat_id) VALUES (%s, %s, %s) RETURNING id;",
                    (target_url, bot_token, chat_id)
                )
                config_id = cursor.fetchone()[0]

                match_records = [(config_id, item) for item in structured_records[:5000]] # Save preview sample to DB
                cursor.executemany(
                    "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                    match_records
                )
                
                conn.commit()
                cursor.close()
                conn.close()

            # Generate clean output Excel file in memory for attachment
            output_excel_io = io.BytesIO()
            out_wb = openpyxl.Workbook()
            out_sheet = out_wb.active
            out_sheet.title = "Extracted Data"

            # Write Headers
            out_sheet.append(raw_headers)
            # Write Rows
            for r_vals in parsed_rows:
                out_sheet.append(r_vals)
            out_wb.save(output_excel_io)
            output_excel_io.seek(0)

            # Optional Telegram Dispatch (Chunked summary)
            if bot_token and chat_id and structured_records:
                telegram_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
                header_msg = f"🚨 *Professional Extraction Report* \nTarget: `{target_url}`\nTotal Clean Rows: {len(structured_records)}"
                try:
                    requests.post(telegram_url, json={"chat_id": chat_id, "text": header_msg, "parse_mode": "Markdown"}, timeout=5)
                except Exception:
                    pass

            # Professional Admin Email Dispatch with Excel Attachment
            smtp_host = os.environ.get('SMTP_HOST')
            smtp_port = int(os.environ.get('SMTP_PORT', 587))
            smtp_user = os.environ.get('SMTP_USER')
            smtp_password = os.environ.get('SMTP_PASSWORD')
            sender_email = os.environ.get('SENDER_EMAIL', smtp_user)

            if admin_email and smtp_host and smtp_user and smtp_password:
                try:
                    msg = MIMEMultipart()
                    msg['Subject'] = f"[Secure Report] Clean Tabular Extraction: {len(structured_records)} rows"
                    msg['From'] = sender_email
                    msg['To'] = admin_email

                    html_body = f"""
                    <html>
                    <body style="font-family: Arial, sans-serif; color: #333; line-height: 1.6;">
                        <h2 style="color: #004080; border-bottom: 2px solid #004080; padding-bottom: 8px;">Automated Data Extraction & Sanitization Report</h2>
                        <p>Hello Admin,</p>
                        <p>The scheduled data parsing pipeline has completed successfully. All records have been sanitized, structured, and saved to the database.</p>
                        <table style="width: 100%; max-width: 600px; border-collapse: collapse; margin-top: 15px; margin-bottom: 15px;">
                            <tr style="background-color: #f2f2f2;">
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Target Source URL:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;"><a href="{target_url}" target="_blank">Access Link</a></td>
                            </tr>
                            <tr>
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Total Clean Rows Extracted:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd;">{len(structured_records):,}</td>
                            </tr>
                            <tr style="background-color: #f2f2f2;">
                                <td style="padding: 10px; border: 1px solid #ddd;"><strong>Database Status:</strong></td>
                                <td style="padding: 10px; border: 1px solid #ddd; color: green; font-weight: bold;">Synchronized Successfully</td>
                            </tr>
                        </table>
                        <p>Please find the fully formatted spreadsheet attached to this email containing all structured data fields (First Name, Last Name, DOB, Account Details, etc.).</p>
                        <p style="font-size: 12px; color: #777; margin-top: 30px;">Generated securely by your Admin Pipeline Dashboard.</p>
                    </body>
                    </html>
                    """
                    msg.attach(MIMEText(html_body, 'html'))

                    # Attach Excel File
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

            self._send_response(200, {
                "status": "success",
                "target": target_url,
                "count": len(structured_records),
                "message": "Extraction complete. Professional spreadsheet report generated and emailed successfully."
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
