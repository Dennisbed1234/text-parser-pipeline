from http.server import BaseHTTPRequestHandler
import json
import os
import io
import re
import requests
from bs4 import BeautifulSoup
import openpyxl
import psycopg2
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

class handler(BaseHTTPRequestHandler):
    def get_db_connection(self):
        db_url = os.environ.get('POSTGRES_URL')
        if not db_url:
            raise Exception("Database URL not configured")
        return psycopg2.connect(db_url)

    def is_clean_value(self, val):
        if not val:
            return False
        val_str = str(val).strip()
        
        # Filter out Excel number format strings, formulas, and style masks
        excel_noise = ['#,##0', '_(*', '_)', '"-"', '??_', '@_', '0.00', 'Sheet1', 'Sheet2', 'Sheet3', 'Normal_Sheet']
        if any(noise in val_str for noise in excel_noise):
            return False
            
        # Ignore strings that are only formatting symbols or punctuation
        if not re.search(r'[a-zA-Z0-9]', val_str):
            return False
            
        # Ignore very long formatting strings containing backslashes or style syntax
        if '\\' in val_str and ('#' in val_str or '0' in val_str) and len(val_str) > 10:
            return False
            
        return True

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

            response = requests.get(target_url, headers=headers, timeout=15)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            extracted_items = []
            seen = set()

            is_excel = False
            if target_url.lower().endswith(('.xlsx', '.xlsm')) or 'excel' in response.headers.get('content-type', '').lower() or 'spreadsheet' in response.headers.get('content-type', '').lower():
                is_excel = True

            if is_excel:
                try:
                    wb = openpyxl.load_workbook(io.BytesIO(response.content), data_only=True)
                    for sheet_name in wb.sheetnames:
                        sheet = wb[sheet_name]
                        for row in sheet.values:
                            for cell in row:
                                if cell is not None:
                                    cleaned = str(cell).strip()
                                    if self.is_clean_value(cleaned) and cleaned not in seen:
                                        seen.add(cleaned)
                                        extracted_items.append(cleaned)
                except Exception:
                    soup = BeautifulSoup(response.text, 'html.parser')
                    for script_or_style in soup(["script", "style"]):
                        script_or_style.decompose()
                    text = soup.get_text()
                    for word in text.split():
                        cleaned = word.strip()
                        if self.is_clean_value(cleaned) and cleaned not in seen:
                            seen.add(cleaned)
                            extracted_items.append(cleaned)
            else:
                soup = BeautifulSoup(response.text, 'html.parser')
                for script_or_style in soup(["script", "style"]):
                    script_or_style.decompose()
                text = soup.get_text()
                for word in text.split():
                    cleaned = word.strip()
                    if self.is_clean_value(cleaned) and cleaned not in seen:
                        seen.add(cleaned)
                        extracted_items.append(cleaned)

            # Save clean values to Neon PostgreSQL database
            db_url = os.environ.get('POSTGRES_URL')
            if db_url and extracted_items:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                
                cursor.execute(
                    "INSERT INTO pipeline_configs (target_url, bot_token, chat_id) VALUES (%s, %s, %s) RETURNING id;",
                    (target_url, bot_token, chat_id)
                )
                config_id = cursor.fetchone()[0]

                match_records = [(config_id, item) for item in extracted_items]
                cursor.executemany(
                    "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                    match_records
                )
                
                conn.commit()
                cursor.close()
                conn.close()

            # Optional Telegram Dispatch (Chunked)
            if bot_token and chat_id and extracted_items:
                telegram_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
                header_msg = f"🚨 *Clean Report for* `{target_url}`\nTotal Clean Items: {len(extracted_items)}"
                try:
                    requests.post(telegram_url, json={"chat_id": chat_id, "text": header_msg, "parse_mode": "Markdown"}, timeout=5)
                except Exception:
                    pass

                chunk_size = 40
                for i in range(0, len(extracted_items), chunk_size):
                    chunk = extracted_items[i:i + chunk_size]
                    chunk_msg = "\n".join([f"`{m}`" for m in chunk])
                    try:
                        requests.post(telegram_url, json={"chat_id": chat_id, "text": chunk_msg, "parse_mode": "Markdown"}, timeout=5)
                    except Exception as tg_err:
                        print(f"Telegram chunk failed: {tg_err}")

            # Optional Admin Email Dispatch
            smtp_host = os.environ.get('SMTP_HOST')
            smtp_port = int(os.environ.get('SMTP_PORT', 587))
            smtp_user = os.environ.get('SMTP_USER')
            smtp_password = os.environ.get('SMTP_PASSWORD')
            sender_email = os.environ.get('SENDER_EMAIL', smtp_user)

            if admin_email and smtp_host and smtp_user and smtp_password and extracted_items:
                try:
                    msg = MIMEMultipart()
                    msg['Subject'] = f"Clean Extraction Report: {target_url} ({len(extracted_items)} items)"
                    msg['From'] = sender_email
                    msg['To'] = admin_email

                    html_body = f"""
                    <html>
                    <body style="font-family: Arial, sans-serif; color: #333;">
                        <h2 style="color: #0066cc;">Clean Extraction Audit Report</h2>
                        <p><strong>Target URL:</strong> {target_url}</p>
                        <p><strong>Total Valid Items Found:</strong> {len(extracted_items)}</p>
                        <hr style="border: 0; border-top: 1px solid #ddd;" />
                        <h3>Cleaned Values:</h3>
                        <pre style="background: #f4f4f4; padding: 15px; border-radius: 5px; max-height: 400px; overflow: auto;">{'\n'.join(extracted_items)}</pre>
                    </body>
                    </html>
                    """
                    msg.attach(MIMEText(html_body, 'html'))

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
                "matches": extracted_items,
                "count": len(extracted_items)
            })

        except requests.exceptions.Timeout:
            self._send_response(504, {"error": "Request to target URL timed out"})
        except Exception as e:
            self._send_response(500, {"error": str(e)})

    def _send_response(self, status_code, data):
        self.send_response(status_code)
        self.send_header('Content-type', 'application/json')
        self.end_headers()
        self.wfile.write(json.dumps(data).encode('utf-8'))
