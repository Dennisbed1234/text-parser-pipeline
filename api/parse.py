from http.server import BaseHTTPRequestHandler
import json
import os
import re
import io
import requests
from bs4 import BeautifulSoup
import openpyxl
import psycopg2

class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        try:
            db_url = os.environ.get('POSTGRES_URL')
            if not db_url:
                self._send_response(500, {"error": "Database URL not configured"})
                return

            conn = psycopg2.connect(db_url)
            cursor = conn.cursor()
            
            cursor.execute("""
                SELECT c.id, c.target_url, c.created_at, array_agg(r.matched_item) as matches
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
                    "matches": row[3] if row[3][0] is not None else []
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
            
            if not target_url:
                self._send_response(400, {"error": "Missing target URL"})
                return

            # Upgraded browser headers to bypass 403 blocks & firewalls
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

            page_text = ""
            
            # Determine if target is an Excel spreadsheet or standard web page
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
                                    page_text += str(cell) + " "
                except Exception:
                    # Fallback: if openpyxl fails, treat content as text/HTML
                    soup = BeautifulSoup(response.text, 'html.parser')
                    for script_or_style in soup(["script", "style"]):
                        script_or_style.decompose()
                    page_text = soup.get_text()
            else:
                # Standard HTML / text parsing
                soup = BeautifulSoup(response.text, 'html.parser')
                for script_or_style in soup(["script", "style"]):
                    script_or_style.decompose()
                page_text = soup.get_text()

            # Regex extraction for email patterns
            pattern = r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+'
            raw_matches = re.findall(pattern, page_text)

            unique_matches = []
            seen = set()
            for match in raw_matches:
                cleaned = match.strip().lower()
                if cleaned not in seen:
                    seen.add(cleaned)
                    unique_matches.append(cleaned)

            # Save results to Neon PostgreSQL database
            db_url = os.environ.get('POSTGRES_URL')
            if db_url and unique_matches:
                try:
                    conn = psycopg2.connect(db_url)
                    cursor = conn.cursor()
                    
                    cursor.execute(
                        "INSERT INTO pipeline_configs (target_url, bot_token, chat_id) VALUES (%s, %s, %s) RETURNING id;",
                        (target_url, bot_token, chat_id)
                    )
                    config_id = cursor.fetchone()[0]

                    match_records = [(config_id, item) for item in unique_matches]
                    cursor.executemany(
                        "INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);",
                        match_records
                    )
                    
                    conn.commit()
                    cursor.close()
                    conn.close()
                except Exception as db_err:
                    print(f"Database sync error: {db_err}")

            # Send Telegram alert with explicit debugging logs
            if bot_token and chat_id and unique_matches:
                message = f"Extraction Report for {target_url} ({len(unique_matches)} found):\n" + "\n".join(unique_matches)
                telegram_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
                try:
                    tg_response = requests.post(telegram_url, json={"chat_id": chat_id, "text": message}, timeout=5)
                    print(f"Telegram API Status: {tg_response.status_code}, Response: {tg_response.text}")
                except Exception as tg_err:
                    print(f"Telegram failed explicitly: {tg_err}")

            self._send_response(200, {
                "status": "success",
                "target": target_url,
                "matches": unique_matches,
                "count": len(unique_matches)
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

