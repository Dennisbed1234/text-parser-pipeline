from http.server import BaseHTTPRequestHandler
import json
import re
import requests
from bs4 import BeautifulSoup

class handler(BaseHTTPRequestHandler):
    def do_POST(self):
        try:
            content_length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(content_length)
            data = json.loads(body.decode('utf-8'))
            
            target_url = data.get('url', '')
            bot_token = data.get('bot_token', '')
            chat_id = data.get('chat_id', '')
            
            if not target_url:
                self._send_response(400, {"error": "Missing target URL"})
                return

            # Method 1: Robust Fetching with Browser Spoofing Headers
            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
            }

            response = requests.get(target_url, headers=headers, timeout=12)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            # Method 2: Precise Parsing, Script Stripping, & Regex Extraction
            soup = BeautifulSoup(response.text, 'html.parser')
            for script_or_style in soup(["script", "style"]):
                script_or_style.decompose()

            page_text = soup.get_text()

            # Regex pattern targeting structural strings containing '@'
            pattern = r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+'
            raw_matches = re.findall(pattern, page_text)

            # Clean and deduplicate results
            unique_matches = []
            seen = set()
            for match in raw_matches:
                cleaned = match.strip().lower()
                if cleaned not in seen:
                    seen.add(cleaned)
                    unique_matches.append(cleaned)

            # Method 3: Automated Telegram Notification Relay
            if bot_token and chat_id and unique_matches:
                message = f"Extraction Report for {target_url}:\n" + "\n".join(unique_matches)
                telegram_url = f"https://api.telegram.org/bot{bot_token}/sendMessage"
                try:
                    requests.post(telegram_url, json={"chat_id": chat_id, "text": message}, timeout=5)
                except Exception:
                    pass # Non-blocking alert failure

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
