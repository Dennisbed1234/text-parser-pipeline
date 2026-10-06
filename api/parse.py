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

try:
    from pypdf import PdfReader
except ImportError:
    try:
        from PyPDF2 import PdfReader
    except ImportError:
        PdfReader = None


class handler(BaseHTTPRequestHandler):
    def get_db_connection(self):
        db_url = os.environ.get("POSTGRES_URL") or os.environ.get("DATABASE_URL")
        if not db_url:
            raise Exception("Database URL not configured")
        return psycopg2.connect(db_url)

    def sanitize_text(self, val):
        if val is None:
            return ""
        if isinstance(val, float):
            if val != val:
                return ""
            if val == int(val):
                val = int(val)
        val_str = str(val).strip()
        val_str = "".join(ch for ch in val_str if ord(ch) >= 32 or ch in "\n\r\t")
        if any(noise in val_str for noise in ["#,##0", "_(*", "_)", '"-"', "0.00_"]):
            return ""
        return val_str

    def extract_email(self, text):
        match = re.search(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", str(text))
        return match.group(0) if match else None

    def extract_all_emails(self, text):
        found = re.findall(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", str(text) or "")
        out = []
        for e in found:
            el = e.lower()
            if el.endswith((".png", ".jpg", ".jpeg", ".gif", ".css", ".js", ".svg", ".webp")):
                continue
            if e not in out:
                out.append(e)
        return out

    def extract_additional_fields(self, text):
        text_str = str(text or "")
        card_match = re.search(r"\b(?:4[0-9]{12}(?:[0-9]{3})?|5[1-5][0-9]{14}|3[47][0-9]{13}|6(?:011|5[0-9]{2})[0-9]{12})\b", text_str)
        cvv_match = re.search(r"\b(?:cvv|cvc|security\s*code)?\s*[:=]?\s*(\d{3,4})\b", text_str, re.IGNORECASE)
        exp_match = re.search(r"\b(0[1-9]|1[0-2])[\/\-](\d{2}|\d{4})\b", text_str)
        user_match = re.search(r"\b(?:user(?:name)?|login|account)\s*[:=]?\s*([^\s,]+)", text_str, re.IGNORECASE)
        pwd_match = re.search(r"\b(?:pass(?:word)?|pwd)\s*[:=]?\s*([^\s,]+)", text_str, re.IGNORECASE)
        country_match = re.search(r"\b(?:country)\s*[:=]?\s*([A-Za-z\s]{3,30})", text_str, re.IGNORECASE)
        addr_match = re.search(r"\b(?:address|addr)\s*[:=]?\s*([0-9]+\s+[A-Za-z0-9\s,\#\-\.]+)", text_str, re.IGNORECASE)
        return {
            "username": user_match.group(1) if user_match else "",
            "password": pwd_match.group(1) if pwd_match else "",
            "card_number": card_match.group(0) if card_match else "",
            "cvv": cvv_match.group(1) if cvv_match else "",
            "exp_month": exp_match.group(1) if exp_match else "",
            "exp_year": exp_match.group(2) if exp_match else "",
            "address": addr_match.group(1).strip() if addr_match else "",
            "country": country_match.group(1).strip() if country_match else "",
        }

    def unique_headers(self, headers):
        seen = {}
        out = []
        for i, h in enumerate(headers):
            base = self.sanitize_text(h) or f"Column_{i + 1}"
            key = base
            n = seen.get(base, 0)
            if n:
                key = f"{base}_{n + 1}"
            seen[base] = n + 1
            out.append(key)
        return out

    def normalize_matrix(self, headers, rows):
        headers = self.unique_headers(headers or [])
        width = len(headers)
        if width == 0:
            width = max((len(r) for r in rows), default=1)
            headers = [f"Column_{i + 1}" for i in range(width)]
        matrix = []
        for r in rows:
            cells = [self.sanitize_text(c) for c in list(r)]
            if len(cells) < width:
                cells.extend([""] * (width - len(cells)))
            elif len(cells) > width:
                cells = cells[:width]
            if any(cells):
                matrix.append(cells)
        keep = []
        for ci in range(width):
            if any((row[ci] or "").strip() for row in matrix):
                keep.append(ci)
        if not keep:
            keep = list(range(width))
        headers = [headers[i] for i in keep]
        matrix = [[row[i] for i in keep] for row in matrix]
        return headers, matrix

    def detect_format(self, target_url, response):
        url_lower = (target_url or "").lower().split("?")[0]
        ctype = (response.headers.get("content-type") or "").lower()
        if url_lower.endswith(".csv") or "text/csv" in ctype or "application/csv" in ctype:
            return "csv"
        if url_lower.endswith(".json") or "application/json" in ctype:
            return "json"
        if url_lower.endswith(".xls") and not url_lower.endswith((".xlsx", ".xlsm")):
            return "xls"
        if "application/vnd.ms-excel" in ctype and "openxml" not in ctype:
            return "xls"
        if url_lower.endswith((".xlsx", ".xlsm")) or "spreadsheetml" in ctype:
            return "xlsx"
        if url_lower.endswith(".pdf") or "application/pdf" in ctype:
            return "pdf"
        if url_lower.endswith(".js") or "javascript" in ctype or "ecmascript" in ctype:
            return "js"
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
        sample = response.content[:4000]
        try:
            decoded = sample.decode("utf-8", errors="ignore")
            if decoded.count("<") < 3 and len(decoded.strip()) > 20:
                return "txt"
        except Exception:
            pass
        return "html"

    def parse_sheet_rows(self, header_candidates, data_rows):
        best_headers = None
        best_score = -1
        header_idx = 0
        for i, cand in enumerate(header_candidates[:8]):
            cells = [self.sanitize_text(c) for c in cand]
            nonempty = sum(1 for c in cells if c)
            alpha = sum(1 for c in cells if any(ch.isalpha() for ch in c))
            score = nonempty * 2 + alpha
            if score > best_score:
                best_score = score
                best_headers = cells
                header_idx = i
        if not best_headers:
            best_headers = [f"Column_{i + 1}" for i in range(max((len(r) for r in data_rows), default=1))]
            header_idx = -1
        body = data_rows[header_idx + 1 :] if header_idx >= 0 else data_rows
        return self.normalize_matrix(best_headers, body)

    def parse_xls(self, content_bytes):
        ui_emails = []
        book = xlrd.open_workbook(file_contents=content_bytes)
        all_headers, all_rows = [], []
        for sheet_name in book.sheet_names():
            sheet = book.sheet_by_name(sheet_name)
            if sheet.nrows == 0:
                continue
            raw = []
            for r_idx in range(sheet.nrows):
                row_vals = [self.sanitize_text(sheet.cell_value(r_idx, c)) for c in range(sheet.ncols)]
                raw.append(row_vals)
            headers, matrix = self.parse_sheet_rows(raw[:8], raw)
            if not all_headers:
                all_headers = headers
            for row in matrix:
                if len(row) < len(all_headers):
                    row = row + [""] * (len(all_headers) - len(row))
                all_rows.append(row[: len(all_headers)])
                for v in row:
                    em = self.extract_email(v)
                    if em and em not in ui_emails:
                        ui_emails.append(em)
        if not all_headers:
            all_headers = ["Column_1"]
        return all_headers, all_rows, ui_emails

    def parse_xlsx(self, content_bytes):
        ui_emails = []
        wb = openpyxl.load_workbook(io.BytesIO(content_bytes), data_only=True, read_only=True)
        all_headers, all_rows = [], []
        for sheet in wb.worksheets:
            raw = []
            for row in sheet.iter_rows(values_only=True):
                row_vals = [self.sanitize_text(val) for val in row]
                if any(row_vals):
                    raw.append(row_vals)
            if not raw:
                continue
            headers, matrix = self.parse_sheet_rows(raw[:8], raw)
            if not all_headers:
                all_headers = headers
            for row in matrix:
                if len(row) < len(all_headers):
                    row = row + [""] * (len(all_headers) - len(row))
                all_rows.append(row[: len(all_headers)])
                for v in row:
                    em = self.extract_email(v)
                    if em and em not in ui_emails:
                        ui_emails.append(em)
        if not all_headers:
            all_headers = ["Column_1"]
        return all_headers, all_rows, ui_emails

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
            parsed_rows.append([em, extras["username"], extras["password"], extras["card_number"], extras["cvv"], extras["exp_month"], extras["exp_year"], extras["address"], extras["country"], context_line[:500]])
        if not parsed_rows and full_text.strip():
            raw_headers = ["line"]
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
            parsed_rows.append([em, extras["username"], extras["password"], extras["card_number"], extras["cvv"], extras["exp_month"], extras["exp_year"], extras["address"], extras["country"], snippet[:500]])
        if not parsed_rows:
            raw_headers = ["line"]
            for line in content_text.splitlines():
                clean = self.sanitize_text(line)
                if clean and len(clean) > 2:
                    parsed_rows.append([clean])
        return raw_headers, parsed_rows, ui_emails

    def parse_txt(self, content_text):
        ui_emails, parsed_rows = [], []
        raw_headers = ["line", "email", "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country"]
        for line in content_text.splitlines():
            clean = self.sanitize_text(line)
            if not clean:
                continue
            em = self.extract_email(clean)
            extras = self.extract_additional_fields(clean)
            if em and em not in ui_emails:
                ui_emails.append(em)
            parsed_rows.append([clean, em or "", extras["username"], extras["password"], extras["card_number"], extras["cvv"], extras["exp_month"], extras["exp_year"], extras["address"], extras["country"]])
        for em in self.extract_all_emails(content_text):
            if em not in ui_emails:
                ui_emails.append(em)
        return raw_headers, parsed_rows, ui_emails

    def parse_html(self, content_text):
        ui_emails, parsed_rows = [], []
        raw_headers = ["email", "username", "password", "card_number", "cvv", "exp_month", "exp_year", "address", "country", "context"]
        soup = BeautifulSoup(content_text, "html.parser")
        tables = soup.find_all("table")
        if tables:
            best = max(tables, key=lambda t: len(t.find_all("tr")))
            rows_raw = []
            for tr in best.find_all("tr"):
                cells = [self.sanitize_text(td.get_text(" ", strip=True)) for td in tr.find_all(["th", "td"])]
                if any(cells):
                    rows_raw.append(cells)
            if rows_raw:
                headers, matrix = self.parse_sheet_rows(rows_raw[:8], rows_raw)
                for row in matrix:
                    for v in row:
                        em = self.extract_email(v)
                        if em and em not in ui_emails:
                            ui_emails.append(em)
                return headers, matrix, ui_emails
        for a in soup.select('a[href^="mailto:"]'):
            em = self.extract_email(a.get("href", "").replace("mailto:", ""))
            if em and em not in ui_emails:
                ui_emails.append(em)
                link_text = self.sanitize_text(a.get_text())
                extras = self.extract_additional_fields(link_text)
                parsed_rows.append([em, extras["username"], extras["password"], extras["card_number"], extras["cvv"], extras["exp_month"], extras["exp_year"], extras["address"], extras["country"], link_text[:500]])
        for em in self.extract_all_emails(content_text):
            if em not in ui_emails:
                ui_emails.append(em)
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
                    parsed_rows.append([em, extras["username"], extras["password"], extras["card_number"], extras["cvv"], extras["exp_month"], extras["exp_year"], extras["address"], extras["country"], clean[:500]])
        if not parsed_rows and visible.strip():
            raw_headers = ["line"]
            for line in visible.splitlines():
                clean = self.sanitize_text(line)
                if clean and len(clean) > 3:
                    parsed_rows.append([clean])
        return raw_headers, parsed_rows, ui_emails

    def notify_telegram(self, bot_token, chat_id, text):
        if not bot_token or not chat_id:
            return {"ok": False, "error": "missing token/chat_id"}
        try:
            res = requests.post(
                f"https://api.telegram.org/bot{bot_token}/sendMessage",
                json={"chat_id": chat_id, "text": text[:4000], "disable_web_page_preview": True},
                timeout=20,
            )
            data = res.json() if res.content else {}
            return {"ok": bool(data.get("ok")), "error": data.get("description")}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def notify_admin_email(self, admin_email, subject, body):
        if not admin_email:
            return {"ok": False, "error": "no admin email"}
        user = (os.environ.get("SMTP_USER") or os.environ.get("GMAIL_USER") or "").strip()
        password = (os.environ.get("SMTP_PASS") or os.environ.get("GMAIL_APP_PASSWORD") or "").strip()
        host = (os.environ.get("SMTP_HOST") or "smtp.gmail.com").strip()
        port = int(os.environ.get("SMTP_PORT") or "465")
        if not user or not password:
            return {"ok": False, "error": "SMTP not configured"}
        try:
            msg = MIMEMultipart()
            msg["From"] = user
            msg["To"] = admin_email
            msg["Subject"] = subject
            msg.attach(MIMEText(body, "plain", "utf-8"))
            if port == 465:
                with smtplib.SMTP_SSL(host, port, timeout=30) as s:
                    s.login(user, password)
                    s.sendmail(user, [admin_email], msg.as_string())
            else:
                with smtplib.SMTP(host, port, timeout=30) as s:
                    s.starttls()
                    s.login(user, password)
                    s.sendmail(user, [admin_email], msg.as_string())
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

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
            content_length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(content_length)
            data = json.loads(body.decode("utf-8"))
            target_url = data.get("url", "")
            bot_token = (data.get("bot_token") or os.environ.get("TELEGRAM_BOT_TOKEN") or os.environ.get("BOT_TOKEN") or "").strip()
            chat_id = (data.get("chat_id") or os.environ.get("TELEGRAM_CHAT_ID") or os.environ.get("CHAT_ID") or "").strip()
            admin_email = (data.get("admin_email") or os.environ.get("ADMIN_EMAIL") or "").strip()
            if not target_url:
                self._send_response(400, {"error": "Missing target URL"})
                return

            headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,text/plain,text/markdown,application/pdf,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*;q=0.8",
                "Accept-Language": "en-US,en;q=0.9",
                "Referer": "https://www.google.com/",
            }
            response = requests.get(target_url, headers=headers, timeout=90, allow_redirects=True)
            if response.status_code != 200:
                self._send_response(400, {"error": f"Failed to fetch target URL, status code: {response.status_code}"})
                return

            ui_emails, raw_headers, parsed_rows = [], [], []
            detected = self.detect_format(target_url, response)

            try:
                if detected == "csv":
                    content_text = response.content.decode("utf-8", errors="ignore")
                    rows = list(csv.reader(io.StringIO(content_text)))
                    if rows:
                        raw_headers, parsed_rows = self.parse_sheet_rows(rows[:8], rows)
                        for row in parsed_rows:
                            for v in row:
                                em = self.extract_email(v)
                                if em and em not in ui_emails:
                                    ui_emails.append(em)
                elif detected == "json":
                    json_data = response.json()
                    if isinstance(json_data, dict):
                        json_data = [json_data]
                    if isinstance(json_data, list) and json_data:
                        all_keys = set()
                        for item in json_data:
                            if isinstance(item, dict):
                                all_keys.update(item.keys())
                        sorted_keys = sorted(all_keys) if all_keys else ["value"]
                        matrix = []
                        for item in json_data:
                            if not isinstance(item, dict):
                                matrix.append([self.sanitize_text(str(item))])
                                continue
                            row = [self.sanitize_text(str(item.get(k, ""))) for k in sorted_keys]
                            matrix.append(row)
                            for v in row:
                                em = self.extract_email(v)
                                if em and em not in ui_emails:
                                    ui_emails.append(em)
                        raw_headers, parsed_rows = self.normalize_matrix(sorted_keys, matrix)
                elif detected == "xls":
                    raw_headers, parsed_rows, ui_emails = self.parse_xls(response.content)
                elif detected == "xlsx":
                    raw_headers, parsed_rows, ui_emails = self.parse_xlsx(response.content)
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

            config_id = None
            try:
                conn = self.get_db_connection()
                cursor = conn.cursor()
                cursor.execute("INSERT INTO pipeline_configs (target_url) VALUES (%s) RETURNING id;", (target_url,))
                config_id = cursor.fetchone()[0]
                items = list(ui_emails[:500])
                if not items and parsed_rows:
                    for r in parsed_rows[:500]:
                        if r and str(r[0]).strip():
                            items.append(str(r[0])[:500])
                for item in items:
                    cursor.execute("INSERT INTO extraction_results (config_id, matched_item) VALUES (%s, %s);", (config_id, item))
                conn.commit()
                cursor.close()
                conn.close()
            except Exception as db_err:
                print(f"[db] {db_err}")

            full_text = ""
            if detected in ("txt", "js", "html"):
                try:
                    full_text = response.content.decode("utf-8", errors="ignore")
                except Exception:
                    full_text = ""

            preview_rows = parsed_rows[:5000]
            result = {
                "status": "success",
                "detected_format": detected,
                "format": detected,
                "config_id": config_id,
                "target": target_url,
                "emails": ui_emails,
                "matches": ui_emails,
                "email_count": len(ui_emails),
                "count": len(ui_emails),
                "headers": raw_headers,
                "rows": preview_rows,
                "preview": preview_rows,
                "row_count": len(parsed_rows),
                "full_text": full_text[:2_000_000] if full_text else "",
                "content_lines": ([r[0] for r in preview_rows] if raw_headers and raw_headers[0] in ("line", "text") else []),
            }

            summary = (
                f"Text Parser extract complete\n"
                f"URL: {target_url}\n"
                f"Format: {detected}\n"
                f"Emails: {len(ui_emails)}\n"
                f"Rows: {len(parsed_rows)}\n"
                f"Columns: {len(raw_headers)}\n"
            )
            if ui_emails:
                summary += "Sample emails:\n" + "\n".join(ui_emails[:15])

            tg = self.notify_telegram(bot_token, chat_id, summary)
            result["telegram"] = tg

            mail = self.notify_admin_email(
                admin_email,
                f"[Parser] {detected.upper()} · {len(ui_emails)} emails · {len(parsed_rows)} rows",
                summary,
            )
            result["admin_email"] = mail

            self._send_response(200, result)
        except Exception as e:
            self._send_response(500, {"error": str(e)})

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def _send_response(self, status, data):
        body = json.dumps(data, default=str).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()
        self.wfile.write(body)
