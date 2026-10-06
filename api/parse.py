from http.server import BaseHTTPRequestHandler
import json
import csv
import os
import io
import re
import base64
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

    def magic_format(self, content, filename_hint=""):
        if not content:
            return None
        head = content[:16]
        name = (filename_hint or "").lower().split("?")[0]
        if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            return "xls"
        if head[:2] == b"PK":
            if name.endswith((".xlsx", ".xlsm")):
                return "xlsx"
            sample = content[:8000]
            if b"xl/" in sample or b"workbook.xml" in sample or b"[Content_Types].xml" in sample:
                return "xlsx"
            return "xlsx" if not name.endswith((".docx", ".zip")) else None
        if head[:4] == b"%PDF":
            return "pdf"
        if head[:1] in (b"{", b"["):
            return "json"
        low = content[:800].lstrip().lower()
        if low.startswith(b"<!doctype") or low.startswith(b"<html") or b"<html" in low[:200]:
            return "html"
        if name.endswith(".csv"):
            return "csv"
        if name.endswith((".txt", ".text", ".md", ".markdown", ".log")):
            return "txt"
        if name.endswith(".js"):
            return "js"
        if name.endswith(".pdf"):
            return "pdf"
        if name.endswith(".xls") and not name.endswith((".xlsx", ".xlsm")):
            return "xls"
        if name.endswith((".xlsx", ".xlsm")):
            return "xlsx"
        return None

    def is_blocked_body(self, content, status_code, headers):
        if status_code in (401, 403, 429, 503):
            return True, f"HTTP {status_code} (access blocked)"
        h = {k.lower(): str(v).lower() for k, v in (headers or {}).items()}
        if h.get("sg-captcha") or "captcha" in h.get("server", ""):
            return True, "SiteGround / host captcha challenge"
        if "cf-ray" in h and status_code in (202, 403, 503):
            return True, "Cloudflare challenge"
        body = content or b""
        low = body[:1600].lower()
        markers = [
            b"sgcaptcha",
            b"/.well-known/sgcaptcha",
            b"sg-captcha",
            b"cf-challenge",
            b"cf-browser-verification",
            b"just a moment",
            b"attention required",
            b"access denied",
            b"bot detection",
            b"verify you are human",
            b"captcha-delivery",
            b"challenge-platform",
            b"checking your browser",
            b"enable javascript and cookies",
            b"ddos-guard",
            b"please wait while we verify",
        ]
        for m in markers:
            if m in low:
                return True, f"Bot protection page ({m.decode('utf-8', errors='ignore')})"
        if status_code == 202 and b"<html" in low:
            return True, "HTTP 202 HTML interstitial (likely bot check)"
        if status_code == 200 and b"<html" in low and len(body) < 8000:
            if any(x in low for x in (b"forbidden", b"blocked", b"captcha", b"robot", b"bot")):
                return True, "HTML block/forbidden page masquerading as 200"
        return False, ""

    def filename_from_response(self, response, target_url):
        try:
            cd = response.headers.get("content-disposition") or response.headers.get("Content-Disposition") or ""
        except Exception:
            cd = ""
        m = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)"?', cd, re.I)
        if m:
            return m.group(1).strip()
        path = (target_url or "").split("?")[0].rstrip("/")
        return path.rsplit("/", 1)[-1] if path else ""

    def _browser_profiles(self):
        """Rotate realistic browser fingerprints to reduce WAF hits."""
        return [
            {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
                ),
                "sec-ch-ua": '"Google Chrome";v="131", "Chromium";v="131", "Not_A Brand";v="24"',
                "sec-ch-ua-mobile": "?0",
                "sec-ch-ua-platform": '"Windows"',
            },
            {
                "User-Agent": (
                    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
                ),
                "sec-ch-ua": '"Chromium";v="130", "Google Chrome";v="130", "Not?A_Brand";v="99"',
                "sec-ch-ua-mobile": "?0",
                "sec-ch-ua-platform": '"macOS"',
            },
            {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:133.0) "
                    "Gecko/20100101 Firefox/133.0"
                ),
            },
            {
                "User-Agent": (
                    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                    "AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.1 Safari/605.1.15"
                ),
            },
            {
                "User-Agent": (
                    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36"
                ),
                "sec-ch-ua": '"Google Chrome";v="129", "Not=A?Brand";v="8", "Chromium";v="129"',
                "sec-ch-ua-mobile": "?0",
                "sec-ch-ua-platform": '"Linux"',
            },
        ]

    def _base_headers(self, profile, for_file=False):
        h = {
            "User-Agent": profile["User-Agent"],
            "Accept-Language": "en-US,en;q=0.9",
            "Accept-Encoding": "gzip, deflate, br",
            "Cache-Control": "no-cache",
            "Pragma": "no-cache",
            "Connection": "keep-alive",
            "Upgrade-Insecure-Requests": "1",
        }
        for k in ("sec-ch-ua", "sec-ch-ua-mobile", "sec-ch-ua-platform"):
            if k in profile:
                h[k] = profile[k]
        if for_file:
            h["Accept"] = (
                "application/octet-stream,application/pdf,"
                "application/vnd.ms-excel,"
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,"
                "text/plain,text/csv,application/json,*/*;q=0.8"
            )
            h["Sec-Fetch-Dest"] = "document"
            h["Sec-Fetch-Mode"] = "navigate"
            h["Sec-Fetch-Site"] = "none"
            h["Sec-Fetch-User"] = "?1"
        else:
            h["Accept"] = (
                "text/html,application/xhtml+xml,application/xml;q=0.9,"
                "image/avif,image/webp,image/apng,*/*;q=0.8"
            )
            h["Sec-Fetch-Dest"] = "document"
            h["Sec-Fetch-Mode"] = "navigate"
            h["Sec-Fetch-Site"] = "none"
            h["Sec-Fetch-User"] = "?1"
        return h

    def _looks_like_file_url(self, url):
        path = (url or "").lower().split("?")[0].rstrip("/")
        return path.endswith((
            ".txt", ".text", ".md", ".markdown", ".log", ".csv", ".json",
            ".pdf", ".xls", ".xlsx", ".xlsm", ".doc", ".docx", ".zip",
            ".js", ".ts", ".py", ".xml", ".tsv",
        ))

    def fetch_url(self, target_url, max_bytes=40_000_000):
        import time
        from urllib.parse import urlparse, quote

        profiles = self._browser_profiles()
        is_file = self._looks_like_file_url(target_url)
        proxy = (
            os.environ.get("HTTPS_PROXY")
            or os.environ.get("HTTP_PROXY")
            or os.environ.get("FETCH_PROXY")
            or ""
        ).strip()
        proxies = {"http": proxy, "https": proxy} if proxy else None

        def one_get(url, profile, referer=None, warm=True, for_file=False):
            h = self._base_headers(profile, for_file=for_file or is_file)
            if referer:
                h["Referer"] = referer
            else:
                try:
                    p = urlparse(url)
                    h["Referer"] = f"{p.scheme}://{p.netloc}/"
                except Exception:
                    h["Referer"] = "https://www.google.com/"
            sess = requests.Session()
            if proxies:
                sess.proxies.update(proxies)
            try:
                p = urlparse(url)
                if warm and p.netloc and "web.archive.org" not in p.netloc and "archive.ph" not in p.netloc:
                    try:
                        sess.get(
                            f"{p.scheme}://{p.netloc}/",
                            headers=h,
                            timeout=15,
                            allow_redirects=True,
                        )
                        time.sleep(0.35)
                    except Exception:
                        pass
            except Exception:
                pass
            r = sess.get(url, headers=h, timeout=90, allow_redirects=True, stream=True)
            chunks = []
            total = 0
            for chunk in r.iter_content(chunk_size=65536):
                if not chunk:
                    continue
                chunks.append(chunk)
                total += len(chunk)
                if total > max_bytes:
                    raise Exception(f"Download exceeds {max_bytes} byte limit")
            content = b"".join(chunks)
            return r, content

        last_err = None
        attempts = []

        for i, profile in enumerate(profiles):
            try:
                r, content = one_get(target_url, profile, warm=(i == 0), for_file=is_file)
                blocked, reason = self.is_blocked_body(content, r.status_code, r.headers)
                attempts.append({
                    "url": target_url,
                    "status": r.status_code,
                    "bytes": len(content),
                    "blocked": blocked,
                    "reason": reason,
                    "ua": profile["User-Agent"][:48],
                })
                if r.status_code == 200 and not blocked:
                    fname = self.filename_from_response(r, target_url)
                    mag = self.magic_format(content, fname)
                    if mag != "html" or not is_file:
                        return {
                            "content": content,
                            "final_url": str(r.url),
                            "status": r.status_code,
                            "headers": dict(r.headers),
                            "source": "origin",
                            "filename": fname,
                            "blocked_reason": None,
                            "attempts": attempts,
                        }
                    blocked, reason = True, "Expected binary/text file but received HTML"
                    attempts[-1]["blocked"] = True
                    attempts[-1]["reason"] = reason
                else:
                    last_err = reason or f"HTTP {r.status_code}"
                if r.status_code in (403, 429, 503) or blocked:
                    time.sleep(0.6 + i * 0.25)
            except Exception as e:
                last_err = str(e)
                attempts.append({"url": target_url, "error": str(e), "ua": profile["User-Agent"][:48]})

        try:
            minimal = {
                "User-Agent": profiles[0]["User-Agent"],
                "Accept": "*/*",
            }
            sess = requests.Session()
            if proxies:
                sess.proxies.update(proxies)
            r = sess.get(target_url, headers=minimal, timeout=60, allow_redirects=True, stream=True)
            chunks, total = [], 0
            for chunk in r.iter_content(chunk_size=65536):
                if not chunk:
                    continue
                chunks.append(chunk)
                total += len(chunk)
                if total > max_bytes:
                    raise Exception(f"Download exceeds {max_bytes} byte limit")
            content = b"".join(chunks)
            blocked, reason = self.is_blocked_body(content, r.status_code, r.headers)
            attempts.append({
                "url": target_url,
                "status": r.status_code,
                "bytes": len(content),
                "blocked": blocked,
                "reason": reason,
                "ua": "minimal",
            })
            if r.status_code == 200 and not blocked:
                fname = self.filename_from_response(r, target_url)
                mag = self.magic_format(content, fname)
                if mag != "html" or not is_file:
                    return {
                        "content": content,
                        "final_url": str(r.url),
                        "status": r.status_code,
                        "headers": dict(r.headers),
                        "source": "origin-minimal",
                        "filename": fname,
                        "blocked_reason": None,
                        "attempts": attempts,
                    }
            else:
                last_err = reason or f"HTTP {r.status_code}"
        except Exception as e:
            last_err = str(e)
            attempts.append({"url": target_url, "error": str(e), "ua": "minimal"})

        mirror_urls = [
            f"https://web.archive.org/web/0/{target_url}",
            f"https://web.archive.org/web/2024/{target_url}",
            f"https://web.archive.org/web/2023/{target_url}",
            f"https://web.archive.org/web/2022/{target_url}",
            f"https://web.archive.org/web/2020/{target_url}",
            f"https://web.archive.org/web/2018/{target_url}",
            f"https://archive.ph/latest/{target_url}",
            f"https://archive.ph/{target_url}",
        ]
        for wu in mirror_urls:
            try:
                profile = profiles[0]
                r, content = one_get(
                    wu,
                    profile,
                    referer="https://web.archive.org/" if "web.archive" in wu else "https://archive.ph/",
                    warm=False,
                    for_file=False,
                )
                blocked, reason = self.is_blocked_body(content, r.status_code, r.headers)
                attempts.append({
                    "url": wu,
                    "status": r.status_code,
                    "bytes": len(content),
                    "blocked": blocked,
                    "reason": reason,
                })
                if r.status_code != 200 or blocked:
                    continue
                fname = self.filename_from_response(r, target_url)
                mag = self.magic_format(content, fname or target_url)
                if mag in (None, "html") and len(content) < 500:
                    continue
                if mag == "html":
                    continue
                return {
                    "content": content,
                    "final_url": str(r.url),
                    "status": r.status_code,
                    "headers": dict(r.headers),
                    "source": "mirror",
                    "filename": fname,
                    "blocked_reason": None,
                    "attempts": attempts,
                }
            except Exception as e:
                attempts.append({"url": wu, "error": str(e)})
                last_err = str(e)

        return {
            "content": None,
            "final_url": target_url,
            "status": 0,
            "headers": {},
            "source": None,
            "filename": "",
            "blocked_reason": last_err or "Unable to download file (blocked or unavailable)",
            "attempts": attempts,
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
