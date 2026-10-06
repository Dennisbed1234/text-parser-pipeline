"""Handler body methods (part)."""

class ParseBodyMixin:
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

    def detect_format(self, target_url, response, content=None, filename_hint=""):
        body = content if content is not None else getattr(response, "content", b"") or b""
        url_lower = (target_url or "").lower().split("?")[0]
        fname = (filename_hint or self.filename_from_response(response, target_url) or "").lower()
        mag = self.magic_format(body, fname or url_lower)
        if mag and mag != "html":
            return mag
        ctype = ""
        try:
            ctype = (response.headers.get("content-type") or "").lower()
        except Exception:
            pass
        if url_lower.endswith(".csv") or fname.endswith(".csv") or "text/csv" in ctype or "application/csv" in ctype:
            return "csv"
        if url_lower.endswith(".json") or fname.endswith(".json") or "application/json" in ctype:
            return "json"
        if (url_lower.endswith(".xls") or fname.endswith(".xls")) and not (url_lower.endswith((".xlsx", ".xlsm")) or fname.endswith((".xlsx", ".xlsm"))):
            return "xls"
        if "application/vnd.ms-excel" in ctype and "openxml" not in ctype:
            return "xls"
        if url_lower.endswith((".xlsx", ".xlsm")) or fname.endswith((".xlsx", ".xlsm")) or "spreadsheetml" in ctype:
            return "xlsx"
        if url_lower.endswith(".pdf") or fname.endswith(".pdf") or "application/pdf" in ctype:
            return "pdf"
        if url_lower.endswith(".js") or fname.endswith(".js") or "javascript" in ctype or "ecmascript" in ctype:
            return "js"
        if url_lower.endswith((".txt", ".text", ".md", ".markdown", ".log")) or fname.endswith((".txt", ".text", ".md", ".markdown", ".log")) or "text/plain" in ctype or "text/markdown" in ctype:
            return "txt"
        if url_lower.endswith((".html", ".htm")) or "text/html" in ctype:
            return "html"
        if mag:
            return mag
        head = body[:200].lstrip()
        if head.startswith(b"%PDF"):
            return "pdf"
        if head.startswith(b"{") or head.startswith(b"["):
            return "json"
        if head.startswith(b"<") or b"<html" in head[:500].lower() or b"<!doctype" in head[:500].lower():
            return "html"
        sample = body[:4000]
        try:
            decoded = sample.decode("utf-8", errors="ignore")
            if decoded.count("<") < 3 and len(decoded.strip()) > 20:
                return "txt"
        except Exception:
            pass
        return "html"
