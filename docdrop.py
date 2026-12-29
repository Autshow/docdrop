#!/usr/bin/env python3
"""docdrop - turn loose documents into a clean, searchable Markdown library.

Stdlib only. PDFs use the system `pdftotext`/`pdfinfo` binaries when present;
images optionally go through a Drox-compatible vision endpoint for OCR.
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import html
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import time
import urllib.error
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from html.parser import HTMLParser
from pathlib import Path

VERSION = "1.0.0"
DEFAULT_CONFIG_PATH = "~/.config/docdrop/docdrop.json"

TEXT_EXTS = {".txt", ".md", ".markdown", ".rst", ".log", ".csv"}
HTML_EXTS = {".html", ".htm"}
DOCX_EXTS = {".docx"}
PDF_EXTS = {".pdf"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp"}
SUPPORTED_EXTS = TEXT_EXTS | HTML_EXTS | DOCX_EXTS | PDF_EXTS | IMAGE_EXTS

MIME = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".gif": "image/gif",
    ".bmp": "image/bmp",
}


class ExtractError(Exception):
    """Raised when a file cannot be turned into Markdown."""


def expand(p: str | os.PathLike) -> str:
    return str(Path(p).expanduser())


def default_config() -> dict:
    return {
        "db": expand("~/.local/share/docdrop/library.db"),
        "library_dir": expand("~/.local/share/docdrop/library"),
        "report": expand("~/.local/share/docdrop/report.html"),
        "drox_url": "http://127.0.0.1:8787",
        "ocr_model": "nemotron-super",
        "drox_timeout_seconds": 120,
        "max_file_mb": 25,
        "ocr_prompt": (
            "Transcribe all text in this image into clean Markdown. Preserve headings, "
            "lists, tables, and reading order. Output only the Markdown."
        ),
    }


def config_path(path: str | None = None) -> Path:
    return Path(path or os.environ.get("DOCDROP_CONFIG") or DEFAULT_CONFIG_PATH).expanduser()


def load_config(path: str | None = None) -> dict:
    cfg = default_config()
    p = config_path(path)
    if p.exists():
        try:
            user = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            raise SystemExit(f"docdrop: bad config {p}: {exc}")
        if not isinstance(user, dict):
            raise SystemExit(f"docdrop: config {p} must be a JSON object")
        cfg.update(user)
    for key in ("db", "library_dir", "report"):
        cfg[key] = expand(cfg[key])
    return cfg


# ---------------------------------------------------------------- text helpers


def clean_markdown(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\x00", "")
    lines = [ln.rstrip() for ln in text.split("\n")]
    out: list[str] = []
    blanks = 0
    for ln in lines:
        if ln.strip() == "":
            blanks += 1
            if blanks > 1:
                continue
            out.append("")
        else:
            blanks = 0
            out.append(ln)
    return "\n".join(out).strip("\n") + "\n"


def clean_title(title: str | None, fallback: str) -> str:
    t = re.sub(r"\s+", " ", (title or "").strip()).strip("# ").strip()
    return (t or fallback)[:200]


def decode_text(raw: bytes) -> str:
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("latin-1", errors="replace")


# ---------------------------------------------------------------- HTML -> MD


class _HTMLToMarkdown(HTMLParser):
    SKIP = {"script", "style", "noscript", "svg", "template", "nav", "footer"}
    HEADINGS = {"h1", "h2", "h3", "h4", "h5", "h6"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.title_parts: list[str] = []
        self.href_stack: list[str] = []
        self.in_title = False
        self.skip = 0
        self.pre = 0
        self.cell = False

    def _emit(self, s: str) -> None:
        self.parts.append(s)

    def handle_starttag(self, tag: str, attrs) -> None:
        tag = tag.lower()
        d = dict(attrs)
        if tag == "title":
            self.in_title = True
            return
        if tag in self.SKIP:
            self.skip += 1
            return
        if self.skip:
            return
        if tag == "pre":
            self.pre += 1
            self._emit("\n\n```\n")
        elif tag in self.HEADINGS:
            self._emit("\n\n" + "#" * int(tag[1]) + " ")
        elif tag == "p":
            self._emit("\n\n")
        elif tag == "br":
            self._emit("\n")
        elif tag in ("ul", "ol"):
            self._emit("\n")
        elif tag == "li":
            self._emit("\n- ")
        elif tag == "blockquote":
            self._emit("\n\n> ")
        elif tag == "a":
            href = (d.get("href") or "").strip()
            self.href_stack.append(href)
            if href:
                self._emit("[")
        elif tag in ("b", "strong"):
            self._emit("**")
        elif tag in ("i", "em"):
            self._emit("*")
        elif tag == "code" and not self.pre:
            self._emit("`")
        elif tag in ("td", "th"):
            self._emit((" | " if self.cell else "\n| ") + "")
            self.cell = True
        elif tag == "tr":
            self._emit("\n")
        elif tag == "table":
            self._emit("\n\n")

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "title":
            self.in_title = False
            return
        if tag in self.SKIP:
            self.skip = max(0, self.skip - 1)
            return
        if self.skip:
            return
        if tag == "pre":
            self.pre = max(0, self.pre - 1)
            self._emit("\n```\n\n")
        elif tag in self.HEADINGS:
            self._emit("\n\n")
        elif tag in ("p", "div", "section", "article", "header", "main", "blockquote"):
            self._emit("\n\n")
        elif tag == "li":
            self._emit("\n")
        elif tag == "a":
            href = self.href_stack.pop() if self.href_stack else ""
            if href:
                self._emit(f"]({href})")
        elif tag in ("b", "strong"):
            self._emit("**")
        elif tag in ("i", "em"):
            self._emit("*")
        elif tag == "code" and not self.pre:
            self._emit("`")
        elif tag == "tr":
            if self.cell:
                self._emit(" |")
            self.cell = False
            self._emit("\n")
        elif tag == "table":
            self._emit("\n\n")

    def handle_data(self, data: str) -> None:
        if self.in_title:
            self.title_parts.append(data)
            return
        if self.skip:
            return
        if self.pre:
            self._emit(data)
            return
        self._emit(re.sub(r"[ \t\f\v]+", " ", data))


def extract_html(path: Path) -> tuple[str, str | None]:
    parser = _HTMLToMarkdown()
    parser.feed(decode_text(path.read_bytes()))
    parser.close()
    text = clean_markdown("".join(parser.parts))
    title = clean_title("".join(parser.title_parts), path.stem)
    return text, title


# ---------------------------------------------------------------- DOCX


def extract_docx(path: Path) -> tuple[str, str | None]:
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml")
    except (zipfile.BadZipFile, KeyError, OSError) as exc:
        raise ExtractError(f"not a readable docx: {exc}")
    try:
        root = ET.fromstring(xml)
    except ET.ParseError as exc:
        raise ExtractError(f"bad docx xml: {exc}")
    lines: list[str] = []
    first_heading = ""
    for p in root.iter(W + "p"):
        style_el = p.find(f"{W}pPr/{W}pStyle")
        style = (style_el.get(W + "val", "") if style_el is not None else "")
        texts: list[str] = []
        for node in p.iter():
            if node.tag == W + "t":
                texts.append(node.text or "")
            elif node.tag == W + "tab":
                texts.append("\t")
            elif node.tag == W + "br":
                texts.append("\n")
        line = "".join(texts).strip()
        if not line:
            lines.append("")
            continue
        m = re.match(r"Heading(\d)", style, re.I)
        if m:
            level = min(int(m.group(1)), 6)
            line = "#" * level + " " + line
            if not first_heading:
                first_heading = line.lstrip("# ").strip()
        elif style.lower() == "title":
            line = "# " + line
            if not first_heading:
                first_heading = line.lstrip("# ").strip()
        elif style.lower().startswith("list"):
            line = "- " + line
        lines.append(line)
        lines.append("")
    return clean_markdown("\n".join(lines)), (first_heading or None)


# ---------------------------------------------------------------- PDF


def _pdf_meta(path: Path) -> dict:
    info: dict = {}
    exe = shutil.which("pdfinfo")
    if not exe:
        return info
    try:
        r = subprocess.run([exe, str(path)], capture_output=True, text=True, timeout=10)
    except Exception:
        return info
    for line in r.stdout.splitlines():
        if ":" not in line:
            continue
        k, v = line.split(":", 1)
        k, v = k.strip(), v.strip()
        if k == "Pages" and v.isdigit():
            info["pages"] = int(v)
        elif k == "Title" and v:
            info["title"] = v
    return info


def extract_pdf(path: Path) -> tuple[str, str | None, dict]:
    exe = shutil.which("pdftotext")
    if not exe:
        raise ExtractError("pdftotext not installed (apt install poppler-utils)")
    try:
        r = subprocess.run(
            [exe, "-layout", "-enc", "UTF-8", str(path), "-"],
            capture_output=True, timeout=60,
        )
    except subprocess.TimeoutExpired:
        raise ExtractError("pdftotext timed out")
    if r.returncode != 0:
        msg = r.stderr.decode("utf-8", "replace").strip().splitlines()
        raise ExtractError("pdftotext failed" + (f": {msg[-1]}" if msg else ""))
    text = r.stdout.decode("utf-8", "replace").replace("\f", "\n\n")
    text = clean_markdown(text)
    meta = _pdf_meta(path)
    if not text.strip():
        raise ExtractError("no extractable text (scanned PDF? try pdftoppm + a future --ocr path)")
    return text, meta.get("title"), meta


# ---------------------------------------------------------------- images / OCR


def ocr_image(path: Path, cfg: dict) -> str:
    ext = path.suffix.lower()
    mime = MIME.get(ext, "application/octet-stream")
    b64 = base64.b64encode(path.read_bytes()).decode("ascii")
    url = cfg["drox_url"].rstrip("/") + "/v1/chat/completions"
    body = {
        "model": cfg.get("ocr_model", "nemotron-super"),
        "stream": False,
        "messages": [{
            "role": "user",
            "content": [
                {"type": "text", "text": cfg.get("ocr_prompt", "Transcribe this image into Markdown.")},
                {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}},
            ],
        }],
    }
    headers = {"Content-Type": "application/json"}
    api_key = os.environ.get("DROX_API_KEY")
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    req = urllib.request.Request(
        url, data=json.dumps(body).encode("utf-8"), headers=headers, method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=float(cfg.get("drox_timeout_seconds", 120))) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        raw = exc.read().decode("utf-8", "replace")[:300]
        raise ExtractError(f"OCR endpoint HTTP {exc.code}: {raw}")
    except (urllib.error.URLError, TimeoutError, OSError, ValueError) as exc:
        raise ExtractError(f"OCR endpoint unreachable ({cfg['drox_url']}): {exc}")
    try:
        content = payload["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise ExtractError("OCR endpoint returned an unexpected response")
    if isinstance(content, list):
        content = "".join(p.get("text", "") for p in content if isinstance(p, dict))
    text = clean_markdown(content or "")
    if not text.strip():
        raise ExtractError("OCR returned no text")
    return text


# ---------------------------------------------------------------- extraction


def extract_file(path: Path, cfg: dict, ocr: bool = False) -> dict:
    path = Path(path).expanduser()
    if not path.exists() or not path.is_file():
        raise ExtractError("file not found")
    size = path.stat().st_size
    limit = float(cfg.get("max_file_mb", 25)) * 1024 * 1024
    if size > limit:
        raise ExtractError(f"file too large ({size / 1048576:.1f} MB > {cfg.get('max_file_mb', 25)} MB)")
    ext = path.suffix.lower()
    kind = "text"
    title: str | None = None
    meta: dict = {}
    if ext in TEXT_EXTS:
        text = clean_markdown(decode_text(path.read_bytes()))
        kind = "md" if ext in (".md", ".markdown") else "text"
    elif ext in HTML_EXTS:
        text, title = extract_html(path)
        kind = "html"
    elif ext in DOCX_EXTS:
        text, title = extract_docx(path)
        kind = "docx"
    elif ext in PDF_EXTS:
        text, title, meta = extract_pdf(path)
        kind = "pdf"
    elif ext in IMAGE_EXTS:
        if not ocr:
            raise ExtractError("image needs OCR: pass --ocr")
        text = ocr_image(path, cfg)
        kind = "image"
    else:
        raise ExtractError(f"unsupported file type: {ext or '(none)'}")
    if not text.strip():
        raise ExtractError("no text extracted")
    title = clean_title(title, path.stem)
    return {
        "text": text,
        "title": title,
        "kind": kind,
        "pages": meta.get("pages") or 1,
        "meta": {k: v for k, v in meta.items() if k != "title"},
    }


# ---------------------------------------------------------------- database

SCHEMA = """
CREATE TABLE IF NOT EXISTS docs(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    uid TEXT UNIQUE NOT NULL,
    title TEXT NOT NULL,
    source TEXT NOT NULL,
    kind TEXT NOT NULL,
    added_at TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    chars INTEGER NOT NULL DEFAULT 0,
    words INTEGER NOT NULL DEFAULT 0,
    pages INTEGER NOT NULL DEFAULT 1,
    md_path TEXT NOT NULL,
    source_hash TEXT NOT NULL DEFAULT '',
    meta TEXT NOT NULL DEFAULT '{}'
);
CREATE VIRTUAL TABLE IF NOT EXISTS docs_fts USING fts5(
    title, body, doc_id UNINDEXED, tokenize='porter unicode61'
);
"""


def connect(db: str) -> sqlite3.Connection:
    p = Path(db).expanduser()
    p.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(p, timeout=10)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.executescript(SCHEMA)
    return conn


def index_document(conn: sqlite3.Connection, cfg: dict, path: Path, *, ocr: bool = False,
                   force: bool = False) -> tuple[str, int, str]:
    path = Path(path).expanduser()
    if not path.exists() or not path.is_file():
        raise ExtractError("file not found")
    abs_path = str(path.resolve())
    raw = path.read_bytes()
    source_hash = hashlib.sha1(raw).hexdigest()[:16]
    uid = hashlib.sha1(abs_path.lower().encode("utf-8")).hexdigest()[:16]
    existing = conn.execute(
        "SELECT id, source_hash, title FROM docs WHERE uid = ?", (uid,)
    ).fetchone()
    if existing and existing["source_hash"] == source_hash and not force:
        return ("skipped", int(existing["id"]), existing["title"])
    extracted = extract_file(path, cfg, ocr=ocr)
    text = extracted["text"]
    title = extracted["title"]
    lib_dir = Path(cfg["library_dir"]).expanduser()
    lib_dir.mkdir(parents=True, exist_ok=True)
    md_path = lib_dir / f"{uid}.md"
    md_path.write_text(text, encoding="utf-8")
    now = time.strftime("%Y-%m-%dT%H:%M:%S")
    chars = len(text)
    words = len(text.split())
    pages = int(extracted.get("pages") or 1)
    meta = json.dumps(extracted.get("meta") or {})
    if existing:
        doc_id = int(existing["id"])
        conn.execute(
            """UPDATE docs SET title=?, source=?, kind=?, updated_at=?, chars=?, words=?,
                               pages=?, md_path=?, source_hash=?, meta=? WHERE id=?""",
            (title, abs_path, extracted["kind"], now, chars, words, pages, str(md_path),
             source_hash, meta, doc_id),
        )
        conn.execute("DELETE FROM docs_fts WHERE doc_id = ?", (doc_id,))
        status = "updated"
    else:
        cur = conn.execute(
            """INSERT INTO docs(uid, title, source, kind, added_at, updated_at, chars, words,
                                pages, md_path, source_hash, meta)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
            (uid, title, abs_path, extracted["kind"], now, now, chars, words, pages,
             str(md_path), source_hash, meta),
        )
        doc_id = int(cur.lastrowid)
        status = "added"
    conn.execute(
        "INSERT INTO docs_fts(title, body, doc_id) VALUES (?,?,?)", (title, text, doc_id)
    )
    conn.commit()
    return (status, doc_id, title)


def get_doc(conn: sqlite3.Connection, key: str) -> sqlite3.Row | None:
    key = key.lstrip("#")
    if key.isdigit():
        row = conn.execute("SELECT * FROM docs WHERE id = ?", (int(key),)).fetchone()
        if row:
            return row
    return conn.execute("SELECT * FROM docs WHERE uid LIKE ? ORDER BY id LIMIT 1",
                        (key + "%",)).fetchone()


# ---------------------------------------------------------------- search

STOPWORDS = {
    "the", "a", "an", "of", "to", "in", "on", "for", "and", "or", "is", "are",
    "was", "were", "be", "been", "what", "where", "how", "when", "who", "which",
    "about", "find", "show", "me", "my", "with", "from", "that", "this", "it",
    "do", "did", "does", "have", "has", "had", "can", "could", "would", "should",
    "i", "we", "you", "your", "our", "any", "all", "some", "please", "tell",
}


def build_fts_queries(query: str) -> tuple[str, str]:
    parts: list[str] = []
    phrases = re.findall(r'"([^"]+)"', query)
    for ph in phrases:
        ph = re.sub(r"\s+", " ", ph).strip()
        if ph:
            parts.append(f'"{ph}"')
    rest = re.sub(r'"[^"]*"', " ", query)
    seen = set()
    for tok in re.findall(r"[A-Za-z0-9_]+", rest):
        low = tok.lower()
        if len(low) < 2 or low in STOPWORDS or low in seen:
            continue
        seen.add(low)
        parts.append(f'"{low}"*' if len(low) >= 3 else f'"{low}"')
    if not parts:
        return "", ""
    return " AND ".join(parts), " OR ".join(parts)


def search_docs(conn: sqlite3.Connection, query: str, limit: int = 10) -> list[dict]:
    q_and, q_or = build_fts_queries(query)
    if not q_and:
        return []
    sql = """
        SELECT d.id, d.title, d.kind, d.source, d.words, d.pages,
               snippet(docs_fts, 1, '⟦', '⟧', '…', 24) AS snippet,
               bm25(docs_fts, 4.0, 1.0) AS rank
        FROM docs_fts JOIN docs d ON d.id = docs_fts.doc_id
        WHERE docs_fts MATCH ? ORDER BY rank LIMIT ?
    """
    rows: list[sqlite3.Row] = []
    for q in (q_and, q_or):
        if not q:
            continue
        try:
            rows = conn.execute(sql, (q, limit)).fetchall()
        except sqlite3.OperationalError:
            rows = []
        if rows:
            break
    return [{
        "id": int(r["id"]),
        "title": r["title"],
        "kind": r["kind"],
        "source": r["source"],
        "words": int(r["words"]),
        "pages": int(r["pages"]),
        "snippet": r["snippet"],
        "rank": round(float(r["rank"]), 3),
    } for r in rows]


# ---------------------------------------------------------------- report


def render_report_html(docs: list[dict]) -> str:
    cards = []
    kinds: dict[str, int] = {}
    for d in docs:
        kinds[d["kind"]] = kinds.get(d["kind"], 0) + 1
        ex = html.escape(d.get("excerpt", ""))
        title = html.escape(d["title"])
        source = html.escape(d["source"])
        kind = html.escape(d["kind"])
        updated = html.escape(str(d.get("updated_at", ""))[:16].replace("T", " "))
        dataset = html.escape(
            f"{d['title']} {d['source']} {d['kind']} {d.get('excerpt', '')}".lower(),
            quote=True,
        )
        cards.append(
            f'<article class="card" data-text="{dataset}">'
            f'<div class="top"><span class="badge">{kind}</span>'
            f'<span class="meta">#{d["id"]} · {d["words"]} words · {updated}</span></div>'
            f'<h2>{title}</h2>'
            f'<p class="source">{source}</p>'
            f'<p class="excerpt">{ex}</p>'
            f'</article>'
        )
    kind_badges = "".join(
        f'<span class="chip">{html.escape(k)} {v}</span>' for k, v in sorted(kinds.items())
    )
    total_words = sum(d["words"] for d in docs)
    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Docdrop Library</title>
<style>
  :root {{ color-scheme: dark; }}
  body {{ margin: 0; font-family: ui-sans-serif, system-ui, sans-serif;
         background: #0f1216; color: #e6e9ef; }}
  header {{ padding: 28px 32px 18px; border-bottom: 1px solid #232a33; }}
  h1 {{ margin: 0 0 6px; font-size: 24px; }}
  .sub {{ color: #8b96a5; font-size: 14px; }}
  .chips {{ margin-top: 12px; display: flex; gap: 8px; flex-wrap: wrap; }}
  .chip {{ background: #1b222c; color: #b9c4d4; padding: 3px 10px; border-radius: 999px;
           font-size: 12px; }}
  .bar {{ padding: 16px 32px; position: sticky; top: 0; background: #0f1216ee;
          backdrop-filter: blur(6px); }}
  input {{ width: 100%; max-width: 560px; box-sizing: border-box; padding: 10px 14px;
           border-radius: 10px; border: 1px solid #2b3440; background: #151b23;
           color: #e6e9ef; font-size: 15px; outline: none; }}
  input:focus {{ border-color: #4b8bff; }}
  main {{ padding: 8px 32px 48px; display: grid; gap: 14px;
          grid-template-columns: repeat(auto-fill, minmax(320px, 1fr)); }}
  .card {{ background: #151b23; border: 1px solid #232a33; border-radius: 12px;
           padding: 16px 18px; }}
  .top {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; }}
  .badge {{ background: #23324a; color: #9cc0ff; font-size: 11px; text-transform: uppercase;
            letter-spacing: .06em; padding: 2px 8px; border-radius: 6px; }}
  .meta {{ color: #7f8b9b; font-size: 12px; }}
  h2 {{ font-size: 16px; margin: 10px 0 4px; }}
  .source {{ color: #6f7b8c; font-size: 12px; margin: 0 0 10px; word-break: break-all; }}
  .excerpt {{ color: #b7c1cf; font-size: 13px; line-height: 1.5; margin: 0;
              display: -webkit-box; -webkit-line-clamp: 4; -webkit-box-orient: vertical;
              overflow: hidden; }}
  .empty {{ color: #8b96a5; padding: 24px 0; }}
</style>
</head>
<body>
<header>
  <h1>Docdrop Library</h1>
  <div class="sub">{len(docs)} documents · {total_words:,} words</div>
  <div class="chips">{kind_badges}</div>
</header>
<div class="bar"><input id="q" type="search" placeholder="Filter documents by title, source, or text…" autofocus></div>
<main id="grid">
{"".join(cards)}
<div class="empty" id="empty" style="display:none">No documents match that filter.</div>
</main>
<script>
const q = document.getElementById("q");
const cards = Array.from(document.querySelectorAll(".card"));
const empty = document.getElementById("empty");
q.addEventListener("input", () => {{
  const needle = q.value.trim().toLowerCase();
  let shown = 0;
  for (const c of cards) {{
    const ok = !needle || c.dataset.text.includes(needle);
    c.style.display = ok ? "" : "none";
    if (ok) shown++;
  }}
  empty.style.display = shown ? "none" : "block";
}});
</script>
</body>
</html>
"""


# ---------------------------------------------------------------- rendering CLI


def file_files(paths: list[str], recursive: bool):
    for raw in paths:
        p = Path(raw).expanduser()
        if p.is_dir():
            it = p.rglob("*") if recursive else p.glob("*")
            for f in sorted(it):
                if not f.is_file():
                    continue
                rel = f.relative_to(p)
                if any(part.startswith(".") for part in rel.parts):
                    continue
                if f.suffix.lower() in SUPPORTED_EXTS:
                    yield f
        else:
            yield p


def cmd_init(args) -> int:
    p = config_path(args.config)
    if p.exists() and not args.force:
        print(f"docdrop: config already exists at {p} (use --force to overwrite)")
        return 0
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(default_config(), indent=2) + "\n", encoding="utf-8")
    print(f"docdrop: wrote {p}")
    return 0


def cmd_add(args, cfg: dict, conn: sqlite3.Connection) -> int:
    results = []
    counts = {"added": 0, "updated": 0, "skipped": 0, "failed": 0}
    for f in file_files(args.paths, args.recursive):
        try:
            status, doc_id, title = index_document(
                conn, cfg, f, ocr=args.ocr, force=args.force
            )
            counts[status] += 1
            results.append({"path": str(f), "status": status, "id": doc_id, "title": title})
            if not args.json:
                mark = {"added": "+", "updated": "~", "skipped": "="}[status]
                print(f"{mark} {status:<7} #{doc_id}  {title}")
        except ExtractError as exc:
            counts["failed"] += 1
            results.append({"path": str(f), "status": "failed", "error": str(exc)})
            if not args.json:
                print(f"! failed  {f}: {exc}")
        except OSError as exc:
            counts["failed"] += 1
            results.append({"path": str(f), "status": "failed", "error": str(exc)})
            if not args.json:
                print(f"! failed  {f}: {exc}")
    if args.json:
        print(json.dumps({"summary": counts, "results": results}, indent=2))
    else:
        print(
            f"summary: {counts['added']} added, {counts['updated']} updated, "
            f"{counts['skipped']} skipped, {counts['failed']} failed"
        )
    return 0 if counts["failed"] == 0 else 1


def cmd_list(args, cfg: dict, conn: sqlite3.Connection) -> int:
    sql = "SELECT * FROM docs"
    params: list = []
    if args.kind:
        sql += " WHERE kind = ?"
        params.append(args.kind.lower())
    sql += " ORDER BY updated_at DESC, id DESC LIMIT ?"
    params.append(args.limit)
    rows = conn.execute(sql, params).fetchall()
    if args.json:
        print(json.dumps([dict(r) for r in rows], indent=2))
        return 0
    if not rows:
        print("no documents yet — try: docdrop add <file>")
        return 0
    for r in rows:
        date = str(r["updated_at"])[:10]
        print(f"#{r['id']:<4} [{r['kind']:<5}] {r['title']}  ({r['words']} words, {date})")
        print(f"        {r['source']}")
    return 0


def cmd_search(args, cfg: dict, conn: sqlite3.Connection) -> int:
    hits = search_docs(conn, args.query, limit=args.limit)
    if args.json:
        print(json.dumps(hits, indent=2))
        return 0
    if not hits:
        print(f"no matches for: {args.query}")
        return 0
    print(f"{len(hits)} match{'es' if len(hits) != 1 else ''} for: {args.query}")
    for h in hits:
        print(f"\n#{h['id']} [{h['kind']}] {h['title']}  ({h['words']} words)")
        print(f"  {h['source']}")
        print(f"  {h['snippet']}")
    return 0


def cmd_show(args, cfg: dict, conn: sqlite3.Connection) -> int:
    row = get_doc(conn, args.id)
    if not row:
        print(f"docdrop: no document with id {args.id}", file=sys.stderr)
        return 1
    md_path = Path(row["md_path"])
    if not md_path.exists():
        print(f"docdrop: markdown file missing: {md_path}", file=sys.stderr)
        return 1
    body = md_path.read_text(encoding="utf-8")
    if not args.raw:
        print(f"# #{row['id']} · {row['title']}")
        print(f"kind: {row['kind']}  words: {row['words']}  pages: {row['pages']}")
        print(f"source: {row['source']}")
        print(f"added: {row['added_at']}  updated: {row['updated_at']}")
        print("-" * 60)
    print(body, end="" if body.endswith("\n") else "\n")
    return 0


def cmd_convert(args, cfg: dict) -> int:
    try:
        extracted = extract_file(Path(args.file), cfg, ocr=args.ocr)
    except ExtractError as exc:
        print(f"docdrop: {exc}", file=sys.stderr)
        return 1
    text = extracted["text"]
    if args.output:
        out = Path(args.output).expanduser()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8")
        print(f"wrote {out} ({len(text.split())} words)")
    else:
        sys.stdout.write(text)
    return 0


def cmd_report(args, cfg: dict, conn: sqlite3.Connection) -> int:
    rows = conn.execute("SELECT * FROM docs ORDER BY updated_at DESC, id DESC").fetchall()
    docs = []
    for r in rows:
        excerpt = ""
        md_path = Path(r["md_path"])
        if md_path.exists():
            try:
                raw = md_path.read_text(encoding="utf-8")[:1500]
                excerpt = re.sub(r"\s+", " ", re.sub(r"^#+\s*", "", raw, flags=re.M)).strip()[:320]
            except OSError:
                pass
        d = dict(r)
        d["excerpt"] = excerpt
        docs.append(d)
    out = Path(args.out or cfg["report"]).expanduser()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(render_report_html(docs), encoding="utf-8")
    print(f"report: {out} ({len(docs)} docs)")
    if args.open:
        try:
            subprocess.Popen(["xdg-open", str(out)], stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL)
        except OSError:
            pass
    return 0


def cmd_stats(args, cfg: dict, conn: sqlite3.Connection) -> int:
    total = conn.execute("SELECT COUNT(*) FROM docs").fetchone()[0]
    sums = conn.execute(
        "SELECT COALESCE(SUM(words),0), COALESCE(SUM(chars),0) FROM docs"
    ).fetchone()
    by_kind = conn.execute(
        "SELECT kind, COUNT(*) n, COALESCE(SUM(words),0) w FROM docs GROUP BY kind ORDER BY n DESC"
    ).fetchall()
    payload = {
        "docs": int(total),
        "words": int(sums[0]),
        "chars": int(sums[1]),
        "by_kind": {r["kind"]: {"docs": int(r["n"]), "words": int(r["w"])} for r in by_kind},
        "db": cfg["db"],
        "library_dir": cfg["library_dir"],
    }
    if args.json:
        print(json.dumps(payload, indent=2))
        return 0
    print(f"documents: {payload['docs']}  words: {payload['words']:,}  chars: {payload['chars']:,}")
    for k, v in payload["by_kind"].items():
        print(f"  {k:<6} {v['docs']:>4} docs  {v['words']:>8,} words")
    print(f"db: {payload['db']}")
    print(f"library: {payload['library_dir']}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="docdrop",
        description="Turn loose documents into a clean, searchable Markdown library.",
    )
    p.add_argument("--version", action="version", version=f"docdrop {VERSION}")
    p.add_argument("--config", help="config path (default: ~/.config/docdrop/docdrop.json)")
    p.add_argument("--db", help="override SQLite db path")
    sub = p.add_subparsers(dest="cmd", required=True)

    sp = sub.add_parser("init", help="write a default config file")
    sp.add_argument("--force", action="store_true")
    sp.set_defaults(func=cmd_init, needs_db=False)

    sp = sub.add_parser("add", help="ingest files/folders into the library")
    sp.add_argument("paths", nargs="+")
    sp.add_argument("--recursive", action="store_true", help="walk folders recursively")
    sp.add_argument("--ocr", action="store_true", help="OCR images through Drox")
    sp.add_argument("--force", action="store_true", help="re-extract even if unchanged")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_add, needs_db=True)

    sp = sub.add_parser("list", help="list documents in the library")
    sp.add_argument("--kind")
    sp.add_argument("--limit", type=int, default=20)
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_list, needs_db=True)

    sp = sub.add_parser("search", help="full-text search the library")
    sp.add_argument("query")
    sp.add_argument("--limit", type=int, default=10)
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_search, needs_db=True)

    sp = sub.add_parser("show", help="print a document's Markdown")
    sp.add_argument("id")
    sp.add_argument("--raw", action="store_true")
    sp.set_defaults(func=cmd_show, needs_db=True)

    sp = sub.add_parser("convert", help="convert one file to Markdown (no library write)")
    sp.add_argument("file")
    sp.add_argument("--ocr", action="store_true")
    sp.add_argument("-o", "--output")
    sp.set_defaults(func=cmd_convert, needs_db=False)

    sp = sub.add_parser("report", help="write the HTML library dashboard")
    sp.add_argument("--out")
    sp.add_argument("--open", action="store_true")
    sp.set_defaults(func=cmd_report, needs_db=True)

    sp = sub.add_parser("stats", help="library totals")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_stats, needs_db=True)
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    cfg = load_config(args.config)
    if getattr(args, "db", None):
        cfg["db"] = expand(args.db)
    if not getattr(args, "needs_db", False):
        return args.func(args, cfg) if args.func is cmd_convert else args.func(args)
    conn = connect(cfg["db"])
    try:
        return args.func(args, cfg, conn)
    finally:
        conn.close()


if __name__ == "__main__":
    sys.exit(main())
