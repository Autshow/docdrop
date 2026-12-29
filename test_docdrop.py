#!/usr/bin/env python3
"""Offline tests for docdrop (no network, system pdftotext optional)."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import unittest
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
SCRIPT = HERE / "docdrop.py"
sys.path.insert(0, str(HERE))

import docdrop  # noqa: E402


def make_minimal_pdf(text: str = "Hello Docdrop PDF") -> bytes:
    objs = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R "
        b"/Resources << /Font << /F1 5 0 R >> >> >>",
    ]
    stream = f"BT /F1 24 Tf 72 700 Td ({text}) Tj ET".encode()
    objs.append(b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream")
    objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for i, obj in enumerate(objs, 1):
        offsets.append(len(out))
        out += f"{i} 0 obj\n".encode() + obj + b"\nendobj\n"
    xref = len(out)
    out += f"xref\n0 {len(objs) + 1}\n".encode()
    out += b"0000000000 65535 f \n"
    for off in offsets:
        out += f"{off:010d} 00000 n \n".encode()
    out += (
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\n"
        f"startxref\n{xref}\n%%EOF\n"
    ).encode()
    return bytes(out)


def make_docx(path: Path) -> None:
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    paras = [
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
        "<w:r><w:t>Project Plan</w:t></w:r></w:p>",
        '<w:p><w:r><w:t>Ship the </w:t></w:r><w:r><w:t>gateway</w:t></w:r></w:p>',
        '<w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr>'
        "<w:r><w:t>First item</w:t></w:r></w:p>",
    ]
    doc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W}"><w:body>{"".join(paras)}</w:body></w:document>'
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", doc)


class MockOCR(BaseHTTPRequestHandler):
    requests: list = []

    def do_POST(self):
        n = int(self.headers.get("Content-Length", "0"))
        body = json.loads(self.rfile.read(n))
        MockOCR.requests.append({
            "path": self.path,
            "auth": self.headers.get("Authorization"),
            "body": body,
        })
        data = json.dumps({
            "choices": [{"message": {"role": "assistant",
                                     "content": "# Receipt\n\nTotal: 42 EUR"}}]
        }).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *args):
        pass


class DocdropTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="docdrop-test-"))
        self.cfg_path = self.tmp / "config.json"
        self.cfg_path.write_text(json.dumps({
            "db": str(self.tmp / "library.db"),
            "library_dir": str(self.tmp / "library"),
            "report": str(self.tmp / "report.html"),
            "drox_url": "http://127.0.0.1:1",
            "ocr_model": "nemotron-super",
            "drox_timeout_seconds": 5,
        }))
        self.cfg = docdrop.load_config(str(self.cfg_path))
        self.conn = docdrop.connect(self.cfg["db"])

    def tearDown(self):
        self.conn.close()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def env(self):
        e = os.environ.copy()
        e["DOCDROP_CONFIG"] = str(self.cfg_path)
        return e

    def test_clean_markdown(self):
        raw = "  Hello  \r\n\r\n\r\n\r\nWorld\t \n\n"
        self.assertEqual(docdrop.clean_markdown(raw), "  Hello\n\nWorld\n")

    def test_html_to_markdown(self):
        p = self.tmp / "page.html"
        p.write_text(
            "<html><head><title>My Page</title><style>.x{}</style></head>"
            "<body><h1>Welcome</h1><p>Hello <b>bold</b> and <a href='https://x.test'>link</a>.</p>"
            "<ul><li>One</li><li>Two</li></ul><script>alert(1)</script></body></html>"
        )
        text, title = docdrop.extract_html(p)
        self.assertEqual(title, "My Page")
        self.assertIn("# Welcome", text)
        self.assertIn("**bold**", text)
        self.assertIn("[link](https://x.test)", text)
        self.assertIn("- One", text)
        self.assertIn("- Two", text)
        self.assertNotIn("alert", text)

    def test_docx_extraction(self):
        p = self.tmp / "plan.docx"
        make_docx(p)
        extracted = docdrop.extract_file(p, self.cfg)
        self.assertEqual(extracted["kind"], "docx")
        self.assertEqual(extracted["title"], "Project Plan")
        self.assertIn("# Project Plan", extracted["text"])
        self.assertIn("Ship the gateway", extracted["text"])
        self.assertIn("- First item", extracted["text"])

    @unittest.skipUnless(shutil.which("pdftotext"), "pdftotext not installed")
    def test_pdf_extraction(self):
        p = self.tmp / "hello.pdf"
        p.write_bytes(make_minimal_pdf("Hello Docdrop PDF"))
        extracted = docdrop.extract_file(p, self.cfg)
        self.assertEqual(extracted["kind"], "pdf")
        self.assertEqual(extracted["pages"], 1)
        self.assertIn("Hello Docdrop PDF", extracted["text"])
        self.assertEqual(extracted["title"], "hello")

    def test_image_requires_ocr(self):
        p = self.tmp / "scan.png"
        p.write_bytes(b"\x89PNG\r\n\x1a\nfake")
        with self.assertRaises(docdrop.ExtractError) as cm:
            docdrop.extract_file(p, self.cfg)
        self.assertIn("--ocr", str(cm.exception))

    def test_ocr_through_drox(self):
        MockOCR.requests = []
        srv = ThreadingHTTPServer(("127.0.0.1", 0), MockOCR)
        thread = threading.Thread(target=srv.serve_forever, daemon=True)
        thread.start()
        try:
            cfg = dict(self.cfg)
            cfg["drox_url"] = f"http://127.0.0.1:{srv.server_address[1]}"
            p = self.tmp / "scan.png"
            p.write_bytes(b"\x89PNG\r\n\x1a\nfake")
            with mock.patch.dict(os.environ, {"DROX_API_KEY": "test-key"}):
                extracted = docdrop.extract_file(p, cfg, ocr=True)
            self.assertIn("Total: 42 EUR", extracted["text"])
            self.assertEqual(extracted["kind"], "image")
            self.assertEqual(len(MockOCR.requests), 1)
            req = MockOCR.requests[0]
            self.assertEqual(req["path"], "/v1/chat/completions")
            self.assertEqual(req["auth"], "Bearer test-key")
            self.assertEqual(req["body"]["model"], "nemotron-super")
            part = req["body"]["messages"][0]["content"][1]
            self.assertTrue(part["image_url"]["url"].startswith("data:image/png;base64,"))
        finally:
            srv.shutdown()
            srv.server_close()

    def test_index_update_skip_and_search(self):
        p = self.tmp / "notes.md"
        p.write_text("Alpha failover guide for the gateway.\n")
        status, doc_id, title = docdrop.index_document(self.conn, self.cfg, p)
        self.assertEqual(status, "added")
        self.assertEqual(title, "notes")
        hits = docdrop.search_docs(self.conn, "failover")
        self.assertEqual([h["id"] for h in hits], [doc_id])
        self.assertIn("⟦failover⟧", hits[0]["snippet"])
        # unchanged -> skipped
        status2, doc_id2, _ = docdrop.index_document(self.conn, self.cfg, p)
        self.assertEqual((status2, doc_id2), ("skipped", doc_id))
        # changed -> updated, same id, old text gone from FTS
        p.write_text("Gamma billing ledger entries.\n")
        status3, doc_id3, _ = docdrop.index_document(self.conn, self.cfg, p)
        self.assertEqual((status3, doc_id3), ("updated", doc_id))
        self.assertEqual(docdrop.search_docs(self.conn, "gamma")[0]["id"], doc_id)
        self.assertEqual(docdrop.search_docs(self.conn, "failover"), [])

    def test_search_prefix_and_or_fallback(self):
        a = self.tmp / "a.md"
        a.write_text("Python gateway ledger with token accounting.\n")
        b = self.tmp / "b.md"
        b.write_text("n8n workflow automation template.\n")
        docdrop.index_document(self.conn, self.cfg, a)
        docdrop.index_document(self.conn, self.cfg, b)
        self.assertEqual(len(docdrop.search_docs(self.conn, "pyth")), 1)
        # AND yields nothing, OR fallback finds the gateway doc
        hits = docdrop.search_docs(self.conn, "gateway nonexistentword")
        self.assertEqual(len(hits), 1)
        self.assertIn("gateway", hits[0]["title"] + hits[0]["source"] + hits[0]["snippet"].lower()
                      or hits[0]["snippet"])
        self.assertEqual(docdrop.search_docs(self.conn, "what did we do"), [])

    def test_report_escapes_html(self):
        p = self.tmp / "evil.md"
        p.write_text("Body with <script>alert(1)</script> and <b>tags</b>.\n")
        docdrop.index_document(self.conn, self.cfg, p)
        rows = self.conn.execute("SELECT * FROM docs").fetchall()
        docs = []
        for r in rows:
            d = dict(r)
            d["excerpt"] = "Body with <script>alert(1)</script>"
            docs.append(d)
        page = docdrop.render_report_html(docs)
        self.assertIn("Docdrop Library", page)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", page)
        self.assertNotIn("<script>alert(1)</script>", page)
        self.assertIn('data-text=', page)

    def test_cli_add_list_search_show_stats(self):
        p = self.tmp / "guide.md"
        p.write_text("# Gateway Guide\n\nDrox routes models and logs tokens.\n")
        r = subprocess.run([sys.executable, str(SCRIPT), "add", str(p), "--json"],
                           capture_output=True, text=True, env=self.env())
        self.assertEqual(r.returncode, 0, r.stderr)
        payload = json.loads(r.stdout)
        self.assertEqual(payload["summary"]["added"], 1)
        doc_id = payload["results"][0]["id"]

        r = subprocess.run([sys.executable, str(SCRIPT), "list", "--json"],
                           capture_output=True, text=True, env=self.env())
        self.assertEqual(json.loads(r.stdout)[0]["id"], doc_id)

        r = subprocess.run([sys.executable, str(SCRIPT), "search", "tokens", "--json"],
                           capture_output=True, text=True, env=self.env())
        hits = json.loads(r.stdout)
        self.assertEqual(hits[0]["id"], doc_id)
        self.assertIn("⟦tokens⟧", hits[0]["snippet"])

        r = subprocess.run([sys.executable, str(SCRIPT), "show", str(doc_id), "--raw"],
                           capture_output=True, text=True, env=self.env())
        self.assertIn("Drox routes models", r.stdout)
        self.assertFalse(r.stdout.startswith("# #"))

        r = subprocess.run([sys.executable, str(SCRIPT), "stats", "--json"],
                           capture_output=True, text=True, env=self.env())
        stats = json.loads(r.stdout)
        self.assertEqual(stats["docs"], 1)
        self.assertEqual(stats["by_kind"]["md"]["docs"], 1)

        r = subprocess.run([sys.executable, str(SCRIPT), "report"],
                           capture_output=True, text=True, env=self.env())
        self.assertEqual(r.returncode, 0)
        self.assertTrue((self.tmp / "report.html").exists())

    def test_cli_convert(self):
        p = self.tmp / "page.html"
        p.write_text("<html><head><title>T</title></head><body><h1>Hi</h1></body></html>")
        out = self.tmp / "out.md"
        r = subprocess.run(
            [sys.executable, str(SCRIPT), "--config", str(self.cfg_path),
             "convert", str(p), "-o", str(out)],
            capture_output=True, text=True,
        )
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("wrote", r.stdout)
        self.assertEqual(out.read_text(), "# Hi\n")

    def test_cli_failed_files_exit_nonzero(self):
        bad = self.tmp / "thing.xyz"
        bad.write_text("whatever")
        r = subprocess.run([sys.executable, str(SCRIPT), "add", str(bad), "--json"],
                           capture_output=True, text=True, env=self.env())
        self.assertEqual(r.returncode, 1)
        payload = json.loads(r.stdout)
        self.assertEqual(payload["summary"]["failed"], 1)
        self.assertIn("unsupported", payload["results"][0]["error"])


if __name__ == "__main__":
    unittest.main()
