# Docdrop

Turn loose documents into a clean, searchable Markdown library. Zero
dependencies — Python 3 standard library plus `pdftotext`/`pdfinfo` from
poppler-utils for PDFs.

- **One library** — every document converted to clean Markdown on disk, indexed
  with SQLite FTS5 (prefix search, quoted phrases, Porter stemming).
- **Extracts** — PDF (`pdftotext`), DOCX (native XML, no LibreOffice needed),
  HTML, plus plain text, Markdown, logs and CSV.
- **OCR for images** — send a PNG/JPG/WebP/GIF/BMP to your Drox gateway
  (`/v1/chat/completions`) and get a Markdown transcription back.
- **Browse** — a self-contained dark HTML dashboard with live client-side
  filtering.

## Quick start

```bash
docdrop init                                   # write ~/.config/docdrop/docdrop.json
docdrop add report.pdf notes.md --recursive    # ingest files or folders
docdrop add scan.png --ocr                     # OCR an image through Drox
docdrop list                                   # recent documents
docdrop search "quarterly revenue"             # full-text search
docdrop show 1                                 # print a document's Markdown
docdrop report --open                          # HTML library dashboard
docdrop stats                                  # totals
```

Config lives at `~/.config/docdrop/docdrop.json` (override with
`--config` or `DOCDROP_CONFIG`). Defaults: library under
`~/.local/share/docdrop/`, database `library.db`, report `report.html`,
Drox at `http://127.0.0.1:8787`, OCR model `nemotron-super`.

Example config: `docdrop.example.json`.

## Commands

| Command | What it does |
|---|---|
| `add <paths...> [--recursive] [--ocr] [--force] [--json]` | Convert and index files/folders. Unchanged files (same SHA-1) are skipped; changed files update in place. |
| `list [--kind pdf] [--limit 20] [--json]` | Recent documents, newest first. |
| `search <query> [--limit 10] [--json]` | FTS5 search, AND first then OR fallback; highlights with `⟦ ⟧`. |
| `show <id> [--raw]` | Metadata header plus converted Markdown. IDs accept numeric id or uid prefix. |
| `convert <file> [--ocr] [-o out]` | Convert one file without touching the library. |
| `report [--out path] [--open]` | Write the HTML library dashboard. |
| `stats [--json]` | Document, word, and per-kind totals. |
| `init [--force]` | Create the default config file. |

Global flags go before the subcommand: `docdrop --config my.json list`.

## Extraction

| Kind | Method |
|---|---|
| `.pdf` | `pdftotext -layout -enc UTF-8`; page count/title from `pdfinfo` |
| `.docx` | Reads `word/document.xml` directly — headings, lists, paragraphs |
| `.html` / `.htm` | Built-in HTMLParser → headings, paragraphs, lists, links, code, tables |
| `.txt .md .rst .log .csv` | Read as text, normalized whitespace/blank lines |
| `.png .jpg .jpeg .webp .gif .bmp` | Requires `--ocr`; transcribed by Drox vision model |

Images without `--ocr` fail with a clear message (never silently empty).
Unsupported extensions are reported and skipped.

## Library and search

- Output Markdown is stored at `<library_dir>/<uid>.md`.
- SQLite schema: `docs` (metadata, hash, source path, kind, pages, words) and
  `docs_fts` (FTS5 title+body, Porter tokenizer).
- Identity is the source path (`uid = sha1(abs_path)[:16]`), so re-adding a
  changed file updates the same document and keeps its library id.
- Search drops filler words, supports `"exact phrases"`, and tries AND before
  falling back to OR.

## Tests

```bash
cd ~/docdrop && python3 -m unittest test_docdrop   # 12 tests, offline
```

Tests use a fake OCR HTTP server and generated PDF/DOCX/Markdown inputs; no
network or API keys needed.

## Roadmap / sibling ideas

- Local Tesseract fallback for offline OCR (when Drox is down).
- PowerPoint (`.pptx`) and Excel (`.xlsx`) extraction.
- Chunk-level embeddings and semantic search, still fully local.
- Folder watcher / systemd path unit for auto-ingest.
- Chunk export for feeding directly into an LLM context.

## License

MIT-style: use it, fork it, link back to the sources.
