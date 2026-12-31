# AI Answer Copier — Markdown MCP Server

### Turn AI output into any document format. Instantly.

[![npm version](https://img.shields.io/npm/v/@xjtlumedia/markdown-mcp-server.svg)](https://www.npmjs.com/package/@xjtlumedia/markdown-mcp-server)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](https://opensource.org/licenses/MIT)
[![MCP Registry](https://img.shields.io/badge/MCP-Registry-purple)](https://registry.modelcontextprotocol.io)
[![Glama](https://glama.ai/mcp/servers/XJTLUmedia/MCP_Markdown_Formatter/badge)](https://glama.ai/mcp/servers/XJTLUmedia/MCP_Markdown_Formatter)
[![GitHub](https://img.shields.io/github/stars/XJTLUmedia/MCP_Markdown_Formatter?style=social)](https://github.com/XJTLUmedia/MCP_Markdown_Formatter)

**A Model Context Protocol (MCP) server that gives your AI assistant 34 powerful tools** — convert Markdown to 22 document formats (PDF, DOCX, HTML, LaTeX, CSV, JSON, XML, XLSX, RTF, PNG, Email HTML…), 10 platform-native formats (Slack, Discord, JIRA, Confluence, AsciiDoc, RST, MediaWiki, BBCode, Textile, Org Mode), **batch-convert multiple documents in one call**, plus HTML import, markdown repair & lint, and document analysis. Stop copy-pasting. Let the AI do the exporting.

---

## Why AI Answer Copier?

You asked an AI to generate 20 exam questions. It delivered — beautifully. But then reality hits:

| Pain Point | Manual Workflow | With AI Answer Copier |
|---|---|---|
| **Extracting Q&A** | 10–15 min copying each line | **2 seconds** (auto-detect) |
| **Formatting Math** | 20 min fixing broken symbols | **Instant** (KaTeX support) |
| **LMS Upload** | 15 min manual CSV entry | **1-click** export |
| **Total Prep Time** | **~45–60 minutes** | **< 1 minute** |

**The last mile of AI workflows is broken.** Generating content takes seconds; formatting it for the real world takes an hour. This MCP server eliminates that gap entirely.

---

## 34 MCP Tools at Your AI's Fingertips

### Document Conversion (15 tools)

| Tool | Output Format | Use Case |
|---|---|---|
| `harmonize_markdown` | Clean `.md` | Standardize messy AI output |
| `convert_to_txt` | Plain `.txt` | Strip all formatting |
| `convert_to_html` | `.html` | Web pages, email templates |
| `generate_html` | Full HTML doc | Self-contained pages with inline styles |
| `convert_to_email_html` | Email `.html` | Outlook/Gmail/Apple Mail compatible |
| `convert_to_pdf` | `.pdf` | Print-ready exams, handouts |
| `convert_to_docx` | `.docx` | Microsoft Word documents |
| `convert_to_latex` | `.tex` | Academic papers, journals |
| `convert_to_rtf` | `.rtf` | Rich text for legacy systems |
| `convert_to_csv` | `.csv` | Kahoot, Quizizz, Google Forms |
| `convert_to_json` | `.json` | APIs, Canvas LMS, custom apps |
| `convert_to_xml` | `.xml` | Moodle, Blackboard, SCORM |
| `convert_to_xlsx` | `.xlsx` | Excel spreadsheets |
| `convert_to_image` | `.png` | Social media, presentations |
| `convert_to_md` | `.md` | Documentation, GitHub |

### Platform Converters (10 tools)

| Tool | Target | Use Case |
|---|---|---|
| `convert_to_slack` | Slack | mrkdwn format for Slack messages |
| `convert_to_discord` | Discord | Styled markdown for Discord |
| `convert_to_jira` | JIRA | Wiki markup for Atlassian JIRA |
| `convert_to_confluence` | Confluence | Wiki markup with panels & macros |
| `convert_to_asciidoc` | AsciiDoc | Technical documentation format |
| `convert_to_rst` | reStructuredText | Sphinx / Read the Docs |
| `convert_to_mediawiki` | MediaWiki | Wikipedia-style markup |
| `convert_to_bbcode` | BBCode | phpBB / vBulletin forums |
| `convert_to_textile` | Textile | Redmine, Basecamp |
| `convert_to_orgmode` | Emacs Org Mode | Org-style headers & source blocks |

### Import, Repair & Analysis (8 tools)

| Tool | Description |
|---|---|
| `html_to_markdown` | Convert HTML back to Markdown |
| `repair_markdown` | Auto-fix broken Markdown syntax |
| `lint_markdown` | Check Markdown for style & syntax issues |
| `extract_code_blocks` | Pull out all fenced code blocks |
| `extract_links` | Extract all URLs and link text |
| `generate_toc` | Generate a table of contents |
| `analyze_document` | Word count, reading time, structure stats |
| `extract_structure` | Extract document heading hierarchy |

### Batch conversion (1 tool)

`batch_convert` requires non-empty `items` and `formats` arrays. Each item supplies its own `markdown` string and optional `title`. The default input limit is 10 MiB per document. The response includes a summary and a result for each document and format, so a failed conversion leaves other results available.

With local stdio and `output_dir`, each document gets a new directory under the export root. Filenames use sanitized titles and distinct extensions for formats that share a file type. Numeric suffixes prevent collisions. Without `output_dir`, text is returned inline and DOCX, XLSX and PDF are returned as complete base64 strings. For large conversions, use local stdio with `output_dir` to keep responses small.

The email format ID is `email_html`. The alias `email` is also accepted. For single-document conversions, use `markdown` and, on local stdio, an optional `output_path`. The `html_to_markdown` tool accepts `html`.


---

## Quick Start

### First successful export

Use [the browser demo](https://ai-answer-copier.vercel.app/) without installing software, or connect a Streamable HTTP-capable MCP client to `https://ai-answer-copier.vercel.app/api/mcp`. Try only synthetic or non-sensitive data on the hosted service. For private documents, use the local server below.

Start with Word and Excel exports (Chrome is not needed). Run `batch_convert` with one item containing this Markdown and formats `docx`, `xlsx`, `html`:

```markdown
# Meeting summary

**Decision:** Approve sample.

- Review demo
- Confirm next step

| Owner | Task |
| --- | --- |
| Lee | Review |
| Pat | Test |
```

For HTTP, omit `output_dir` and `output_path`. Full DOCX/XLSX payloads are base64 strings inside each result's `content`; decode in your MCP client. Text formats return inline. For local stdio, set `output_dir` to `first-run`; the tool returns paths under your private export folder. Open the Word and Excel files and check the decision, headings, and table. Use a fresh name or directory for subsequent exports.

Before installing locally, run `node --version` (22 or newer) and `npm --version` in your terminal. Chrome, Edge or Chromium is required for PDF and PNG, but not for DOCX, XLSX or HTML. For nonstandard browser installations set `PUPPETEER_EXECUTABLE_PATH` in your MCP server environment to the absolute browser executable path.

If a Windows client cannot launch `npx`, first run `where.exe node` and `where.exe npx`, then try this Claude Desktop/Cursor-compatible alternative (merge it into existing `mcpServers`; do not replace other servers):

```json
{
  "mcpServers": {
    "ai-answer-copier": {
      "command": "cmd.exe",
      "args": ["/d", "/c", "npx", "-y", "@xjtlumedia/markdown-mcp-server@2.3.3"]
    }
  }
}
```

For VS Code use the same entry under `servers` and set `"type": "stdio"`. Fully quit and restart the MCP client after configuration changes. If the server cannot start, inspect your client's MCP logs and confirm Node is visible to the client process.


### File output and migration

**HTTP returns results inline.** Omit `output_path` and `output_dir`. Both are rejected over HTTP. Single binary conversions return a preview and file size. Use `batch_convert` for complete DOCX, XLSX or PDF files as base64, or local stdio to save a full PNG.

**Local stdio requires Node.js 22 or newer.** The first file export creates a private `Markdown-Exports` folder in your home directory. To use another location, set the server process's `MCP_OUTPUT_ROOT` environment variable to an existing, dedicated directory using an absolute path. Keep this directory private and separate from applications, configuration and web content. Only give trusted processes access to modify it. Restart the server after changing the setting.

- Replace absolute destinations with paths relative to the export folder. Parent traversal, hidden names and symlinks are rejected. Missing subdirectories are created automatically.
- For `output_path`, choose a new filename with the matching extension, including `.org` for Org Mode, `.tex` for LaTeX and `.txt` for text-based chat formats. Existing files are never overwritten.
- For `output_dir`, use a relative subdirectory or `.` for the export folder itself. Each document gets its own directory. The response includes the absolute paths of saved files.

### Install via npx (Recommended)

No global installation needed. Install Node.js 22 or newer first, then configure your MCP client:

```json
{
  "mcpServers": {
    "ai-answer-copier": {
      "command": "npx",
      "args": ["-y", "@xjtlumedia/markdown-mcp-server"]
    }
  }
}
```

### Install Globally

```bash
npm install -g @xjtlumedia/markdown-mcp-server
```

Then configure your MCP client:

```json
{
  "mcpServers": {
    "ai-answer-copier": {
      "command": "markdown-mcp-server"
    }
  }
}
```

---

## Configuration by AI Client

### Claude Desktop

Edit `%APPDATA%\Claude\claude_desktop_config.json` (Windows) or `~/Library/Application Support/Claude/claude_desktop_config.json` (macOS):

```json
{
  "mcpServers": {
    "ai-answer-copier": {
      "command": "npx",
      "args": ["-y", "@xjtlumedia/markdown-mcp-server"]
    }
  }
}
```

Restart Claude Desktop. You'll see a 🔌 icon — all 34 tools are now available to Claude.

### VS Code (GitHub Copilot)

Add to your `.vscode/mcp.json` or VS Code settings:

```json
{
  "servers": {
    "ai-answer-copier": {
      "command": "npx",
      "args": ["-y", "@xjtlumedia/markdown-mcp-server"]
    }
  }
}
```

### Cursor / Windsurf / Any MCP Client

Use the same `npx` command pattern above in your client's MCP configuration.

### HTTP Mode (Vercel)

A hosted HTTP endpoint is also available for browser-based and remote integrations:

```
https://ai-answer-copier.vercel.app/api/mcp
```

Test it with the MCP Inspector:

```bash
npx @modelcontextprotocol/inspector https://ai-answer-copier.vercel.app/api/mcp
```

---

## Usage Examples

Once connected, just talk to your AI naturally:

> **"Batch-convert 5 markdown documents into DOCX, PDF, and HTML simultaneously and save them to my local export folder."**

The AI will use `batch_convert` with all five documents and three format IDs.

> **"Generate 10 physics questions about Newton's Laws and export them as a Kahoot CSV."**

The AI will use `convert_to_csv` automatically.

> **"Convert this markdown into a Word document and save it to my local export folder."**

The AI calls `convert_to_docx` with `output_path: "questions.docx"`.

> **"Take these lecture notes and produce a print-ready PDF."**

The AI calls `convert_to_pdf` with Puppeteer-powered rendering, full KaTeX math support, and syntax highlighting.

> **"Turn this into a Moodle-compatible XML quiz bank."**

The AI calls `convert_to_xml` with structured question/answer extraction.

---

## Features

### Math & Code as First-Class Citizens

HTML, PDF and PNG exports render math through KaTeX and preserve fenced code blocks.

### Smart Binary Handling

Single-document binary tools return a preview and file size when `output_path` is omitted. Batch conversion returns complete base64 content when `output_dir` is omitted.

### GFM (GitHub Flavored Markdown)

Tables, task lists, strikethrough, autolinks — all parsed correctly via `remark-gfm`.

### Puppeteer-Powered PDF & PNG

PDF and image exports use headless Chromium for pixel-perfect rendering with:
- Full CSS styling
- KaTeX math rendering
- Syntax-highlighted code blocks
- Print-optimized layouts

### Where documents are processed

The stdio server processes documents locally. PDF and PNG rendering can load external images and math styles. HTTP clients send their documents to the configured server.

---

## Supported Formats Deep Dive

### For Educators
- **CSV/XLSX** → Direct upload to Kahoot, Quizizz, Google Forms
- **PDF** → Print and distribute physical exam papers
- **DOCX** → Edit in Word, share with colleagues
- **XML/JSON** → Import into Canvas, Moodle, Blackboard LMS

### For Developers
- **JSON** → Structured data for APIs and databases
- **XML** → Enterprise integrations, SOAP services
- **HTML** → Embed in web apps, email templates
- **LaTeX** → Academic publishing, research papers
- **AsciiDoc / RST** → Sphinx, Read the Docs, technical manuals
- **Org Mode** → Emacs workflows

### For Content Creators
- **PNG** → Social media posts, slide decks
- **HTML / Email HTML** → Blog posts, newsletters, email campaigns
- **Markdown** → Documentation, READMEs, wikis
- **RTF** → Universal rich text compatibility

### For Teams & Collaboration
- **Slack** → Paste-ready mrkdwn messages
- **Discord** → Styled markdown for servers and channels
- **JIRA / Confluence** → Atlassian wiki markup
- **MediaWiki** → Wikipedia-style documentation
- **BBCode / Textile** → Forum posts (phpBB, Redmine, Basecamp)

### Import & Quality
- **HTML → Markdown** → Round-trip HTML content back to Markdown
- **Repair** → Auto-fix broken Markdown syntax
- **Lint** → Validate style and syntax
- **Analysis** → Word count, reading time, structure extraction

---

## Architecture

```
┌─────────────────────┐
│  AI Client           │
│  (Claude, Copilot,  │
│   Cursor, etc.)     │
└────────┬────────────┘
         │ MCP Protocol (stdio / HTTP)
         ▼
┌──────────────────────────────────┐
│  AI Answer Copier MCP Server     │
│  34 tools                        │
│                                  │
│  ┌─ Document Conversion (15) ───┐│
│  │  remark/rehype · docx · xlsx ││
│  │  puppeteer · KaTeX · CSV/XML ││
│  │  JSON · RTF · LaTeX · TXT    ││
│  │  Email HTML (inline styles)  ││
│  └──────────────────────────────┘│
│  ┌─ Platform Converters (10) ───┐│
│  │  Slack · Discord · JIRA      ││
│  │  Confluence · AsciiDoc · RST ││
│  │  MediaWiki · BBCode          ││
│  │  Textile · Org Mode          ││
│  └──────────────────────────────┘│
│  ┌─ Batch Convert (1) ──────────┐│
│  │  items[] × formats[]         ││
│  │  22 formats · error-isolated ││
│  └──────────────────────────────┘│
│  ┌─ Import & Repair (3) ────────┐│
│  │  HTML→MD · Repair · Lint     ││
│  └──────────────────────────────┘│
│  ┌─ Analysis (5) ───────────────┐│
│  │  Code Blocks · Links · TOC   ││
│  │  Document Stats · Structure  ││
│  └──────────────────────────────┘│
└──────────────────────────────────┘
```

---

## Development

```bash
# Clone the repository
git clone https://github.com/XJTLUmedia/MCP_Markdown_Formatter.git
cd MCP_Markdown_Formatter/mcp-server

# Install dependencies
npm install

# Development mode (hot reload)
npm run dev

# Build for production
npm run build

# Test with MCP Inspector
npm run inspector
```

---

## Live Demo

Try the web interface (no install needed):

**[https://ai-answer-copier.vercel.app](https://ai-answer-copier.vercel.app)**

---

## Tech Stack

| Component | Technology |
|---|---|
| MCP SDK | `@modelcontextprotocol/sdk` |
| Markdown Parser | `unified` + `remark` + `rehype` |
| Math Rendering | `remark-math` + `rehype-katex` |
| Word Export | `docx` |
| Excel Export | `xlsx` |
| PDF/PNG Export | `puppeteer` |
| Schema Validation | `zod` |
| Runtime | Node.js 22+ (local stdio, ESM) |

---

## Contributing

We welcome contributions! Whether it's a new export format, a bug fix, or documentation improvement:

1. Fork the [repository](https://github.com/XJTLUmedia/MCP_Markdown_Formatter)
2. Create a feature branch
3. Submit a pull request

---

## License

[MIT](https://opensource.org/licenses/MIT) © [XJTLUmedia](https://github.com/XJTLUmedia)

---

<p align="center">
  <b>Built by educators, for educators.</b><br/>
  <i>Reclaim 5 hours of your week. Let the AI handle the formatting.</i>
</p>

### Release smoke test

Run `npm run test:release` from this package before publishing. It checks npm/lock/registry version parity, starts the actual stdio MCP server, converts a synthetic Word document, and checks path restrictions. The same test gates npm publication. Complete the separate PDF/PNG browser and dependency review before any stable release.
