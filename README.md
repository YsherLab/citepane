<p align="center">
  <img src="assets/logo.svg" width="84" height="84" alt="CitePane logo" />
</p>

<h1 align="center">CitePane</h1>

<p align="center">
  <strong>AI Side-Pane Academic Reader &amp; Context Quoter (MCP App / SEP-1865)</strong><br/>
  Read PDF papers, Markdown notes, Word manuscripts (with OMML equations), Excel tables, and PowerPoint decks side-by-side — select any passage and attach an exact citation pill directly into your AI prompt.
</p>

<p align="center">
  <a href="https://glama.ai/mcp/servers/YsherLab/citepane"><img src="https://glama.ai/mcp/servers/YsherLab/citepane/badges/score.svg" alt="CitePane MCP server on Glama" /></a>
</p>

<p align="center">
  <a href="README.zh-CN.md">简体中文</a> ·
  <a href="#features">Features</a> ·
  <a href="#quick-install">Quick Install</a> ·
  <a href="#citepane-pro">CitePane Pro</a> ·
  <a href="#cross-host-mcp-compatibility">MCP Hosts</a>
</p>

---

<p align="center">
  <img src="assets/hero-banner.jpg" width="100%" alt="CitePane — AI Side-Pane Academic Reader & Context Quoter" />
</p>

## Why CitePane?

Reading research papers and drafting manuscripts with AI usually turns into a messy loop of switching windows, taking screenshots, copying garbled line-broken PDF text, and losing track of which page or section you asked about.

**CitePane** brings a native, 100% offline academic document viewer right into your AI side pane:

- **Zero external network calls**: All rendering (`pdfjs-dist` with inline worker, `marked`, `docx-preview` + OMML MathML equations, `xlsx` OOXML styling, `pptx-preview`) runs locally inside an isolated single-file MCP App bundle (~4 MiB).
- **Precision passage quoting (`Alt+Q`)**: Select text in any PDF paper, Markdown note, Word manuscript, Excel cell, or PowerPoint slide — CitePane automatically cleans PDF hyphenation breaks, resolves the exact **page number + nearest outline section / cell coordinate**, and attaches a minimalist 1:1 citation pill (`Doc · P1 · keyword…`) straight to your next AI prompt.
- **Built for Antigravity + Open MCP Apps (SEP-1865)**: Uses Antigravity's native side-pane (`aux_pane`), file tab entrypoint, and labeled context pills when available, and gracefully falls back to `sendMessage` or structured Markdown clipboard copy on other MCP Apps hosts (Claude, ChatGPT, VS Code, etc.).
- **Minimalist Academic Workspace**: Clean 3-tab hierarchical File Tree (`Files | Chat | Recent`) with academic noise filtering, starred folders, unified filter/path bar, persistent cross-directory open tabs, and instant EN / 中文 language toggle in the `⋯` menu.

---

## Features

| Format | Capabilities in CitePane Free (MIT) |
| :--- | :--- |
| **PDF** (`.pdf`) | Offline PDF.js HiDPI rendering with bundled **CJK CMaps & standard fonts** (crisp Chinese/Japanese/Korean & legacy IEEE PDFs), lazy-loaded scrolling, **2-column `.endOfContent` selection guard**, **cross-page `Ctrl+F` search** (canvas-safe transparent highlights, zero ghost text), **Light / Soft Matte Dark mode**, PDF outline/TOC jump, smooth in-place zoom, hyphen-cleaned quoting with `p. N · Section` attribution |
| **Markdown & Text** (`.md`, `.markdown`, `.mdx`, `.txt`) | Clean academic prose rendering with **offline native MathML LaTeX equations** (`$...$` & `$$...$$` via KaTeX), `Preview / Raw` toggle, heading TOC jump, `Ctrl+F` search, section-aware quoting |
| **Word** (`.docx`, `.doc`) | High-fidelity `Layout` mode with **native OMML → MathML mathematical equation rendering**, clean `Reader` mode with zoom, heading outline, print/PDF export, legacy `.doc` auto-conversion |
| **Excel & Data** (`.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`) | `Styled` (OOXML colors, fonts, borders, merges) & `Plain` modes, column sorting, row filtering, formula bar with `Sheet!A1` cell quoting, CSV export |
| **PowerPoint** (`.pptx`, `.ppt`) | `Scroll` & `Slide` modes, speaker notes viewer, slide-aware quoting |
| **Workspace** | 3-tab hierarchical File Tree (`Files \| Chat \| Recent`) with automatic hidden/system/empty-folder pruning, clickable breadcrumbs, starred favorite directories, unified live filter + path bar, and persistent cross-directory open tabs |

---

## Quick Install

### Prerequisites

- **Node.js >= 22.0.0**

### 1. Google Antigravity — Fastest 10-Second Install (Pre-Built Release Zip, No `npm install`)

1. Download **`CitePane-Free-v1.1.0.zip`** from [GitHub Releases](https://github.com/YsherLab/citepane/releases/latest) and unzip it.
2. Run the 1-click installer inside the extracted folder (copies ~10 MB zero-dependency bundle — no `node_modules` needed!):
   - **Windows (PowerShell)**: `.\scripts\install.ps1`
   - **macOS / Linux**: `bash scripts/install.sh`
3. Open **Antigravity → Customizations / Plugins**, enable **CitePane**, click **`+`** in the side pane, and select **CitePane** (click **Try Sample Paper** to test in 3 seconds!).

### 2. Install from Source (Developers)

**Windows (PowerShell):**

```powershell
git clone https://github.com/YsherLab/citepane.git
cd citepane
.\scripts\install.ps1
```

**macOS / Linux:**

```bash
git clone https://github.com/YsherLab/citepane.git
cd citepane
bash scripts/install.sh
```

### 3. Other MCP Apps Hosts (Claude Desktop / VS Code / Generic SEP-1865 Clients)

Build the single-file UI first:

```bash
npm install
npm run build
```

Then register CitePane as a stdio MCP server in your host configuration (runs zero-dependency `dist/server.mjs` — ~10 MB total):

```json
{
  "mcpServers": {
    "citepane": {
      "command": "node",
      "args": [
        "/absolute/path/to/citepane/dist/server.mjs",
        "--data-dir=/absolute/path/to/citepane-data"
      ]
    }
  }
}
```

---

## Cross-Host MCP Compatibility

CitePane detects your host's `@modelcontextprotocol/ext-apps` capabilities automatically at connect time:

1. **Tier 1 (`updateModelContext` — e.g. Antigravity & full SEP-1865 hosts)**: Attaches a labeled citation pill directly onto your next prompt before you send.
2. **Tier 2 (`message` — `app.sendMessage`)**: Shows an **Ask AI Now** action in the selection popover to send the cited passage straight into chat.
3. **Tier 3 (Universal fallback)**: Automatically copies a cleanly formatted Markdown blockquote with file path and page/section metadata to your clipboard.

---

## CitePane Pro

**CitePane Free** is MIT open-source and will always stay free for single-document reading and passage quoting.

If you do heavy literature reviews, multi-paper synthesis, or thesis/grant writing, **CitePane Pro** (one-time buyout, offline Ed25519 license key — works in air-gapped university/lab networks) unlocks:

| Capability | CitePane Free (MIT) | CitePane Pro |
| :--- | :---: | :---: |
| PDF, Markdown, Word (OMML), Excel, PPT side-pane reader | ✅ | ✅ |
| 3-tab academic File Tree + cross-directory persistent tabs | ✅ | ✅ |
| Single-passage text quote to AI prompt (`Alt+Q`) | ✅ | ✅ |
| Bilingual UI (EN / 中文) & SEP-1865 cross-host support | ✅ | ✅ |
| **2.5× HiDPI PDF Figure & Equation Region Clip (`Alt+S`)** — box-select any chart, architecture diagram, or formula block as a crisp multimodal image quote | — | ✅ **Live in v1.1** |
| **Persistent Cross-Document Multi-Quote Basket** — collect up to 15 text passages & image clips across 3–5 papers + your Word draft and send together | — | ✅ **Live in v1.1** |
| **7-Day Offline Free Trial + Offline Ed25519 License Key** (personal multi-device, works in air-gapped lab networks) | — | ✅ **Live in v1.1** |
| **Zotero Citation & BibTeX Sync** + **Persistent Highlights & Obsidian Export** + **Academic Prompt Templates** *(included free for all v1.x Pro buyers)* | — | 🔜 **v1.2 Roadmap** |

> **Early-Bird One-Time Buyout** (includes all v1.x updates) — check **[YsherLab Storefront](https://mbd.pub/o/YsherLab)** or open **CitePane Pro** inside the app to start your 7-day offline free trial!

---

## Inspect & Try on Glama

CitePane is listed on the [Glama MCP Server Directory](https://glama.ai/mcp/servers/YsherLab/citepane), where you can:

- browse CitePane's MCP tools, UI resources, and quality score;
- inspect and test the server using [MCP Inspector](https://glama.ai/mcp/inspector) before installing locally.

---

## Development

```bash
# Install dependencies
npm install

# Build single-file UI bundle (dist/app.html) and verify server syntax
npm run check

# Fast UI iteration without restarting Antigravity's server binary:
# Set env var CITEPANE_APP_HTML=/path/to/citepane/dist/app.html
```

## License

MIT © [YsherLab](https://github.com/YsherLab)
