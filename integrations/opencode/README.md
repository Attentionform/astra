# 30-Second Turnkey Guide: Using ASTra with OpenCode

Integrate **ASTra** — the headless, high-fidelity OOXML engine — directly into **OpenCode** (the premier open-source AI coding agent).

With ASTra's `@attentionform/astra-mcp-server`, OpenCode gains native capabilities to inspect, author, redline, chart, format, validate, and export `.docx` documents through a 22-tool Model Context Protocol (MCP) interface.

---

## ⚡ Quickstart in 30 Seconds

### Step 1: Install and connect

Prerequisite: OpenCode installed (`opencode --version` prints a version; if
not, install it first, then return here). Installing ASTra with npm needs
Node.js 22.19 or newer.

```bash
npm install -g @attentionform/astra
astra setup --assistants opencode --allowed-dir /absolute/path/to/your/documents
```

`astra setup` adds the skill and the `astra` MCP server to your OpenCode settings.

### Step 2: Install the Document Engineering Agent

From a clone of the ASTra repository:

```bash
mkdir -p .opencode/agents
cp integrations/opencode/agent/doc-editor.md .opencode/agents/doc-editor.md
```

### Step 3: Launch OpenCode

Start OpenCode in your terminal:

```bash
opencode
```

Switch to the document editor agent:
```
@doc-editor Please review documents/report.docx and format the executive summary with our corporate style palette.
```

---

## ⚙️ Security & Sandbox Options

- `--allowed-dir <absolute-path>`: Restricts file reads, writes, and exports strictly within the specified directory. Always use an absolute path. Repeat the flag for extra roots.
- `ASTRA_EXTRA_DOC_ROOTS`: More allowed folders, separated by `:` (`;` on Windows). They count together with `--allowed-dir`.

---

## 💬 Interactive Prompt Examples

### 1. Corporate Report Generation with Native 3D Charts
```text
@doc-editor Open documents/Q3_Review.docx and add a section titled "Regional Sales Performance". 
Insert a 3D bar chart comparing North America (450k), EMEA (380k), and APAC (520k) using 
our brand color palette. Validate and save.
```

### 2. Legal Contract Redlining & Tracked Changes
```text
@doc-editor Open documents/Vendor_Agreement.docx. Search for the Indemnification clause 
and redline it: mark the current liability cap of $100,000 as a tracked deletion (w:del) 
and add a new cap of $500,000 as a tracked insertion (w:ins) with author "Legal Counsel".
```

### 3. Multi-Format Omnichannel Publishing
```text
@doc-editor Open documents/whitepaper.docx, inspect the outline, and export the document 
into both pristine Markdown (documents/whitepaper.md) and HTML (documents/whitepaper.html). 
Then export a publication-ready PDF to documents/whitepaper.pdf.
```

---

## 🔧 Dependencies & Troubleshooting

### Headless PDF Export (`E_DEPENDENCY`)
ASTra's `export_document` with `format: 'pdf'` relies on headless LibreOffice (`soffice` / `libreoffice`) and `poppler-utils` (`pdftoppm`).

If missing, ASTra fails-closed with `E_DEPENDENCY` and actionable remedy instructions:

#### Debian / Ubuntu / WSL:
```bash
sudo apt-get update && sudo apt-get install -y libreoffice poppler-utils
```

#### macOS (Homebrew):
```bash
brew install --cask libreoffice
brew install poppler
```

#### Fedora / RHEL:
```bash
sudo dnf install -y libreoffice poppler-utils
```

### Error Code Quick Reference
| Error Code | Meaning | Remedy |
| --- | --- | --- |
| `E_SANDBOX` | Target file is outside `--allowed-dir` | Place documents inside allowed roots or set `ASTRA_EXTRA_DOC_ROOTS`. |
| `E_VALIDATION` | Invalid operation shape or corrupt OOXML | Follow the remedy XPath hint, correct half-points / dxa units, and retry. |
| `E_SESSION` | Session ID not found or expired (>30m idle) | Re-run `open_document` to get a fresh session ID. |
| `E_QUOTA` | Operation exceeded caps (>500 ops / >200 MB) | Split large modifications into smaller sequential batches. |
| `E_DEPENDENCY` | Missing host system utility (LibreOffice) | Install `libreoffice` via your OS package manager. |
| `E_RENDER` | LibreOffice failed or did not finish while drawing a PDF | Follow the remedy: retry, repair the document in Word, or export to HTML. |
