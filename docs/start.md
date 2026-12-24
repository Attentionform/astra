# Start

Install ASTra and complete one first task with a checked, tracked edit and undo.

ASTra runs locally with no Word required and sends no document or telemetry anywhere. The one request ASTra makes on its own is a daily check for a newer version; it carries nothing about you or a document, and `astra update --notice off` or `ASTRA_UPDATE_CHECK=off` turns it off.

## Install

| Way in | Install | Requirements |
| --- | --- | --- |
| **AI assistant (MCP)** | macOS/Linux: `curl -fsSL https://github.com/Attentionform/astra/releases/latest/download/install.sh \| sh`<br>Windows (PowerShell): `irm https://github.com/Attentionform/astra/releases/latest/download/install.ps1 \| iex` | Linux (glibc), macOS 13+, or Windows 10+ on x64 or arm64. Needs no Node.js or .NET. |
| **Terminal** | Same install script above, or `npm install -g @attentionform/astra` | npm needs Node.js 22.19 or newer. |
| **Python (SDK only)** | `pip install attentionform-astra` | Python 3.10+. Installs `attentionform-astra` and the matching `attentionform-astra-validator` wheel. Adds no `astra` command. |
| **TypeScript** | `npm install @attentionform/astra-engine` | Node.js 22.19 or newer. |
| **Server / Docker** | See [Server mode](server-mode.md) | Deployment image with LibreOffice, Poppler, and fonts. |

**Alpine and musl Linux are not supported.**

### Standalone installer options

`install.sh` and `install.ps1` download the archive and `SHA256SUMS`, verify the SHA-256 checksum before installing, install `astra` and `ooxml-validator` together, keep license notices in `astra-licenses/`, and run `astra setup`.

- `astra setup` detects installed AI assistants, asks which to configure, asks which folders they may read and write (default: your Documents folder), installs the skill and MCP server entry, and runs `astra doctor`.
- `astra mcp add|remove|list <assistant>` manages only the `astra` entry after saving `<file>.astra-backup`. Supported assistants are listed by `astra mcp list` (see [CLI guide](cli-guide.md)).
- Script flags: `--version <x.y.z>` (`-Version`), `--dir <folder>` (`-Dir`), `--no-setup` (`-NoSetup`), `--no-skill` (`-NoSkill`), `--no-mcp` (`-NoMcp`), `--assistants <names|all|none>` (`-Assistants`), `--allowed-dir <dir>` (`-AllowedDir`), `--yes` (`-Yes`), and `--uninstall` (`-Uninstall`). With the piped script, pass them as `... | sh -s -- --no-setup`.
- The program goes to `~/.local/bin` (Linux, macOS) or `%LOCALAPPDATA%\Programs\astra` (Windows). If `astra` is not found on Linux or macOS, add `~/.local/bin` to your `PATH`.
- Update with `astra update`. To uninstall a script install on Linux or macOS: `curl -fsSL https://github.com/Attentionform/astra/releases/latest/download/install.sh | sh -s -- --uninstall`. Windows and other ways of installing: [CLI guide](cli-guide.md#update-and-uninstall-for-each-way-of-installing).
- `astra setup` refuses to register a temporary `npx` copy; install the standalone program or `npm install -g @attentionform/astra` first.

### Unsigned-program warnings

The standalone downloads (`astra` and `ooxml-validator`) are not code-signed. The shortest path with no OS download prompt is `npm` or `pip`.

If you download the standalone program:

1. Check the SHA-256 checksum against `SHA256SUMS` from the release (the install scripts do this automatically). On Linux/macOS run `sha256sum -c SHA256SUMS --ignore-missing` (or `shasum -a 256 -c SHA256SUMS --ignore-missing`); on Windows compare `Get-FileHash <archive> -Algorithm SHA256` with the line in `SHA256SUMS`.
2. **macOS:** Gatekeeper may block an unsigned binary on first run. After checking the checksum, remove the quarantine flag with `xattr -d com.apple.quarantine <path>` or allow it in System Settings → Privacy & Security.
3. **Windows:** SmartScreen may warn about an unrecognized app. After checking the checksum, choose More info → Run anyway.

### Optional renderers (PDF and page images)

Editing, reading, searching, validating, sanitizing, and history need no renderer. PDF export (`export --format pdf`) and page images (`visual`, `inspect --visual`, `visual_inspect`) need:

- **Windows:** Microsoft Word (used automatically by `--renderer auto` when installed) or LibreOffice. Page images use the built-in Windows renderer or Poppler (`pdftoppm`).
- **Linux / macOS:** LibreOffice (`soffice`) and Poppler (`pdftoppm`).

Run `astra doctor` to see what is installed on your machine and what is missing.

## History (undo) defaults

| Way in | Default for file saves | How to turn on |
| --- | --- | --- |
| Assistant (MCP) | **On** | Automatic when saving to a file. |
| Python SDK (`Astra`) | **On** | Automatic when saving to a file. |
| Terminal (`astra`) | **Off** | `astra history <file> --init` before editing. |
| TypeScript `Document` | **Off** | Pass `{ history: true }` to `Document.open` or `Document.create`. |
| In-memory / low-level `DocxParser` | **None** | Save to a file with history enabled. |

The `.astra` folder next to a document keeps earlier versions, including content that sanitizing later removes. See [Saving, checking, and history](saving-and-history.md).

## First task: AI assistant (MCP)

1. Install the standalone program (or `npm install -g @attentionform/astra`) and run `astra setup`.
2. Restart your assistant. It lists an `astra` server with 22 tools.
3. Ask:

> Create `letter.docx` from the letter template in my documents folder. Change `Dear` to `Hello` as a tracked change with author `Legal`, save it, and show the history.

The assistant uses `new_document`, `inspect_document` or `search_content`, `execute_batch`, `save_document`, and `get_document_history`. Saving to a file records history automatically and runs the schema check before writing.

To configure an MCP client manually without `astra setup`:

```json
{
  "mcpServers": {
    "astra": {
      "command": "npx",
      "args": ["-y", "@attentionform/astra-mcp-server", "--allowed-dir", "/absolute/path/to/your/documents"]
    }
  }
}
```

## First task: terminal

Turn on history before making edits:

```bash
astra create letter.docx --template letter
astra history letter.docx --init
astra replace letter.docx "Dear" "Hello" --track-changes --author "Legal"
astra inspect letter.docx --include revisions
astra history letter.docx
astra revert letter.docx --steps 1
```

## First task: Python

Python saves record history automatically for files on disk. Pass full paths inside `roots`:

```python
import os
from attentionform_astra import Astra

doc_path = os.path.abspath("letter.docx")
with Astra(roots=[os.path.dirname(doc_path)]) as astra:
    with astra.create(template="letter", path=doc_path) as doc:
        doc.replace_text("Dear", "Hello", track_changes=True, author="Legal")
        doc.save()
        print("commits:", doc.history()["total_commits"])
        doc.revert(steps=1)
```

For the command line, MCP server, and skill, install the standalone program or npm package separately.

## First task: TypeScript (`Document`)

Pass `history: true` to record each `save()` so `revert()` works:

```typescript
import { Document } from '@attentionform/astra-engine';

const doc = await Document.create({ template: 'memo', history: true });
await doc.save('report.docx');
await doc.addParagraph('Next review is Friday.', { trackChanges: true });
await doc.save();
console.log((await doc.history()).totalCommits);
await doc.revert({ steps: 1 });
await doc.close();
```

Use `Document` rather than the low-level `DocxParser` for checked saves, conflict checks (`E_CONFLICT`), and history.

## If something does not work

- **The assistant shows no `astra` tools:** restart the assistant after `astra setup`.
- **Anything else:** run `astra doctor`. It says what works on this computer and what is missing.
- **`E_SANDBOX`:** the path is outside the allowed folders. Move the file into one, or run `astra setup --allowed-dir <dir>`, repeating `--allowed-dir` for every folder you want (the new list replaces the old one), then restart the assistant.
