# attentionform-astra-validator

> **ASTra** — Let AI edit Word files. See what changed, and undo it.
> By default, a change that would add a schema error to the file is not saved.
>
> - **Not a screen editor.** Page images and PDFs need Word (Windows) or LibreOffice. A schema check is not a layout check.
> - **History (undo):** automatic for file saves in the assistant (MCP) and Python; opt-in in the terminal (`astra history <file> --init`) and TypeScript `Document` (`history: true`).
> - **License:** Business Source License 1.1 (`BUSL-1.1`, source-available, not open source). Free for individuals working alone, schools, qualifying non-profits, public bodies, small organizations (under USD 250,000 gross revenue and at most 10 people), and products under USD 250,000 gross revenue; competing offerings require a commercial license. Each version converts to Apache-2.0 four years after release.
> - **Links:** [Docs](https://github.com/Attentionform/astra/blob/main/docs/README.md) · [For companies](https://github.com/Attentionform/astra/blob/main/docs/companies.md) · [Discord](https://discord.gg/N66TCBb6WM)

The Word file validator (Microsoft's Open XML SDK, built as one program) that [`attentionform-astra`](https://pypi.org/project/attentionform-astra/) checks every saved file with. It is a separate package only because of its size; `pip install attentionform-astra` installs it for you.

`attentionform_astra_validator.binary_path()` returns the program, for wheels for Linux (glibc), macOS and Windows on x64 and arm64. Alpine and other musl Linux systems are not supported.
