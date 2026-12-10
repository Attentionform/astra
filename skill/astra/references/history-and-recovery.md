# History and recovery

ASTra can keep a history of a file in a hidden folder next to it (`.astra/`). Each save is a revision. You can look at the revisions, undo, redo and get back the original file.

| Job | MCP | Command line |
|---|---|---|
| Start a history for a file | each `save_document` records a revision | `astra history <file> --init` (do this before the first edit) |
| List the revisions | `get_document_history` | `astra history <file>` |
| See what an undo would change | `preview_revert` | `astra preview-revert <file> --steps 1` |
| Undo | `revert_document` `steps: 1` | `astra revert <file> --steps 1` |
| Redo an undo | `redo_document` | `astra redo <file>` |
| Save the original bytes | `export_original_document` | `astra history <file> --export-original original.docx` |
| Put the original back | `restore_original_document` | `astra history <file> --restore-original` |

- An undo is a new revision. Nothing is lost; redo undoes it.
- A command refuses to undo when the file was changed outside ASTra since the last revision. It says so and names the next step.
- `--steps <n>` goes back `n` revisions. `astra history` shows how many there are.
- Recovery of the original works only when the history captured it at the start. The reply field `original.available` says whether it did.
- Without a history, use `--backup` on `astra batch` to keep one copy before the first write.
