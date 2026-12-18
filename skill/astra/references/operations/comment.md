# Operation `comment`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `insert`, `reply`, `resolve`, `unresolve`, `delete`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "comment" | yes |  |
| `operation` | "insert" \| "reply" \| "resolve" \| "unresolve" \| "delete" | yes |  |
| `target` | string (1 to 256 characters) | yes |  |
| `text` | string (1 to 50000 characters) | no |  |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Notes

- resolve, unresolve and delete take the comment id as 3 or comment:3.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

comment_insert:

```json
{"action":"comment","operation":"insert","target":"<nodeId>","text":"Review note"}
```

comment_reply:

```json
{"action":"comment","operation":"reply","target":"<commentId>","text":"Agreed"}
```

comment_resolve:

```json
{"action":"comment","operation":"resolve","target":"<commentId>"}
```

comment_unresolve:

```json
{"action":"comment","operation":"unresolve","target":"<commentId>"}
```

comment_delete:

```json
{"action":"comment","operation":"delete","target":"<commentId>"}
```
