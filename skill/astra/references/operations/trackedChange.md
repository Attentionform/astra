# Operation `trackedChange`

Generated from `OperationSchema`. Do not edit. Run `npm run gen:skill`.

Needs `operation`, one of: `acceptAll`, `rejectAll`, `accept`, `reject`, `insert`, `delete`.

| Field | Type | Required | Note |
|---|---|---|---|
| `action` | "trackedChange" | yes |  |
| `operation` | "acceptAll" \| "rejectAll" \| "accept" \| "reject" \| "insert" \| "delete" | yes |  |
| `ids` | array of integer (at least 1 items) | no | Ids of the changes, as inspect lists them. |
| `target` | string (at least 1 characters) | no |  |
| `text` | string | no |  |
| `occurrence` | integer (at least 1) | no | With target: which change of the node, from 1. |
| `author` | string (1 to 128 characters) | no |  |
| `date` | string | no |  |
| `expectedVersion` | integer | no | The version of the node that the caller read; the edit is refused when the node has changed since. |

## Notes

- accept and reject select by ids (any id of a change selects the whole change, as Word does), by author, or by target (only the revisions inside that node).
- The result reports revisionResolution, and revisionsUnresolved with revisionsRemedy when some remain.

## Examples

Replace `<...Id>` with ids that `astra inspect` or `inspect_document` gave you.

trackedChange_insert:

```json
{"action":"trackedChange","operation":"insert","target":"<nodeId>","text":"Added text","author":"Reviewer"}
```

trackedChange_delete:

```json
{"action":"trackedChange","operation":"delete","target":"<nodeId>","text":"Words to delete","author":"Reviewer"}
```

trackedChange_accept:

```json
{"action":"trackedChange","operation":"accept","ids":[1]}
```

trackedChange_reject:

```json
{"action":"trackedChange","operation":"reject","ids":[1]}
```

trackedChange_acceptAll:

```json
{"action":"trackedChange","operation":"acceptAll"}
```

trackedChange_rejectAll:

```json
{"action":"trackedChange","operation":"rejectAll"}
```
