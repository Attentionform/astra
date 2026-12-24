# Tracked changes and comments

## Tracked changes

Add `"trackChanges": true` and an `author` to an edit. Word then shows it as a tracked change that a person can accept or reject.

```json
[
  { "action": "replace", "target": "3F2A9C10", "find": "30 days", "text": "45 days", "trackChanges": true, "author": "Reviewer" }
]
```

A second way is the `trackedChange` action:

```json
[
  { "action": "trackedChange", "operation": "insert", "target": "3F2A9C10", "text": "Added text", "author": "Reviewer" },
  { "action": "trackedChange", "operation": "delete", "target": "3F2A9C10", "text": "Words to delete", "author": "Reviewer" }
]
```

- Every edit takes `trackChanges`, `author` and `date`: text, formatting, moves, table rows and cells, lists, page setup, sections, headers and footers, images, fields. `"trackChanges": false` keeps one edit untracked in a document that tracks changes.
- The default author for a session or a command: MCP `open_document` `author`, CLI `--author <name>` (also the variable `ASTRA_AUTHOR`). An operation's own `author` wins.
- Accept or reject: `trackedChange` with `operation` `accept` or `reject` and `ids`, or `acceptAll` and `rejectAll`. Any id of a change selects the whole change, as in Word: an inserted row, or a run of inserted paragraphs, goes as one.
- To accept or reject one paragraph of a longer change alone (one cell of an inserted row, one of several inserted paragraphs), use `target` with that paragraph's node id instead of `ids`. The change's record lists them under `pieces`.
- List the changes with their ids: `inspect_document` `include: ["revisions"]`, or `astra inspect <file> --include revisions`. One record is one change as Word lists it.
- A reply with `revisionsPending` above 0 says that tracked changes are still in the file. Say so to the user.

## Comments

```json
[
  { "action": "comment", "operation": "insert", "target": "3F2A9C10", "text": "Check this figure", "author": "Reviewer" },
  { "action": "comment", "operation": "reply", "target": "<commentId>", "text": "Done" },
  { "action": "comment", "operation": "resolve", "target": "<commentId>" }
]
```

The `target` of `reply`, `resolve`, `unresolve` and `delete` is a comment id. List the ids with `include: ["comments"]` (`--include comments`). Page through many with `reviewOffset` and `reviewLimit` (`--review-offset`, `--review-limit`); look at one with `commentId` (`--comment <id>`).

## Search in comments

`astra search <file> "phrase" --scope comments` (MCP `scope: "comments"`).

## Before you share the file

A tracked change keeps the old text and the author name. To remove all review data, use `astra sanitize <in> <out> --profile recipient` (accepts changes; removes comments, macros and hidden text) or MCP `sanitize_document`.
