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

- The default author for a session or a command: MCP `open_document` `author`, CLI `--author <name>` (also the variable `ASTRA_AUTHOR`). An operation's own `author` wins.
- Accept or reject: `trackedChange` with `operation` `accept` or `reject` and `ids`, or `acceptAll` and `rejectAll`.
- List the changes with their ids: `inspect_document` `include: ["revisions"]`, or `astra inspect <file> --include revisions`.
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

A tracked change keeps the old text and the author name. To remove all review data, use `astra sanitize <in> <out> --accept-all-revisions --strip-comments` or MCP `sanitize_document`.
