# Agent skills (`astra skill`)

ASTra bundles an agent skill (instructions, workflow rules, and error-recovery habits) directly inside the `astra` CLI and standalone binary. The skill teaches coding agents the safe ASTra workflow: read compact outlines, edit by node ID, keep batches atomic, validate before saving, respect history defaults, and handle `E_CONFLICT` cleanly.

It works for **both** ways an agent uses ASTra: it instructs the agent to call the MCP tools when connected, and the `astra` CLI otherwise.

## Install

```bash
# Install for one or more assistants (user scope by default)
astra skill install --agent claude
astra skill install --agent claude,codex,cursor

# Install for every supported assistant without duplicate copies
astra skill install --agent all

# Install into the current repository instead of your user home directory
astra skill install --agent claude,vscode --scope project

# Install into a custom skills folder
astra skill install --dir ./my-agent/skills

# Replace an existing folder not originally created by `astra skill install`
astra skill install --agent claude --force
```

## Supported assistants and folders

| Agent | `--agent` | User scope | Project scope |
| --- | --- | --- | --- |
| Claude Code | `claude` | `~/.claude/skills/astra` | `.claude/skills/astra` |
| OpenAI Codex | `codex` | `~/.agents/skills/astra` | `.agents/skills/astra` |
| Gemini CLI | `gemini` | `~/.gemini/skills/astra` | `.gemini/skills/astra` |
| opencode | `opencode` | `$XDG_CONFIG_HOME/opencode/skills/astra` (default `~/.config/opencode/skills/astra`) | `.opencode/skills/astra` |
| Antigravity | `antigravity` | `~/.gemini/config/skills/astra` | `.agents/skills/astra` |
| Cursor | `cursor` | `~/.cursor/skills/astra` | `.cursor/skills/astra` |
| VS Code (Copilot) | `vscode` | `~/.copilot/skills/astra` | `.github/skills/astra` |

**No duplicate listings:** Cursor also reads Claude Code and Codex skill folders, and VS Code also reads Codex's folder. When you pass `--agent all` or run `astra setup`, ASTra skips writing a second copy for agents that already see another selected agent's copy.

## Inspect, print, and remove

```bash
astra skill list                  # shows folders and whether each is installed
astra skill print                 # prints SKILL.md to stdout
astra skill print --json          # JSON output with file content
astra setup --remove              # removes MCP entries and skill folders made by ASTra
```

Every installed `SKILL.md` carries an `astra-version` stamp. Re-running `astra skill install` updates older ASTra-managed copies and refuses to overwrite a folder ASTra did not create unless you pass `--force`.

## Using with `astra setup`

The standalone installer runs `astra setup`, which installs both the skill and the MCP server registration together. To install only the MCP entry, pass `--no-skill`; to install only the skill, pass `--no-mcp`.

Note: `astra setup` refuses to register an MCP server pointing at a temporary `npx` folder. If you only want the skill via `npx`, run `npx @attentionform/astra setup --no-mcp` or `npx @attentionform/astra skill install --agent claude`.
