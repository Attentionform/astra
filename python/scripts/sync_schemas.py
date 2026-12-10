#!/usr/bin/env python3
"""Writes src/attentionform_astra/_tools.json from the generated MCP schemas (schemas/mcp/*.json), so that Python offers the same tools as TypeScript.

Run it after `npm run gen:schemas`; a test fails when the copy is out of date. `--check` only compares.
"""
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO = HERE.parent.parent
OUT = HERE.parent / "src" / "attentionform_astra" / "_tools.json"


def build() -> str:
    tools = []
    for path in sorted((REPO / "schemas" / "mcp").glob("*.json")):
        data = json.loads(path.read_text(encoding="utf-8"))
        tools.append({"name": data["name"], "description": data["description"], "input_schema": data["parameters"]})
    return json.dumps(tools, indent=1, ensure_ascii=False) + "\n"


if __name__ == "__main__":
    text = build()
    if "--check" in sys.argv:
        if not OUT.exists() or OUT.read_text(encoding="utf-8") != text:
            print("python/src/attentionform_astra/_tools.json is out of date: run python/scripts/sync_schemas.py", file=sys.stderr)
            sys.exit(1)
    else:
        OUT.write_text(text, encoding="utf-8")
        print(f"wrote {OUT} ({len(json.loads(text))} tools)")
