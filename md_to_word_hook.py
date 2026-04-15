#!/usr/bin/env python3
"""
PostToolUse hook: converts any .md file just written/edited to .docx
Called by Claude Code after Write or Edit tool use.
stdin: JSON with tool_input (contains file_path) and tool_result.
"""
import sys
import json
import os

def main():
    try:
        data = json.load(sys.stdin)
    except Exception:
        sys.exit(0)

    fp = data.get("tool_input", {}).get("file_path", "")
    if not fp:
        # Some Edit calls use file_path at top level
        fp = data.get("file_path", "")

    if not fp or not fp.lower().endswith(".md"):
        sys.exit(0)

    if not os.path.exists(fp):
        sys.exit(0)

    hooks_dir = os.path.dirname(os.path.abspath(__file__))

    try:
        import importlib.util
        spec = importlib.util.spec_from_file_location(
            "md_converter",
            os.path.join(hooks_dir, "Markdown_to_MSword_conversion.py")
        )
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        out = mod.convert(fp)
        print(f"[md→docx] {os.path.basename(fp)} → {os.path.basename(out)}", file=sys.stderr)
    except Exception as exc:
        print(f"[md→docx] Conversion failed for {fp}: {exc}", file=sys.stderr)

if __name__ == "__main__":
    main()
