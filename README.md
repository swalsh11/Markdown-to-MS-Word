# Markdown to MS Word Converter

Converts Markdown (`.md`) files to Word (`.docx`) automatically when Claude Code writes or edits them, and also works as a standalone converter.

## Files

| File | Purpose |
|------|---------|
| `Markdown_to_MSword_conversion.py` | Core converter — Pandoc + Mermaid rendering |
| `md_to_word_hook.py` | Claude Code `PostToolUse` hook that triggers conversion |

---

## How it works

### Conversion (`Markdown_to_MSword_conversion.py`)

- Uses **pypandoc** (Pandoc) as the conversion engine
- Renders **Mermaid diagrams** to PNG with a five-method fallback chain:
  1. `mmdc` (local Node.js CLI — fully offline)
  2. Playwright (headless Chromium + mermaid.js CDN)
  3. Kroki POST (plain-text HTTP)
  4. Kroki GET (zlib-compressed base64 URL)
  5. mermaid.ink (last resort)
- Applies **table borders** to all tables in the output `.docx`
- Output file is saved alongside the source `.md` file with the same base name

### Claude Code hook (`md_to_word_hook.py`)

- Hooks into Claude Code's `PostToolUse` event for `Write` and `Edit` tools
- Reads the `tool_input.file_path` from stdin JSON
- Skips non-`.md` files silently
- Calls `Markdown_to_MSword_conversion.convert()` and logs result to stderr

---

## Installation

### 1. Install dependencies

```bash
pip install pypandoc python-docx playwright
python -m playwright install chromium
```

Pandoc must be available on `PATH` (`sudo apt install pandoc` or https://pandoc.org/installing.html).

Optional — Mermaid CLI for fully offline diagram rendering:
```bash
npm install -g @mermaid-js/mermaid-cli
```

### 2. Install the Claude Code hook

Copy both files to your Claude hooks directory:

```bash
mkdir -p ~/.claude/hooks
cp Markdown_to_MSword_conversion.py ~/.claude/hooks/
cp md_to_word_hook.py ~/.claude/hooks/
chmod +x ~/.claude/hooks/md_to_word_hook.py
```

Add the hook to `~/.claude/settings.json`:

```json
{
  "hooks": {
    "PostToolUse": [
      {
        "matcher": "Write|Edit",
        "hooks": [
          {
            "type": "command",
            "command": "python3 /home/YOUR_USERNAME/.claude/hooks/md_to_word_hook.py"
          }
        ]
      }
    ]
  }
}
```

Replace `YOUR_USERNAME` with your Linux username.

---

## Standalone use

Run the GUI file picker directly:

```bash
python3 Markdown_to_MSword_conversion.py
```

Or call `convert()` from another script:

```python
from Markdown_to_MSword_conversion import convert
out = convert("/path/to/file.md")
print(f"Written: {out}")
```

---

## Requirements

- Python 3.10+
- Pandoc 2.x+
- pypandoc, python-docx, playwright (pip)
- Node.js + mmdc (optional, for offline Mermaid)
