#!/usr/bin/env python3
"""
Markdown to Word Converter — Option B
Stack: pypandoc (Pandoc) + mmdc (primary) + Playwright (fallback)
Mermaid render order: mmdc → Playwright → Kroki POST → Kroki GET → mermaid.ink
External: Pandoc (auto-downloadable), Node.js + mmdc (auto-installable)
"""

import subprocess
import sys
import os
import shutil as _shutil

required_packages = {
    'pypandoc':    'pypandoc',
    'playwright':  'playwright',
    'python-docx': 'docx',
}

for package_name, import_name in required_packages.items():
    try:
        __import__(import_name)
    except ImportError:
        print(f"Package '{package_name}' not found. Installing...")
        subprocess.check_call([sys.executable, '-m', 'pip', 'install', package_name])

def _find_cmd(name: str) -> str | None:
    """
    Find an executable on Windows, checking both bare name and .cmd/.exe variants,
    plus the Node.js default install directory which shutil.which can miss.
    """
    for candidate in [name, name + '.cmd', name + '.exe']:
        found = _shutil.which(candidate)
        if found:
            return found
    # Fallback: common Windows locations for Node/npm global bins
    node_dirs = [
        r"C:\Program Files\nodejs",
        r"C:\Program Files (x86)\nodejs",
        os.path.expandvars(r"%APPDATA%\npm"),
        os.path.expandvars(r"%ProgramFiles%\nodejs"),
    ]
    for d in node_dirs:
        for ext in ('', '.cmd', '.exe'):
            p = os.path.join(d, name + ext)
            if os.path.isfile(p):
                return p
    return None


# Ensure mmdc (mermaid CLI) is installed via npm
_MMDC = _find_cmd('mmdc')
if not _MMDC:
    _NPM = _find_cmd('npm')
    if _NPM:
        print("mmdc not found. Installing @mermaid-js/mermaid-cli via npm (one-time)...")
        try:
            subprocess.check_call([_NPM, 'install', '-g', '@mermaid-js/mermaid-cli'])
            _MMDC = _find_cmd('mmdc')
            if _MMDC:
                print(f"mmdc installed at: {_MMDC}")
            else:
                print("mmdc installed but not yet findable — web fallbacks will be used.")
        except Exception as e:
            print(f"npm install failed ({e}). Web renderers will be used as fallback.")
    else:
        print("npm not found. Web renderers will be used as fallback.")

import json
import tkinter as tk
from tkinter import filedialog, messagebox
import re
import base64
import tempfile
import shutil
import zlib
import urllib.request
import urllib.error

import pypandoc
from docx import Document as _Document
from docx.oxml import OxmlElement as _OxmlElement
from docx.oxml.ns import qn as _qn


# ---------------------------------------------------------------------------
# Mermaid rendering
# ---------------------------------------------------------------------------
# Render order:
#   1. mmdc        — local Node.js mermaid CLI; fully offline, handles all syntax
#   2. Playwright  — local headless Chromium + mermaid.js; handles complex syntax
#   3. Kroki POST  — plain-text HTTP body, no URL limits
#   4. Kroki GET   — zlib-compressed base64 URL
#   5. mermaid.ink — plain base64 URL (last resort)

def _sanitize_mermaid(code: str) -> str:
    """
    Normalise mermaid source before rendering.
    - CRLF → LF
    - Quote square-bracket node labels that contain { or } — these cause a parse
      error in mmdc/older mermaid versions when unquoted.
      e.g.  U[GOTO N{size}]  →  U["GOTO N{size}"]
    """
    code = code.replace("\r\n", "\n").replace("\r", "\n")

    # Match [label] where label contains { or } and is not already quoted
    # Negative lookahead (?!\[|") skips [[...]] nodes and ["..."] already-quoted labels
    code = re.sub(
        r'\[(?!\[|")([^\[\]"]*[{}][^\[\]"]*)\]',
        lambda m: f'["{m.group(1)}"]',
        code,
    )
    return code


def _kroki_encode(diagram_code: str) -> str:
    compressed = zlib.compress(diagram_code.encode("utf-8"), level=9)
    return base64.urlsafe_b64encode(compressed).decode("utf-8")


def _save_resp(resp, path: str):
    with open(path, "wb") as f:
        f.write(resp.read())


def _mmdc_sanitize(code: str) -> str:
    """
    Extra sanitization applied only before sending to mmdc.
    mmdc's lexer tokenises | as PIPE (edge-label delimiter) before the parser
    can determine it is inside a quoted label — even in ["..."] syntax.
    Two fixes applied here that are safe for mmdc but unnecessary for Playwright:

    1. Literal \\n → space  (prevents parser reset that re-exposes the | issue)
    2. | inside ["..."] quoted labels → ∣ (U+2223 DIVIDES, visually identical)
    """
    code = code.replace("\\n", " ")

    # Replace | with ∣ inside every ["quoted label"] node
    def _fix_pipes(m: re.Match) -> str:
        return '["' + m.group(1).replace("|", "\u2223") + '"]'

    code = re.sub(r'\["([^"]*)"\]', _fix_pipes, code)
    return code


def _render_mmdc(diagram_code: str, output_path: str) -> bool:
    """Render via mmdc. Uses shell=True so Windows .cmd scripts run correctly."""
    mmdc = _MMDC or _find_cmd('mmdc')
    if not mmdc:
        raise FileNotFoundError("mmdc not found")

    tmp_in = output_path + ".mmd"
    try:
        with open(tmp_in, "w", encoding="utf-8") as f:
            f.write(_mmdc_sanitize(diagram_code))
        # shell=True lets Windows resolve .cmd scripts without needing cmd /c explicitly
        cmd = f'"{mmdc}" -i "{tmp_in}" -o "{output_path}" -b white -s 2'
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60, shell=True)
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip()[:300])
    finally:
        if os.path.exists(tmp_in):
            os.remove(tmp_in)
    return True


def _render_playwright(diagram_code: str, output_path: str) -> bool:
    """Render using local headless Chromium via Playwright + mermaid.js CDN."""
    from playwright.sync_api import sync_playwright

    html = f"""<!DOCTYPE html>
<html>
<head>
<style>body{{margin:0;padding:20px;background:white;}}#diagram{{display:inline-block;}}</style>
</head>
<body>
<div id="diagram" class="mermaid"></div>
<script src="https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"></script>
<script>
  document.getElementById('diagram').textContent = {json.dumps(diagram_code)};
  mermaid.initialize({{startOnLoad:true, theme:'default', securityLevel:'loose'}});
</script>
</body>
</html>"""

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(viewport={"width": 1400, "height": 900})
        page.set_content(html, wait_until="networkidle")
        page.wait_for_selector("#diagram svg", timeout=15000)
        page.query_selector("#diagram").screenshot(path=output_path)
        browser.close()
    return True


def render_mermaid_to_png(diagram_code: str, output_path: str) -> bool:
    """Render mermaid diagram to PNG, trying five methods in order."""
    diagram_code = _sanitize_mermaid(diagram_code)
    headers = {"User-Agent": "md-to-word-converter/1.0"}

    # 1 — mmdc (local)
    try:
        _render_mmdc(diagram_code, output_path)
        print("[Mermaid] Rendered via mmdc (local)")
        return True
    except Exception as exc:
        print(f"[Mermaid] mmdc failed ({exc}), trying Playwright...")

    # 2 — Playwright (local)
    try:
        _render_playwright(diagram_code, output_path)
        print("[Mermaid] Rendered via Playwright (local)")
        return True
    except Exception as exc:
        print(f"[Mermaid] Playwright failed ({exc}), trying Kroki POST...")

    # 3 — Kroki POST
    try:
        req = urllib.request.Request(
            "https://kroki.io/mermaid/png",
            data=diagram_code.encode("utf-8"),
            headers={**headers, "Content-Type": "text/plain"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=20) as resp:
            _save_resp(resp, output_path)
        print("[Mermaid] Rendered via Kroki POST")
        return True
    except Exception as exc:
        print(f"[Mermaid] Kroki POST failed ({exc}), trying Kroki GET...")

    # 4 — Kroki GET
    try:
        req = urllib.request.Request(
            f"https://kroki.io/mermaid/png/{_kroki_encode(diagram_code)}", headers=headers
        )
        with urllib.request.urlopen(req, timeout=20) as resp:
            _save_resp(resp, output_path)
        print("[Mermaid] Rendered via Kroki GET")
        return True
    except Exception as exc:
        print(f"[Mermaid] Kroki GET failed ({exc}), trying mermaid.ink...")

    # 5 — mermaid.ink
    try:
        encoded = base64.urlsafe_b64encode(diagram_code.encode("utf-8")).decode("utf-8")
        req = urllib.request.Request(
            f"https://mermaid.ink/img/{encoded}?type=png&bgColor=white&scale=2",
            headers=headers,
        )
        with urllib.request.urlopen(req, timeout=20) as resp:
            _save_resp(resp, output_path)
        print("[Mermaid] Rendered via mermaid.ink")
        return True
    except Exception as exc:
        print(f"[Mermaid] All renderers failed ({exc}). Diagram: {diagram_code[:60]!r}")
        return False


def preprocess_mermaid(text: str, temp_dir: str) -> tuple:
    """
    Find all ```mermaid blocks, render each to PNG, replace with
    a standard markdown image reference pointing at the temp PNG.
    Returns (modified_text, list_of_temp_png_paths).
    """
    temp_files = []
    counter = [0]

    def replacer(match):
        code = match.group(1).strip()
        idx = counter[0]
        counter[0] += 1
        png_path = os.path.join(temp_dir, f"mermaid_{idx}.png")
        # Pandoc needs forward slashes even on Windows
        png_ref = png_path.replace("\\", "/")
        if render_mermaid_to_png(code, png_path):
            temp_files.append(png_path)
            return f"![Mermaid Diagram {idx}]({png_ref})"
        else:
            temp_files.append(None)
            return (
                f"\n> **[Mermaid diagram {idx} — render failed]**\n"
                f"```\n{code}\n```\n"
            )

    pattern = re.compile(r"```mermaid\n(.*?)```", re.DOTALL | re.IGNORECASE)
    processed = pattern.sub(replacer, text)
    return processed, temp_files


# ---------------------------------------------------------------------------
# Pandoc availability check
# ---------------------------------------------------------------------------

def _add_table_borders(docx_path: str):
    """Open a docx and apply single-line borders to every table."""
    doc = _Document(docx_path)
    for table in doc.tables:
        tbl = table._tbl
        tblPr = tbl.find(_qn('w:tblPr'))
        if tblPr is None:
            tblPr = _OxmlElement('w:tblPr')
            tbl.insert(0, tblPr)

        # Remove any existing tblBorders element before adding fresh one
        for existing in tblPr.findall(_qn('w:tblBorders')):
            tblPr.remove(existing)

        tblBorders = _OxmlElement('w:tblBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            el = _OxmlElement(f'w:{side}')
            el.set(_qn('w:val'),   'single')
            el.set(_qn('w:sz'),    '4')       # ½pt line
            el.set(_qn('w:space'), '0')
            el.set(_qn('w:color'), '000000')
            tblBorders.append(el)
        tblPr.append(tblBorders)

    doc.save(docx_path)


def ensure_pandoc() -> str | None:
    """
    Check pandoc is available. Offer to auto-download if not.
    Returns version string on success, None if unavailable.
    """
    try:
        return pypandoc.get_pandoc_version()
    except OSError:
        return None


def try_download_pandoc() -> bool:
    """Attempt to auto-download pandoc via pypandoc."""
    try:
        pypandoc.download_pandoc()
        return True
    except Exception as exc:
        print(f"Pandoc download failed: {exc}")
        return False


# ---------------------------------------------------------------------------
# Main conversion
# ---------------------------------------------------------------------------

def convert(md_path: str) -> str:
    with open(md_path, "r", encoding="utf-8") as fh:
        text = fh.read()

    temp_dir = tempfile.mkdtemp(prefix="md2docx_B_")
    try:
        # Step 1: render mermaid blocks → PNGs
        processed_text, temp_pngs = preprocess_mermaid(text, temp_dir)

        # Step 2: write processed markdown to a temp file
        # (pypandoc.convert_text has resource-path limitations for local images;
        #  convert_file with temp input is more reliable)
        temp_md = os.path.join(temp_dir, "input.md")
        with open(temp_md, "w", encoding="utf-8") as fh:
            fh.write(processed_text)

        out_path = os.path.splitext(md_path)[0] + ".docx"

        # Step 3: call pandoc via pypandoc
        extra_args = [
            "--standalone",
            f"--resource-path={temp_dir}",
        ]

        pypandoc.convert_file(
            temp_md,
            "docx",
            outputfile=out_path,
            extra_args=extra_args,
        )

        print("[Tables] Applying borders...")
        _add_table_borders(out_path)
        print(f"[Done] File written: {out_path}")
        return out_path

    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


# ---------------------------------------------------------------------------
# GUI entry point
# ---------------------------------------------------------------------------

def main():
    root = tk.Tk()
    root.withdraw()

    # --- Pandoc check ---
    version = ensure_pandoc()
    if version is None:
        answer = messagebox.askyesno(
            "Pandoc Not Found",
            "Pandoc is not installed or not on PATH.\n\n"
            "Would you like pypandoc to download it automatically?\n"
            "(~30 MB, saved to your user directory)",
        )
        if answer:
            messagebox.showinfo(
                "Downloading Pandoc",
                "Pandoc is downloading in the background.\n"
                "This may take a moment — click OK and wait for the next prompt.",
            )
            if try_download_pandoc():
                version = ensure_pandoc() or "unknown"
                messagebox.showinfo(
                    "Pandoc Ready",
                    f"Pandoc downloaded successfully (v{version}).\n"
                    "You can now convert files.",
                )
            else:
                messagebox.showerror(
                    "Download Failed",
                    "Could not download Pandoc automatically.\n"
                    "Please install it manually from:\nhttps://pandoc.org/installing.html",
                )
                return
        else:
            messagebox.showinfo(
                "Install Pandoc",
                "Please install Pandoc from:\nhttps://pandoc.org/installing.html\n"
                "Then re-run this script.",
            )
            return

    # --- File picker ---
    md_path = filedialog.askopenfilename(
        title="Select Markdown File",
        filetypes=[
            ("Markdown files", "*.md *.markdown"),
            ("All files", "*.*"),
        ],
    )
    if not md_path:
        return

    # --- Verify Playwright Chromium (after file selected, before conversion) ---
    print("Verifying Playwright Chromium...")
    subprocess.check_call(
        [sys.executable, '-m', 'playwright', 'install', 'chromium'],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    print("Playwright Chromium ready.")

    try:
        out_path = convert(md_path)
        #messagebox.showinfo(
        #    "Success",
        #    f"Converted with Pandoc v{version}.\n\nSaved to:\n{out_path}",
        #)
    except Exception as exc:
        messagebox.showerror("Option B — Error", f"Conversion failed:\n{exc}")


if __name__ == "__main__":
    main()
