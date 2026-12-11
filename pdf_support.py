"""تحويل Markdown إلى PDF محليًا عبر HTML ومحرك Microsoft Edge إن كان متوفرًا."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

import markdown
from bs4 import BeautifulSoup

from mermaid_support import extract_mermaid_blocks, render_mermaid_blocks


CSS = """
@page { size: A4; margin: 18mm 16mm 18mm 16mm; }
html, body { direction: rtl; text-align: right; font-family: 'Segoe UI', Arial, sans-serif; }
body { color: #1A202C; font-size: 12pt; line-height: 1.65; }
h1, h2, h3, h4, h5, h6 { color: #1A365D; page-break-after: avoid; }
h1 { font-size: 22pt; } h2 { font-size: 18pt; } h3 { font-size: 16pt; }
p, li, td, th { direction: rtl; }
a { color: #2B6CB0; }
img { max-width: 100%; height: auto; }
table { width: 100%; border-collapse: collapse; direction: rtl; page-break-inside: avoid; }
th, td { border: 1px solid #CBD5E0; padding: 6px; vertical-align: top; }
th { background: #2C5282; color: white; }
pre, code { direction: ltr; text-align: left; font-family: Consolas, monospace; }
pre { background: #F7FAFC; border: 1px solid #E2E8F0; padding: 10px; white-space: pre-wrap; page-break-inside: avoid; }
blockquote { margin-right: 0; border-right: 4px solid #4299E1; background: #EDF2F7; padding: 8px 12px; }
.mermaid-fallback { color: #C53030; font-weight: bold; }
"""


def find_edge() -> str | None:
    candidates = []
    candidates.extend([
        shutil.which("msedge"),
        shutil.which("microsoft-edge"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ])
    for candidate in candidates:
        if candidate:
            path = Path(candidate)
            if path.is_file():
                return str(path)
    return None


def convert_md_to_pdf(input_file, output_file, render_mermaid=False) -> Path:
    input_path = Path(input_file).resolve(strict=True)
    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        md_text = input_path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        md_text = input_path.read_text(encoding="utf-8-sig")

    md_text, mermaid_blocks = extract_mermaid_blocks(md_text)
    html_body = markdown.markdown(md_text, extensions=["extra", "sane_lists"])
    soup = BeautifulSoup(html_body, "html.parser")

    mermaid_results = []
    with tempfile.TemporaryDirectory(prefix="md-to-pdf-") as temp_dir:
        temp_path = Path(temp_dir)
        if render_mermaid and mermaid_blocks:
            mermaid_results = render_mermaid_blocks(
                mermaid_blocks,
                project_dir=Path(__file__).resolve().parent,
                output_dir=temp_path,
            )

        for placeholder in soup.select("div.mermaid-placeholder"):
            try:
                index = int(placeholder.get("data-mermaid-index", "-1"))
                code = mermaid_blocks[index]
            except (ValueError, IndexError):
                continue

            if render_mermaid and index < len(mermaid_results):
                result = mermaid_results[index]
                if result.image_path:
                    image = soup.new_tag("img")
                    image["src"] = result.image_path.resolve().as_uri()
                    image["alt"] = "مخطط Mermaid"
                    placeholder.replace_with(image)
                    continue
                warning = soup.new_tag("p", attrs={"class": "mermaid-fallback"})
                warning.string = f"تعذّر تصيير مخطط Mermaid: {result.error}"
                placeholder.replace_with(warning)

            pre = soup.new_tag("pre")
            code_tag = soup.new_tag("code")
            code_tag.string = code
            pre.append(code_tag)
            placeholder.replace_with(pre)

        html_path = temp_path / "document.html"
        document_html = """<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><base href="{base}"><style>{css}</style></head><body>{body}</body></html>""".format(
            base=input_path.parent.resolve().as_uri() + "/",
            css=CSS,
            body=str(soup),
        )
        html_path.write_text(document_html, encoding="utf-8")

        edge = find_edge()
        if not edge:
            raise RuntimeError("لا يوجد Microsoft Edge محليًا؛ لا يمكن إنشاء PDF بديل عربي موثوق حاليًا.")

        command = [
            edge,
            "--headless",
            "--disable-gpu",
            "--no-sandbox",
            "--allow-file-access-from-files",
            f"--print-to-pdf={output_path.resolve()}",
            str(html_path.resolve()),
        ]
        try:
            subprocess.run(command, check=True, capture_output=True, timeout=180, shell=False)
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("انتهت مهلة تحويل Markdown إلى PDF") from exc
        except subprocess.CalledProcessError as exc:
            detail = exc.stderr.decode("utf-8", errors="replace") if isinstance(exc.stderr, bytes) else str(exc.stderr or "")
            raise RuntimeError(detail.strip() or "فشل محرك Edge في إنشاء PDF") from exc

    if not output_path.is_file() or output_path.stat().st_size == 0:
        raise RuntimeError("لم ينتج محرك PDF ملفًا صالحًا")
    return output_path
