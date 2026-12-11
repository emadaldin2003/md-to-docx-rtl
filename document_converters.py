"""محولات عكسية بين Word/PDF وMarkdown، دون خدمات خارجية."""

from __future__ import annotations

import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from pypdf import PdfReader


def _escape_markdown_table(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", "<br>")


def _run_markdown(run) -> str:
    text = run.text
    if not text:
        return ""
    text = text.replace("\\", "\\\\").replace("*", "\\*").replace("_", "\\_")
    if run.bold:
        text = f"**{text}**"
    if run.italic:
        text = f"*{text}*"
    if run.font.strike:
        text = f"~~{text}~~"
    return text


def docx_to_markdown(input_file, output_file) -> tuple[Path, Path]:
    input_path = Path(input_file).resolve(strict=True)
    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    assets_dir = output_path.with_name(output_path.stem + "_images")
    assets_dir.mkdir(parents=True, exist_ok=True)

    document = Document(str(input_path))
    lines: list[str] = []
    image_counter = 0

    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            from docx.text.paragraph import Paragraph
            paragraph = Paragraph(child, document)
            text = "".join(_run_markdown(run) for run in paragraph.runs)

            if not text.strip():
                for blip in child.xpath(".//a:blip"):
                    rid = blip.get(qn("r:embed"))
                    if not rid:
                        continue
                    image_part = paragraph.part.related_parts.get(rid)
                    if image_part is None:
                        continue
                    suffix = Path(image_part.partname).suffix or ".png"
                    image_counter += 1
                    image_path = assets_dir / f"image_{image_counter}{suffix}"
                    image_path.write_bytes(image_part.blob)
                    rel = image_path.relative_to(output_path.parent).as_posix()
                    text = f"![صورة]({rel})"

            style_name = (paragraph.style.name or "").lower()
            if style_name.startswith("heading"):
                match = re.search(r"(\d)", style_name)
                level = int(match.group(1)) if match else 1
                level = min(max(level, 1), 6)
                lines.extend([f"{'#' * level} {paragraph.text.strip()}", ""])
                continue

            if "caption" in style_name:
                lines.extend([text.strip(), ""])
                continue

            if "quote" in style_name:
                lines.extend(["> " + text.strip(), ""])
                continue

            if "list bullet" in style_name:
                lines.extend([f"- {text.strip()}", ""])
                continue

            num_pr = paragraph._p.pPr.find(qn("w:numPr")) if paragraph._p.pPr is not None else None
            if num_pr is not None:
                lines.extend([f"1. {text.strip()}", ""])
                continue

            if text.strip():
                lines.extend([text.strip(), ""])

        elif child.tag == qn("w:tbl"):
            from docx.table import Table
            table = Table(child, document)
            rows = table.rows
            if not rows:
                continue
            column_count = len(rows[0].cells)
            for row_index, row in enumerate(rows):
                cells = [_escape_markdown_table(cell.text.strip()) for cell in row.cells]
                cells += [""] * (column_count - len(cells))
                lines.append("| " + " | ".join(cells[:column_count]) + " |")
                if row_index == 0:
                    lines.append("| " + " | ".join(["---"] * column_count) + " |")
            lines.append("")

    output_path.write_text("\n".join(lines).strip() + "\n", encoding="utf-8")
    return output_path, assets_dir


def _is_likely_heading(line: str) -> bool:
    line = line.strip()
    if not line or len(line) > 90:
        return False
    if line.endswith((".", "،", ":", ";")):
        return False
    words = line.split()
    if len(words) > 14:
        return False
    return bool(re.match(r"^[\d0-9١-٢٣٤٥٦٧٨٩]|^[A-Za-z][A-Za-z0-9 ._-]{0,60}$|^[\u0600-\u06FF][^.!?]{0,60}$", line))


def pdf_to_markdown(input_file, output_file) -> tuple[Path, Path]:
    input_path = Path(input_file).resolve(strict=True)
    output_path = Path(output_file)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    assets_dir = output_path.with_name(output_path.stem + "_images")
    assets_dir.mkdir(parents=True, exist_ok=True)

    reader = PdfReader(str(input_path), strict=False)
    lines: list[str] = []
    image_counter = 0

    for page_index, page in enumerate(reader.pages, start=1):
        lines.append(f"## صفحة {page_index}")
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""

        if text.strip():
            for raw_line in text.splitlines():
                line = raw_line.strip()
                if not line:
                    continue
                if _is_likely_heading(line):
                    lines.extend([f"### {line}", ""])
                else:
                    lines.extend([line, ""])
        else:
            lines.extend(["[تعذّر استخراج نص هذه الصفحة؛ قد تحتاج إلى OCR.]", ""])

        try:
            images = getattr(page, "images", [])
            for image in images:
                image_counter += 1
                data = getattr(image, "data", None)
                name = getattr(image, "name", None)
                if data is None:
                    continue
                suffix = Path(str(name)).suffix if name else ".bin"
                if suffix.lower() not in (".png", ".jpg", ".jpeg", ".tiff", ".bmp", ".webp"):
                    suffix = ".png"
                image_path = assets_dir / f"page_{page_index}_image_{image_counter}{suffix}"
                image_path.write_bytes(data)
                rel = image_path.relative_to(output_path.parent).as_posix()
                lines.extend([f"![صورة]({rel})", ""])
        except Exception:
            pass

    output_path.write_text("\n".join(lines).strip() + "\n", encoding="utf-8")
    return output_path, assets_dir
