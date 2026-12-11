"""دعم محلي لاكتشاف مخططات Mermaid وتصويرها إن توفر ممرّ Mermaid CLI."""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Iterable


class MermaidRenderResult:
    def __init__(self, index: int, code: str, image_path: Path | None = None, error: str | None = None):
        self.index = index
        self.code = code
        self.image_path = image_path
        self.error = error


def extract_mermaid_blocks(markdown_text: str) -> tuple[str, list[str]]:
    """استبدال كتل Mermaid بعناصر HTML مؤقتة مع الاحتفاظ بالكود منفردًا."""
    blocks: list[str] = []
    output_lines: list[str] = []
    index = 0
    in_mermaid = False
    fence_char = ""
    code_lines: list[str] = []

    for line in markdown_text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        stripped = line.strip()
        if not in_mermaid:
            if stripped.startswith("```mermaid") or stripped.startswith("~~~mermaid"):
                in_mermaid = True
                fence_char = "`" if stripped.startswith("```") else "~"
                code_lines = []
                output_lines.append(f'<div class="mermaid-placeholder" data-mermaid-index="{len(blocks)}"></div>')
                continue
            output_lines.append(line)
            continue

        if stripped.startswith(fence_char * 3):
            code = "\n".join(code_lines).strip()
            blocks.append(code)
            in_mermaid = False
            fence_char = ""
            code_lines = []
            continue
        code_lines.append(line)

    if in_mermaid:
        code = "\n".join(code_lines).strip()
        blocks.append(code)

    return "\n".join(output_lines), blocks


def find_node_executable() -> str | None:
    frozen_base = getattr(__import__("sys"), "_MEIPASS", None)
    if frozen_base:
        bundled_node = Path(frozen_base) / "node.exe"
        if bundled_node.is_file():
            return str(bundled_node)

    for candidate in (
        shutil.which("node"),
        r"C:\Program Files\nodejs\node.exe",
        r"C:\Program Files (x86)\nodejs\node.exe",
    ):
        if candidate:
            path = Path(candidate)
            if path.is_file():
                return str(path)
    return None


def find_mermaid_cli(project_dir: Path | None = None) -> str | None:
    """البحث عن Mermaid CLI من مسار المشروع أو PATH، دون تثبيت أي شيء تلقائيًا."""
    candidates: list[Path] = []

    if project_dir:
        candidates.append(project_dir / "node_modules" / ".bin" / "mmdc.cmd")
        candidates.append(project_dir / "node_modules" / ".bin" / "mmdc")

    frozen_base = getattr(__import__("sys"), "_MEIPASS", None)
    if frozen_base:
        frozen_dir = Path(frozen_base)
        candidates.append(frozen_dir / "node_modules" / ".bin" / "mmdc.cmd")
        candidates.append(frozen_dir / "node_modules" / ".bin" / "mmdc")

    for command in ("mmdc", "mmdc.cmd", "mmdc.exe"):
        resolved = shutil.which(command)
        if resolved:
            return resolved

    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)

    node_executable = find_node_executable()
    if node_executable:
        cli_js_path = Path(node_executable).parent.parent / "mermaid" / "cli.js"
        if cli_js_path.is_file():
            return f"{node_executable} {cli_js_path}"

    return None


def find_mermaid_command(project_dir: Path) -> list[str] | None:
    node = find_node_executable()
    roots = [project_dir]
    frozen_base = getattr(__import__("sys"), "_MEIPASS", None)
    if frozen_base:
        roots.insert(0, Path(frozen_base))

    if node:
        for root in roots:
            cli_js = root / "node_modules" / "@mermaid-js" / "mermaid-cli" / "src" / "cli.js"
            if cli_js.is_file():
                return [node, str(cli_js)]

    cli = find_mermaid_cli(project_dir)
    if cli:
        return [cli]
    return None


def render_mermaid_blocks(
    blocks: Iterable[str],
    project_dir: Path,
    output_dir: Path | None = None,
    timeout_seconds: int = 60,
) -> list[MermaidRenderResult]:
    """تصيير كل مخطط بصورة منفصلة مع timeout وحذف مؤقت آمن."""
    command = find_mermaid_command(project_dir)
    block_list = list(blocks)
    if not command:
        return [
            MermaidRenderResult(index, code, error="Mermaid CLI أو Node.js غير متوفرين على الجهاز")
            for index, code in enumerate(block_list)
        ]

    if output_dir is None:
        output_dir = Path(tempfile.mkdtemp(prefix="md-to-docx-mermaid-output-"))
    else:
        output_dir.mkdir(parents=True, exist_ok=True)

    results: list[MermaidRenderResult] = []
    with tempfile.TemporaryDirectory(prefix="md-to-docx-mermaid-") as temp_dir:
        temp_path = Path(temp_dir)
        for index, code in enumerate(block_list):
            input_path = temp_path / f"diagram-{index}.mmd"
            generated_path = temp_path / f"diagram-{index}.png"
            try:
                input_path.write_text(code, encoding="utf-8")
                environment = os.environ.copy()
                edge_candidates = (
                    shutil.which("msedge"),
                    shutil.which("microsoft-edge"),
                    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
                )
                for edge_path in edge_candidates:
                    if edge_path and Path(edge_path).is_file():
                        environment["PUPPETEER_EXECUTABLE_PATH"] = str(edge_path)
                        break
                environment["PUPPETEER_SKIP_CHROME_DOWNLOAD"] = "true"
                subprocess.run(
                    command + ["-i", str(input_path), "-o", str(generated_path), "-b", "transparent", "-s", "3"],
                    check=True,
                    capture_output=True,
                    timeout=timeout_seconds,
                    cwd=str(project_dir),
                    shell=False,
                    env=environment,
                    **hidden_process_options(),
                )
                if not generated_path.is_file() or generated_path.stat().st_size == 0:
                    results.append(MermaidRenderResult(index, code, error="لم ينتج Mermaid ملف صورة صالحًا"))
                else:
                    persisted = output_dir / f"mermaid-{index}.png"
                    shutil.copy2(generated_path, persisted)
                    results.append(MermaidRenderResult(index, code, image_path=persisted))
            except subprocess.TimeoutExpired:
                results.append(MermaidRenderResult(index, code, error="انتهت مهلة تصيير مخطط Mermaid"))
            except subprocess.CalledProcessError as exc:
                stderr = exc.stderr.decode("utf-8", errors="replace") if isinstance(exc.stderr, bytes) else str(exc.stderr or "")
                stdout = exc.stdout.decode("utf-8", errors="replace") if isinstance(exc.stdout, bytes) else str(exc.stdout or "")
                combined = "\n".join(part for part in (stderr.strip(), stdout.strip()) if part)

                detail = "خطأ غير محدد من Mermaid CLI"
                for line in combined.splitlines():
                    lower = line.lower()
                    if "parse error" in lower:
                        detail = "صياغة Mermaid غير صحيحة: " + line.strip()
                        break
                    if "error:" in lower:
                        detail = line.strip()
                        break
                    if "failed to launch" in lower or "browser" in lower:
                        detail = line.strip()
                        break
                results.append(MermaidRenderResult(index, code, error=detail))
            except (OSError, ValueError) as exc:
                results.append(MermaidRenderResult(index, code, error=str(exc)))

    return results


def hidden_process_options() -> dict:
    if os.name != "nt":
        return {}

    startupinfo = subprocess.STARTUPINFO()
    startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    startupinfo.wShowWindow = subprocess.SW_HIDE
    return {
        "creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0),
        "startupinfo": startupinfo,
    }
