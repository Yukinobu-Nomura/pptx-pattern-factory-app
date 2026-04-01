from __future__ import annotations

import subprocess
import tempfile
from pathlib import Path
from typing import Iterable


TEXT_EXTENSIONS = {".txt", ".md", ".json", ".html", ".csv", ".yaml", ".yml"}


def read_text_file(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix in TEXT_EXTENSIONS:
        for encoding in ("utf-8", "utf-8-sig", "cp932"):
            try:
                return path.read_text(encoding=encoding)
            except UnicodeDecodeError:
                continue
        raise RuntimeError(f"Could not decode text file: {path}")

    if suffix in {".pptx", ".pdf", ".docx", ".xlsx"}:
        command = ["python", "-m", "markitdown", str(path)]
        result = subprocess.run(command, capture_output=True, text=True, check=False)
        if result.returncode != 0:
            raise RuntimeError(
                f"markitdown failed for {path.name}. Install markitdown or provide text-like files. stderr={result.stderr.strip()}"
            )
        return result.stdout

    raise RuntimeError(f"Unsupported file type: {path.suffix}")


def extract_text_from_upload(filename: str, payload: bytes) -> str:
    with tempfile.TemporaryDirectory() as tmp_dir:
        path = Path(tmp_dir) / filename
        path.write_bytes(payload)
        return read_text_file(path)


def build_source_bundle(source_items: Iterable[tuple[str, str]], extra_context: str = "") -> str:
    blocks: list[str] = []
    for name, text in source_items:
        cleaned = text.strip()
        if cleaned:
            blocks.append(f"--- SOURCE: {name} ---\n{cleaned}")
    if extra_context.strip():
        blocks.append(f"--- EXTRA CONTEXT ---\n{extra_context.strip()}")
    return "\n\n".join(blocks)


def build_generation_prompt(
    *,
    source_bundle: str,
    audience: str,
    purpose: str,
    slide_count: str,
    tone: str,
    system_prompt_path: Path,
) -> str:
    system_prompt = system_prompt_path.read_text(encoding="utf-8").strip()
    user_brief = (
        "# USER BRIEF\n"
        f"- Audience: {audience}\n"
        f"- Purpose: {purpose}\n"
        f"- Desired slide count: {slide_count}\n"
        f"- Tone: {tone}\n\n"
        "# SOURCE MATERIALS\n"
        f"{source_bundle}"
    )
    return f"{system_prompt}\n\n{user_brief}"


def extract_json_from_text(raw_text: str) -> str:
    stripped = raw_text.strip()
    if stripped.startswith("```"):
        start = stripped.find("\n")
        end = stripped.rfind("```")
        if start != -1 and end != -1 and end > start:
            return stripped[start:end].strip()
    return stripped
