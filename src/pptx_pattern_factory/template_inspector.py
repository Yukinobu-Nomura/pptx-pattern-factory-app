from __future__ import annotations

import json
import re
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER


def inspect_template_pptx(path: Path) -> list[dict]:
    presentation = Presentation(str(path))
    slides: list[dict] = []
    for slide_number, slide in enumerate(presentation.slides, start=1):
        speaker_notes = _read_speaker_notes(slide)
        text_blocks = _extract_slide_text(slide.shapes)
        title = _detect_title(slide, text_blocks)
        inferred_pattern, rationale = _infer_pattern(slide, title, text_blocks, speaker_notes)
        slides.append(
            {
                "slide_number": slide_number,
                "title": title,
                "speaker_notes": speaker_notes,
                "inferred_pattern": inferred_pattern,
                "inference_rationale": rationale,
                "text_blocks": text_blocks,
            }
        )
    return slides


def format_inspection_report(path: Path, slides: list[dict]) -> str:
    lines = [
        f"# Template inspection: {path.name}",
        "",
        f"- source: `{path}`",
        f"- slides: {len(slides)}",
        "",
    ]
    for slide in slides:
        lines.extend(
            [
                f"## Slide {slide['slide_number']}: {slide['title'] or '(untitled)'}",
                "",
                f"- inferred_pattern: `{slide['inferred_pattern']}`",
                f"- rationale: {' / '.join(slide['inference_rationale'])}",
                "",
                "### Speaker notes",
                "",
                slide["speaker_notes"] or "(none)",
                "",
                "### Visible text",
                "",
            ]
        )
        if slide["text_blocks"]:
            lines.extend([f"- {text}" for text in slide["text_blocks"]])
        else:
            lines.append("- (no visible text)")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def inspection_as_json(path: Path, slides: list[dict]) -> str:
    payload = {"source": str(path), "slides": slides}
    return json.dumps(payload, ensure_ascii=False, indent=2) + "\n"


def _read_speaker_notes(slide) -> str:
    texts: list[str] = []
    for shape in slide.notes_slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        if not shape.is_placeholder:
            continue
        if shape.placeholder_format.type != PP_PLACEHOLDER.BODY:
            continue
        text = _normalize_text(shape.text_frame.text)
        if text:
            texts.append(text)
    return "\n".join(texts)


def _detect_title(slide, text_blocks: list[str]) -> str:
    title_shape = slide.shapes.title
    if title_shape is not None and getattr(title_shape, "has_text_frame", False):
        title = _normalize_text(title_shape.text_frame.text)
        if title:
            return title
    return text_blocks[0] if text_blocks else ""


def _extract_slide_text(shapes) -> list[str]:
    texts: list[str] = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            texts.extend(_extract_slide_text(shape.shapes))
            continue
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    text = _normalize_text(cell.text)
                    if text:
                        texts.append(text)
            continue
        if getattr(shape, "has_text_frame", False):
            text = _normalize_text(shape.text_frame.text)
            if text:
                texts.append(text)
    return _dedupe_preserve_order(texts)


def _infer_pattern(slide, title: str, text_blocks: list[str], speaker_notes: str) -> tuple[str, list[str]]:
    rationale: list[str] = []
    notes_lower = speaker_notes.lower()
    text_blob = "\n".join(text_blocks)
    text_lower = text_blob.lower()
    title_lower = title.lower()

    pattern_ids = [
        "issueResults",
        "flowChart",
        "headerCards",
        "processList",
        "imageText",
        "statsCompare",
        "barCompare",
        "bulletCards",
        "timeline",
        "section",
        "content",
        "agenda",
        "compare",
        "process",
        "diagram",
        "cycle",
        "cards",
        "table",
        "progress",
        "quote",
        "kpi",
        "faq",
        "triangle",
        "pyramid",
        "stepUp",
        "title",
        "closing",
    ]
    for pattern_id in pattern_ids:
        if pattern_id.lower() in notes_lower:
            rationale.append(f"speaker notes mention {pattern_id}")
            return pattern_id, rationale

    if "論点" in text_blob and "検討結果" in text_blob:
        rationale.append("visible text includes 論点 and 検討結果")
        return "issueResults", rationale

    if getattr(slide.shapes, "title", None) is not None and len(text_blocks) <= 2 and "thank" in title_lower:
        rationale.append("short closing-style title")
        return "closing", rationale

    if getattr(slide.shapes, "title", None) is not None and len(text_blocks) <= 2 and "agenda" in title_lower:
        rationale.append("title contains agenda")
        return "agenda", rationale

    if "faq" in title_lower or "q&a" in title_lower or "よくある質問" in title:
        rationale.append("title suggests FAQ")
        return "faq", rationale

    if _has_table(slide):
        rationale.append("table shape detected")
        return "table", rationale

    if "before" in text_lower and "after" in text_lower:
        rationale.append("visible text suggests comparison")
        return "compare", rationale

    if "vs" in text_lower or "比較" in title or "比較" in text_blob:
        rationale.append("visible text suggests comparison")
        return "compare", rationale

    if "timeline" in title_lower or "ロードマップ" in text_blob:
        rationale.append("timeline-style keywords detected")
        return "timeline", rationale

    if "kpi" in title_lower or "指標" in text_blob:
        rationale.append("kpi-style keywords detected")
        return "kpi", rationale

    if "section" in title_lower or re.fullmatch(r"\d+[\.\-]?\s+\S.*", title):
        rationale.append("title looks like a section divider")
        return "section", rationale

    rationale.append("fallback to generic content slide")
    return "content", rationale


def _has_table(slide) -> bool:
    return any(getattr(shape, "has_table", False) for shape in slide.shapes)


def _normalize_text(value: str) -> str:
    collapsed = re.sub(r"[ \t]+", " ", value.replace("\r", "\n"))
    collapsed = re.sub(r"\n{3,}", "\n\n", collapsed)
    return collapsed.strip()


def _dedupe_preserve_order(items: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for item in items:
        if item in seen:
            continue
        seen.add(item)
        result.append(item)
    return result
