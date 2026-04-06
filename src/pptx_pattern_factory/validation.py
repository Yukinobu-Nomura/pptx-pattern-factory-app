from __future__ import annotations

from pathlib import Path
from typing import Any

from .manifest import PatternManifest, load_manifest_file
from .models import SlidePlan


def load_manifest(path: Path) -> PatternManifest:
    return load_manifest_file(path)


def _has_value(payload: dict[str, Any], field_name: str) -> bool:
    value = payload.get(field_name)
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    if isinstance(value, (list, dict)):
        return len(value) > 0
    return True


def _check_list_strings(errors: list[str], slide_index: int, field_name: str, items: list[Any], limit: int = 90) -> None:
    for idx, item in enumerate(items, start=1):
        if isinstance(item, str) and len(item) > limit:
            errors.append(f"Slide {slide_index} field '{field_name}[{idx}]' exceeds {limit} chars.")


def validate_slide_plan(plan: SlidePlan, manifest: PatternManifest) -> list[str]:
    errors: list[str] = []
    pattern_map = manifest.as_map()

    if not plan.slides:
        errors.append("slide_plan must contain at least one slide.")
        return errors

    for slide_index, slide in enumerate(plan.slides, start=1):
        payload = slide.model_dump()
        slide_type = slide.type
        if slide_type not in pattern_map:
            errors.append(f"Slide {slide_index} has unsupported type '{slide_type}'.")
            continue

        spec = pattern_map[slide_type]
        for field_name in spec.required_fields:
            if not _has_value(payload, field_name):
                errors.append(f"Slide {slide_index} ({slide_type}) is missing required field '{field_name}'.")

        if slide.title and len(slide.title) > 45:
            errors.append(f"Slide {slide_index} title is too long (>45 chars).")
        if slide.subhead and len(slide.subhead) > 60:
            errors.append(f"Slide {slide_index} subhead is too long (>60 chars).")
        if not slide.notes:
            errors.append(f"Slide {slide_index} ({slide_type}) must include notes.")

        if isinstance(payload.get("items"), list):
            _check_list_strings(errors, slide_index, "items", payload["items"])
        if isinstance(payload.get("points"), list):
            _check_list_strings(errors, slide_index, "points", payload["points"])
        if isinstance(payload.get("steps"), list):
            _check_list_strings(errors, slide_index, "steps", payload["steps"])
        if isinstance(payload.get("leftItems"), list):
            _check_list_strings(errors, slide_index, "leftItems", payload["leftItems"])
        if isinstance(payload.get("rightItems"), list):
            _check_list_strings(errors, slide_index, "rightItems", payload["rightItems"])
        if isinstance(payload.get("approvals"), list):
            _check_list_strings(errors, slide_index, "approvals", payload["approvals"], limit=140)
        if isinstance(payload.get("findings"), list):
            _check_list_strings(errors, slide_index, "findings", payload["findings"], limit=110)
        if isinstance(payload.get("track1Steps"), list):
            _check_list_strings(errors, slide_index, "track1Steps", payload["track1Steps"], limit=40)
        if isinstance(payload.get("track2Steps"), list):
            _check_list_strings(errors, slide_index, "track2Steps", payload["track2Steps"], limit=40)
        if slide_type == "issueResults":
            items = payload.get("items", [])
            if len(items) != 7:
                errors.append(f"Slide {slide_index} issueResults must contain exactly 7 items.")
            for item_idx, item in enumerate(items, start=1):
                if not isinstance(item, dict):
                    errors.append(f"Slide {slide_index} issueResults item {item_idx} must be an object.")
                    continue
                issue = str(item.get("issue", "")).strip()
                result = item.get("result")
                if not issue:
                    errors.append(f"Slide {slide_index} issueResults item {item_idx} is missing 'issue'.")
                elif len(issue) > 24:
                    errors.append(f"Slide {slide_index} issueResults item {item_idx} issue exceeds 24 chars.")
                if isinstance(result, list):
                    _check_list_strings(errors, slide_index, f"items[{item_idx}].result", result, limit=90)
                    joined_result = " ".join(str(part) for part in result)
                    if len(joined_result) > 180:
                        errors.append(f"Slide {slide_index} issueResults item {item_idx} result exceeds 180 chars.")
                else:
                    result_text = str(result or "").strip()
                    if not result_text:
                        errors.append(f"Slide {slide_index} issueResults item {item_idx} is missing 'result'.")
                    elif len(result_text) > 180:
                        errors.append(f"Slide {slide_index} issueResults item {item_idx} result exceeds 180 chars.")

        if slide_type == "agenda" and not payload.get("items"):
            errors.append(f"Slide {slide_index} agenda must include items.")
        if slide_type == "frontSummary":
            if len(payload.get("approvals", [])) != 3:
                errors.append(f"Slide {slide_index} frontSummary must contain exactly 3 approvals.")
            if len(payload.get("findings", [])) > 3:
                errors.append(f"Slide {slide_index} frontSummary supports up to 3 findings.")
        if slide_type == "projectOverview":
            for field_name in ["lead", "goalHeading", "goalBody", "methodHeading", "methodBody", "objectiveBody"]:
                value = str(payload.get(field_name, "")).strip()
                if not value:
                    continue
                if len(value) > 240:
                    errors.append(f"Slide {slide_index} {slide_type} field '{field_name}' exceeds 240 chars.")
        if slide_type == "projectApproach":
            if len(payload.get("track1Steps", [])) != 5:
                errors.append(f"Slide {slide_index} projectApproach track1Steps must contain exactly 5 items.")
            if len(payload.get("track2Steps", [])) != 5:
                errors.append(f"Slide {slide_index} projectApproach track2Steps must contain exactly 5 items.")
        if slide_type == "triangle" and len(payload.get("items", [])) != 3:
            errors.append(f"Slide {slide_index} triangle must contain exactly 3 items.")
        if slide_type == "cycle" and len(payload.get("items", [])) != 4:
            errors.append(f"Slide {slide_index} cycle must contain exactly 4 items.")
        if slide_type == "pyramid" and len(payload.get("levels", [])) not in {3, 4}:
            errors.append(f"Slide {slide_index} pyramid must contain 3 or 4 levels.")
        if slide_type == "faq" and len(payload.get("items", [])) > 4:
            errors.append(f"Slide {slide_index} faq supports up to 4 items.")
        if slide_type == "kpi" and len(payload.get("items", [])) > 4:
            errors.append(f"Slide {slide_index} kpi supports up to 4 items.")

    return errors
