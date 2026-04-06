from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, model_validator


TYPE_ALIASES = {
    "cover": "title",
    "two-column": "compare",
    "image-left": "imageText",
    "image-right": "imageText",
}


class Slide(BaseModel):
    model_config = ConfigDict(extra="allow")

    type: str
    title: str | None = None
    subhead: str | None = None
    notes: str | None = None

    @model_validator(mode="before")
    @classmethod
    def normalize_type(cls, data: Any) -> Any:
        if isinstance(data, dict) and "type" in data:
            slide_type = str(data["type"]).strip()
            data["type"] = TYPE_ALIASES.get(slide_type, slide_type)

            if slide_type == "content" and "content" in data and "points" not in data and "items" not in data:
                data["points"] = data["content"]

            if slide_type in {"cards", "headerCards", "bulletCards"} and isinstance(data.get("items"), list):
                normalized_items = []
                for item in data["items"]:
                    if isinstance(item, dict):
                        clone = dict(item)
                        if "content" in clone and "desc" not in clone:
                            clone["desc"] = clone["content"]
                        if "body" in clone and "desc" not in clone:
                            clone["desc"] = clone["body"]
                        normalized_items.append(clone)
                    else:
                        normalized_items.append(item)
                data["items"] = normalized_items

            if slide_type == "kpi" and isinstance(data.get("items"), list):
                normalized_items = []
                for item in data["items"]:
                    if isinstance(item, dict):
                        clone = dict(item)
                        if "item" in clone and "label" not in clone:
                            clone["label"] = clone["item"]
                        if "unit" in clone and "change" not in clone:
                            clone["change"] = clone["unit"]
                        if "status" not in clone:
                            clone["status"] = "neutral"
                        normalized_items.append(clone)
                    else:
                        normalized_items.append(item)
                data["items"] = normalized_items

            if slide_type == "timeline" and isinstance(data.get("items"), list):
                if "milestones" not in data and "phases" not in data:
                    data["milestones"] = [
                        {
                            "label": item.get("title", item.get("label", "")),
                            "date": item.get("period", item.get("date", "")),
                        }
                        for item in data["items"]
                        if isinstance(item, dict)
                    ]
        return data


class SlidePlan(BaseModel):
    model_config = ConfigDict(extra="allow")

    title: str = "Untitled Presentation"
    audience: str | None = None
    purpose: str | None = None
    output_file: str = "generated-deck.pptx"
    slides: list[Slide] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def wrap_array_input(cls, data: Any) -> Any:
        if isinstance(data, list):
            return {"slides": data}
        return data


class RenderSettings(BaseModel):
    theme_name: str = "custom"
    base_template_path: str | None = None
    template_title_layout_index: int = 2
    template_section_layout_index: int = 10
    template_main_layout_index: int = 16
    template_closing_layout_index: int = 20
    template_canvas_layout_index: int = 17
    primary_color: str = "#1A73E8"
    secondary_color: str = "#EAF2FF"
    accent_color: str = "#0F172A"
    title_background_color: str = "#0F172A"
    section_background_color: str = "#1A73E8"
    main_background_color: str = "#EAF2FF"
    closing_background_color: str = "#0F172A"
    title_text_color: str = "#FFFFFF"
    title_subhead_color: str = "#E5E7EB"
    font_family: str = "Aptos"
    footer_text: str = ""
    footer_text_color: str = "#FFFFFF"
    page_number_color: str = "#FFFFFF"
    footer_bar_color: str | None = None
    show_title_underline: bool = True
    show_bottom_bar: bool = True
    show_date_on_cover: bool = True
    header_logo_path: str | None = None
    closing_logo_path: str | None = None
    title_bg_path: str | None = None
    section_bg_path: str | None = None
    main_bg_path: str | None = None
    closing_bg_path: str | None = None


def extract_json_payload(raw_text: str) -> str:
    text = raw_text.strip()
    if text.startswith("```"):
        match = re.search(r"```(?:json)?\s*(.*?)```", text, flags=re.DOTALL)
        if match:
            return match.group(1).strip()
    return text


def load_slide_plan(raw: str | bytes | Path | dict[str, Any] | list[Any]) -> SlidePlan:
    if isinstance(raw, Path):
        data = json.loads(extract_json_payload(raw.read_text(encoding="utf-8")))
        return SlidePlan.model_validate(data)
    if isinstance(raw, bytes):
        return SlidePlan.model_validate_json(raw)
    if isinstance(raw, str):
        return SlidePlan.model_validate_json(extract_json_payload(raw))
    return SlidePlan.model_validate(raw)
