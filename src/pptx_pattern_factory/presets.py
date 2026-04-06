from __future__ import annotations

import json
from pathlib import Path

from .models import RenderSettings


class PresetStore:
    def __init__(self, path: Path) -> None:
        self.path = path

    def load(self) -> dict[str, dict]:
        if not self.path.exists():
            return {}
        return json.loads(self.path.read_text(encoding="utf-8"))

    def save(self, name: str, settings: dict) -> None:
        data = self.load()
        data[name] = settings
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    def delete(self, name: str) -> None:
        data = self.load()
        if name in data:
            del data[name]
            self.path.parent.mkdir(parents=True, exist_ok=True)
            self.path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def get_builtin_presets(project_root: Path) -> dict[str, dict]:
    theme_dir = project_root / "assets" / "themes"
    branding_dir = project_root / "assets" / "branding"
    template_dir = project_root / "assets" / "templates"
    presets: dict[str, dict] = {}

    for theme_path in sorted(theme_dir.glob("*.json")):
        raw = json.loads(theme_path.read_text(encoding="utf-8"))
        name = raw.pop("name", theme_path.stem)

        header_logo_asset = raw.pop("header_logo_asset", None)
        closing_logo_asset = raw.pop("closing_logo_asset", None)
        base_template_asset = raw.pop("base_template_asset", None)
        if header_logo_asset:
            raw["header_logo_path"] = str(branding_dir / header_logo_asset)
        if closing_logo_asset:
            raw["closing_logo_path"] = str(branding_dir / closing_logo_asset)
        if base_template_asset:
            raw["base_template_path"] = str(template_dir / base_template_asset)

        presets[name] = RenderSettings.model_validate(raw).model_dump()

    return presets
