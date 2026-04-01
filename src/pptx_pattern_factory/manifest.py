from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from pydantic import BaseModel, ConfigDict, Field


class PatternSpec(BaseModel):
    model_config = ConfigDict(extra="allow")

    id: str
    required_fields: list[str] = Field(default_factory=list)
    optional_fields: list[str] = Field(default_factory=list)


class PatternManifest(BaseModel):
    model_config = ConfigDict(extra="allow")

    patterns: list[PatternSpec]

    def as_map(self) -> dict[str, PatternSpec]:
        return {pattern.id: pattern for pattern in self.patterns}


def load_manifest_file(path: Path) -> PatternManifest:
    data: Any = json.loads(path.read_text(encoding="utf-8"))
    return PatternManifest.model_validate(data)
