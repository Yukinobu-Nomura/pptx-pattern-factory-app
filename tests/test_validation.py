from pathlib import Path

from pptx_pattern_factory.models import load_slide_plan
from pptx_pattern_factory.validation import load_manifest, validate_slide_plan


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_sample_slide_plan_is_valid():
    manifest = load_manifest(PROJECT_ROOT / "assets" / "pattern-manifest.json")
    plan = load_slide_plan(PROJECT_ROOT / "examples" / "sample_slide_plan.json")
    errors = validate_slide_plan(plan, manifest)
    assert errors == []
