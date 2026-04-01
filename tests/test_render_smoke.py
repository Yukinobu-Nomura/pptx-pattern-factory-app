from pathlib import Path

from pptx import Presentation

from pptx_pattern_factory.models import RenderSettings, load_slide_plan
from pptx_pattern_factory.presets import get_builtin_presets
from pptx_pattern_factory.renderer import render_presentation


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_render_sample_deck(tmp_path):
    plan = load_slide_plan(PROJECT_ROOT / "examples" / "sample_slide_plan.json")
    output = tmp_path / "sample-output.pptx"
    render_presentation(plan, RenderSettings(), output)
    assert output.exists()
    prs = Presentation(str(output))
    assert len(prs.slides) == len(plan.slides)


def test_render_ibm_theme_sample_deck(tmp_path):
    plan = load_slide_plan(PROJECT_ROOT / "examples" / "sample_slide_plan.json")
    settings = RenderSettings.model_validate(get_builtin_presets(PROJECT_ROOT)["IBM Japan 2025"])
    output = tmp_path / "sample-output-ibm.pptx"
    render_presentation(plan, settings, output)
    assert output.exists()
    prs = Presentation(str(output))
    assert len(prs.slides) == len(plan.slides)


def test_render_issue_results_template_deck(tmp_path):
    plan = load_slide_plan(PROJECT_ROOT / "examples" / "issue_results_slide_plan.json")
    settings = RenderSettings.model_validate(get_builtin_presets(PROJECT_ROOT)["IBM Japan 2025"])
    output = tmp_path / "issue-results-output.pptx"
    render_presentation(plan, settings, output)
    assert output.exists()
    prs = Presentation(str(output))
    assert len(prs.slides) == 1
    assert prs.slides[0].shapes[5].text == "論点と検討結果"
    main_group = prs.slides[0].shapes[4]
    assert main_group.shapes[10].shapes[1].text == "市場規模は十分か"
