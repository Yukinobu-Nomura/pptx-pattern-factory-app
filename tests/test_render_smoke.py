from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from pptx_pattern_factory.models import RenderSettings, load_slide_plan
from pptx_pattern_factory.presets import get_builtin_presets
from pptx_pattern_factory.renderer import render_presentation


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def _collect_texts(shapes):
    texts = []
    for shape in shapes:
        if getattr(shape, "has_text_frame", False):
            text = shape.text_frame.text.strip()
            if text:
                texts.append(text)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            texts.extend(_collect_texts(shape.shapes))
    return texts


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
    assert len(prs.slide_layouts) == 56
    assert len(prs.slide_masters) == 1
    assert prs.slides[0].slide_layout.name == "Cover, plain"
    assert prs.slides[1].slide_layout.name == "白紙"
    assert prs.slides[2].slide_layout.name == "divider (with section number)"
    assert prs.slides[-1].slide_layout.name == "End slide"


def test_render_issue_results_template_deck(tmp_path):
    plan = load_slide_plan(PROJECT_ROOT / "examples" / "issue_results_slide_plan.json")
    settings = RenderSettings.model_validate(get_builtin_presets(PROJECT_ROOT)["IBM Japan 2025"])
    output = tmp_path / "issue-results-output.pptx"
    render_presentation(plan, settings, output)
    assert output.exists()
    prs = Presentation(str(output))
    assert len(prs.slides) == 1
    assert prs.slides[0].slide_layout.name == "白紙"
    slide_texts = _collect_texts(prs.slides[0].shapes)
    assert "論点と検討結果" in slide_texts
    assert "市場規模は十分か" in slide_texts


def test_render_first_four_template_deck(tmp_path):
    plan = load_slide_plan(PROJECT_ROOT / "examples" / "template_first_four_slide_plan.json")
    settings = RenderSettings.model_validate(get_builtin_presets(PROJECT_ROOT)["IBM Japan 2025"])
    output = tmp_path / "template-first-four-output.pptx"
    render_presentation(plan, settings, output)
    assert output.exists()
    prs = Presentation(str(output))
    assert len(prs.slides) == 4
    assert prs.slides[0].slide_layout.name == "白紙"
    assert prs.slides[1].slide_layout.name == "白紙"
    assert prs.slides[2].slide_layout.name == "白紙"
    assert prs.slides[3].slide_layout.name == "白紙"

    slide_1_texts = _collect_texts(prs.slides[0].shapes)
    assert any("プロジェクトの要点" in text for text in slide_1_texts)
    assert any("全社展開の着手承認と、優先領域から開始する実行プランの承認" in text for text in slide_1_texts)

    slide_3_texts = _collect_texts(prs.slides[2].shapes)
    assert "本プロジェクトの概要" in slide_3_texts
    assert "AI Driven BPR" in slide_3_texts

    slide_4_texts = _collect_texts(prs.slides[3].shapes)
    assert "プロジェクトの進め方" in slide_4_texts
    assert "PoC開発 ③" in slide_4_texts
