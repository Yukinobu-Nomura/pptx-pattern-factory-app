from pathlib import Path

from pptx import Presentation

from pptx_pattern_factory.template_inspector import format_inspection_report, inspect_template_pptx


def _build_sample_pptx(path: Path, *, title: str, body_lines: list[str], notes: str) -> None:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    slide.shapes.title.text = title
    slide.placeholders[1].text = "\n".join(body_lines)
    slide.notes_slide.notes_text_frame.text = notes
    presentation.save(str(path))


def test_inspect_template_reads_speaker_notes(tmp_path):
    pptx_path = tmp_path / "sample-template.pptx"
    _build_sample_pptx(
        pptx_path,
        title="テンプレ追加案",
        body_lines=["このスライドは論点と検討結果を並べる", "右に結論を置く"],
        notes="issueResults に追加したい。",
    )

    slides = inspect_template_pptx(pptx_path)

    assert len(slides) == 1
    assert slides[0]["title"] == "テンプレ追加案"
    assert slides[0]["speaker_notes"] == "issueResults に追加したい。"
    assert slides[0]["inferred_pattern"] == "issueResults"


def test_inspect_template_falls_back_to_visible_text(tmp_path):
    pptx_path = tmp_path / "sample-content-template.pptx"
    _build_sample_pptx(
        pptx_path,
        title="導入メリット",
        body_lines=["現場の負荷を下げる", "運用の標準化を進める"],
        notes="",
    )

    slides = inspect_template_pptx(pptx_path)
    report = format_inspection_report(pptx_path, slides)

    assert slides[0]["speaker_notes"] == ""
    assert slides[0]["inferred_pattern"] == "content"
    assert "fallback to generic content slide" in report
