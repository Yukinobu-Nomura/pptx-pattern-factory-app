from __future__ import annotations

from copy import deepcopy
import math
import re
import tempfile
import urllib.request
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .models import RenderSettings, SlidePlan


PROJECT_ROOT = Path(__file__).resolve().parents[2]
ISSUE_RESULTS_TEMPLATE_PATH = PROJECT_ROOT / "assets" / "templates" / "ronten-issue-template.pptx"
FRONT_SUMMARY_TEMPLATE_SLIDE_INDEX = 0
AGENDA_TEMPLATE_SLIDE_INDEX = 1
PROJECT_OVERVIEW_TEMPLATE_SLIDE_INDEX = 2
PROJECT_APPROACH_TEMPLATE_SLIDE_INDEX = 3
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def render_presentation(plan: SlidePlan, settings: RenderSettings, output_path: Path) -> Path:
    renderer = FixedPatternRenderer(settings)
    return renderer.render(plan, output_path)


class FixedPatternRenderer:
    def __init__(self, settings: RenderSettings) -> None:
        self.settings = settings
        self._temp_dir = Path(tempfile.mkdtemp(prefix="pptx-pattern-factory-"))
        self._template_presentations: dict[str, Presentation] = {}
        self._base_template_path = self._resolve_template_path(self.settings.base_template_path)

    def render(self, plan: SlidePlan, output_path: Path) -> Path:
        prs = self._create_presentation()

        body_page_no = 0
        for slide_spec in plan.slides:
            slide = prs.slides.add_slide(self._select_slide_layout(prs, slide_spec.type))
            if slide_spec.type not in {"title", "closing"}:
                body_page_no += 1
            self._render_slide(slide, slide_spec.model_dump(), body_page_no)
            if slide_spec.notes:
                slide.notes_slide.notes_text_frame.text = slide_spec.notes

        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(output_path))
        return output_path

    def _create_presentation(self) -> Presentation:
        if self._base_template_path is None:
            prs = Presentation()
            prs.slide_width = SLIDE_W
            prs.slide_height = SLIDE_H
            return prs

        prs = Presentation(str(self._base_template_path))
        self._remove_all_slides(prs)
        return prs

    def _select_slide_layout(self, prs: Presentation, slide_type: str):
        if self._base_template_path is None:
            return prs.slide_layouts[6]

        layout_index = self.settings.template_main_layout_index
        if slide_type == "title":
            layout_index = self.settings.template_title_layout_index
        elif slide_type == "section":
            layout_index = self.settings.template_section_layout_index
        elif slide_type == "closing":
            layout_index = self.settings.template_closing_layout_index
        elif slide_type in {"agenda", "frontSummary", "projectOverview", "projectApproach", "issueResults"}:
            layout_index = self.settings.template_canvas_layout_index

        if layout_index < 0 or layout_index >= len(prs.slide_layouts):
            raise ValueError(f"Template layout index out of range: {layout_index}")
        return prs.slide_layouts[layout_index]

    def _render_slide(self, slide, data: dict, page_no: int) -> None:
        slide_type = data["type"]
        if slide_type == "title":
            self._render_title(slide, data)
            return
        if slide_type == "frontSummary":
            self._render_front_summary(slide, data, page_no)
            return
        if slide_type == "section":
            self._render_section(slide, data, page_no)
            return
        if slide_type == "closing":
            self._render_closing(slide, data)
            return
        if slide_type == "agenda" and self._base_template_path is not None:
            self._render_template_agenda(slide, data, page_no)
            return
        if slide_type == "projectOverview":
            self._render_project_overview(slide, data, page_no)
            return
        if slide_type == "projectApproach":
            self._render_project_approach(slide, data, page_no)
            return
        if slide_type == "issueResults":
            self._render_issue_results(slide, data)
            return

        if self._base_template_path is not None:
            self._apply_template_chrome(slide, data.get("title", ""), page_no)
        else:
            self._apply_background(slide, self.settings.main_bg_path, self.settings.main_background_color)
            self._draw_header(slide, data.get("title", ""), data.get("subhead"))
            self._draw_footer(slide, page_no)

        handlers = {
            "content": self._render_content,
            "agenda": self._render_agenda,
            "compare": self._render_compare,
            "process": self._render_process,
            "processList": self._render_process_list,
            "timeline": self._render_timeline,
            "diagram": self._render_diagram,
            "cycle": self._render_cycle,
            "cards": self._render_cards,
            "headerCards": self._render_header_cards,
            "table": self._render_table,
            "progress": self._render_progress,
            "quote": self._render_quote,
            "kpi": self._render_kpi,
            "bulletCards": self._render_bullet_cards,
            "faq": self._render_faq,
            "statsCompare": self._render_stats_compare,
            "barCompare": self._render_bar_compare,
            "triangle": self._render_triangle,
            "pyramid": self._render_pyramid,
            "flowChart": self._render_flow_chart,
            "stepUp": self._render_step_up,
            "imageText": self._render_image_text,
        }
        handler = handlers.get(slide_type)
        if handler is None:
            raise ValueError(f"Unsupported slide type: {slide_type}")
        handler(slide, data)

    def _render_title(self, slide, data: dict) -> None:
        if self._base_template_path is not None:
            self._render_template_title(slide, data)
            return
        self._apply_background(slide, self.settings.title_bg_path, self.settings.title_background_color)
        self._add_logo(slide, self.settings.header_logo_path, Inches(0.6), Inches(0.5), Inches(1.2), Inches(0.8))
        self._add_textbox(
            slide,
            Inches(0.8),
            Inches(2.0),
            Inches(11.8),
            Inches(1.6),
            [data.get("title", "Untitled Presentation")],
            font_size=30,
            color=self.settings.title_text_color,
            bold=True,
            align=PP_ALIGN.LEFT,
        )
        if data.get("subhead"):
            self._add_textbox(
                slide,
                Inches(0.8),
                Inches(3.25),
                Inches(11.3),
                Inches(0.9),
                [data["subhead"]],
                font_size=18,
                color=self.settings.title_subhead_color,
            )
        if self.settings.show_date_on_cover:
            self._add_textbox(
                slide,
                Inches(0.8),
                Inches(6.2),
                Inches(3.2),
                Inches(0.5),
                [data.get("date", "2026.03.31")],
                font_size=14,
                color=self.settings.title_subhead_color,
            )

    def _render_section(self, slide, data: dict, page_no: int) -> None:
        if self._base_template_path is not None:
            self._render_template_section(slide, data, page_no)
            return
        self._apply_background(slide, self.settings.section_bg_path, self.settings.section_background_color)
        badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.8), Inches(1.4), Inches(1.1), Inches(1.1))
        badge.fill.solid()
        badge.fill.fore_color.rgb = self._rgb("FFFFFF")
        badge.line.fill.background()
        self._set_shape_text(badge, str(data.get("sectionNo", page_no or 1)), 22, self.settings.primary_color, bold=True, align=PP_ALIGN.CENTER)
        self._add_textbox(
            slide,
            Inches(0.8),
            Inches(2.8),
            Inches(10.8),
            Inches(1.1),
            [data.get("title", "Section")],
            font_size=28,
            color="FFFFFF",
            bold=True,
        )

    def _render_closing(self, slide, data: dict) -> None:
        if self._base_template_path is not None:
            self._render_template_closing(slide, data)
            return
        self._apply_background(slide, self.settings.closing_bg_path, self.settings.closing_background_color)
        self._add_logo(slide, self.settings.closing_logo_path or self.settings.header_logo_path, Inches(12.0), Inches(0.3), Inches(0.9), Inches(0.5))
        self._add_textbox(
            slide,
            Inches(0.8),
            Inches(2.3),
            Inches(11.8),
            Inches(1.2),
            [data.get("title", "Thank you")],
            font_size=28,
            color=self.settings.title_text_color,
            bold=True,
        )
        next_actions = data.get("next_actions") or data.get("items") or ["ご質問をお受けします"]
        self._add_textbox(
            slide,
            Inches(0.8),
            Inches(3.6),
            Inches(8.0),
            Inches(2.0),
            [f"• {str(item)}" for item in next_actions],
            font_size=16,
            color=self.settings.title_subhead_color,
        )
        if self.settings.footer_text:
            self._add_textbox(slide, Inches(0.3), Inches(7.0), Inches(10.8), Inches(0.2), [self.settings.footer_text], 10, self.settings.footer_text_color)

    def _render_front_summary(self, slide, data: dict, page_no: int) -> None:
        source_slide = self._load_base_template_slide(FRONT_SUMMARY_TEMPLATE_SLIDE_INDEX)
        self._clone_slide_shapes(source_slide, slide)

        main_shape = slide.shapes[0]
        paragraphs = main_shape.text_frame.paragraphs
        approvals = list(data.get("approvals", []))[:3]
        while len(approvals) < 3:
            approvals.append("")
        findings = list(data.get("findings", []))[:3]
        while len(findings) < 3:
            findings.append("")

        replacements = {
            0: str(data.get("metaLine1", "")),
            1: str(data.get("metaLine2", "")),
            2: str(data.get("title", "冒頭サマリー")),
            3: str(data.get("metaLine3", "")),
            4: str(data.get("conclusionLabel", "【結論】")),
            5: self._stringify_text(data.get("conclusion")),
            6: self._stringify_text(data.get("proof")),
            7: self._stringify_text(data.get("findingsIntro")),
            8: self._stringify_text(findings[0]),
            9: self._stringify_text(findings[1]),
            10: self._stringify_text(findings[2]),
            11: self._stringify_text(data.get("urgency")),
            12: "",
            13: str(data.get("decisionLabel", "【承認事項】")),
            14: self._stringify_text(data.get("decisionIntro", "本報告に基づき、以下3点の意思決定を要請する。")),
            15: self._stringify_text(approvals[0]),
            16: self._stringify_text(approvals[1]),
            17: self._stringify_text(approvals[2]),
            18: "",
            19: str(data.get("significanceLabel", "【本投資の戦略的意義】")),
            20: self._stringify_text(data.get("significance")),
        }
        for paragraph_index, text in replacements.items():
            if paragraph_index < len(paragraphs):
                self._set_paragraph_text(paragraphs[paragraph_index], text)

        self._set_placeholder_text(slide, PP_PLACEHOLDER.FOOTER, self.settings.footer_text or "Generated by PPTX Pattern Factory")
        self._set_placeholder_text(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(page_no))

    def _render_template_agenda(self, slide, data: dict, page_no: int) -> None:
        source_slide = self._load_base_template_slide(AGENDA_TEMPLATE_SLIDE_INDEX)
        self._clone_slide_shapes(source_slide, slide)

        body_shape = slide.shapes[0]
        title_shape = slide.shapes[1]
        self._replace_existing_shape_text(title_shape, data.get("title", "アジェンダ"))

        items = list(data.get("items", []))[:7]
        while len(items) < 7:
            items.append("")
        active_index = int(data.get("activeItemIndex", 1))

        paragraphs = body_shape.text_frame.paragraphs
        for paragraph_index in (0, 1):
            if paragraph_index < len(paragraphs):
                self._set_paragraph_text(paragraphs[paragraph_index], "")
        for offset, item_text in enumerate(items, start=2):
            if offset < len(paragraphs):
                self._set_paragraph_text(paragraphs[offset], item_text, bold=(offset - 1) == active_index)

        self._set_placeholder_text(slide, PP_PLACEHOLDER.FOOTER, self.settings.footer_text or "Generated by PPTX Pattern Factory")
        self._set_placeholder_text(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(page_no))

    def _render_project_overview(self, slide, data: dict, page_no: int) -> None:
        source_slide = self._load_base_template_slide(PROJECT_OVERVIEW_TEMPLATE_SLIDE_INDEX)
        self._clone_slide_shapes(source_slide, slide)

        self._replace_existing_shape_text(slide.shapes[0], self._stringify_text(data.get("lead")), fit=True)
        self._replace_existing_shape_text(slide.shapes[1], data.get("title", "プロジェクト概要"), bold=True)
        self._replace_existing_shape_text(slide.shapes[2], self._stringify_text(data.get("goalHeading")), bold=True, fit=True)
        self._replace_existing_shape_text(slide.shapes[3], self._stringify_text(data.get("goalBody")), fit=True)
        self._replace_existing_shape_text(slide.shapes[4], data.get("goalLabel", "Goal"), bold=True, align=PP_ALIGN.CENTER)
        self._replace_existing_shape_text(slide.shapes[5], self._stringify_text(data.get("methodHeading")), bold=True, fit=True)
        self._replace_existing_shape_text(slide.shapes[6], self._stringify_text(data.get("methodBody")), fit=True)
        self._replace_existing_shape_text(slide.shapes[7], data.get("methodLabel", "How\n- 実現手法 -"), bold=True, align=PP_ALIGN.CENTER)
        self._replace_existing_shape_text(slide.shapes[10], self._stringify_text(data.get("objectiveBody")), fit=True)
        self._replace_existing_shape_text(slide.shapes[11], data.get("objectiveLabel", "達成すべき戦略目標"), bold=True, align=PP_ALIGN.CENTER)

        self._set_placeholder_text(slide, PP_PLACEHOLDER.FOOTER, self.settings.footer_text or "Generated by PPTX Pattern Factory")
        self._set_placeholder_text(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(page_no))

    def _render_project_approach(self, slide, data: dict, page_no: int) -> None:
        source_slide = self._load_base_template_slide(PROJECT_APPROACH_TEMPLATE_SLIDE_INDEX)
        self._clone_slide_shapes(source_slide, slide)

        self._replace_existing_shape_text(slide.shapes[0], self._stringify_text(data.get("intro")), fit=True)
        self._replace_existing_shape_text(slide.shapes[1], data.get("title", "プロジェクトの進め方"), bold=True)
        self._replace_existing_shape_text(slide.shapes[2], self._stringify_text(data.get("track1Title")), bold=True, align=PP_ALIGN.CENTER)
        self._replace_existing_shape_text(slide.shapes[3], self._stringify_text(data.get("question1")), fit=True)
        self._replace_existing_shape_text(slide.shapes[4], self._stringify_text(data.get("track2Title")), bold=True, align=PP_ALIGN.CENTER)
        self._replace_existing_shape_text(slide.shapes[39], self._stringify_text(data.get("question2")), fit=True)

        track1_shapes = [7, 5, 10, 6, 23]
        track2_shapes = [25, 24, 28, 30, 31]
        for shape_index, step_text in zip(track1_shapes, data.get("track1Steps", [])):
            self._replace_existing_shape_text(slide.shapes[shape_index], self._stringify_text(step_text), fit=True, align=PP_ALIGN.CENTER)
        for shape_index, step_text in zip(track2_shapes, data.get("track2Steps", [])):
            self._replace_existing_shape_text(slide.shapes[shape_index], self._stringify_text(step_text), fit=True, align=PP_ALIGN.CENTER)

        track1_tag_slots = [
            [slide.shapes[13], slide.shapes[14], slide.shapes[15]],
            [slide.shapes[16], slide.shapes[17], slide.shapes[18]],
            [slide.shapes[19].shapes[0], slide.shapes[19].shapes[1], slide.shapes[20], slide.shapes[21], slide.shapes[22]],
            [],
            [],
        ]
        for slot_shapes, texts in zip(track1_tag_slots, data.get("track1StepTags", [])):
            self._replace_shape_list_texts(slot_shapes, texts)

        track2_tag_groups = [slide.shapes[34], slide.shapes[35], slide.shapes[36], slide.shapes[37], slide.shapes[38]]
        for group_shape, texts in zip(track2_tag_groups, data.get("track2StepTags", [])):
            self._replace_group_texts(group_shape, texts)

        self._set_placeholder_text(slide, PP_PLACEHOLDER.FOOTER, self.settings.footer_text or "Generated by PPTX Pattern Factory")
        self._set_placeholder_text(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(page_no))

    def _render_content(self, slide, data: dict) -> None:
        if data.get("twoColumn") and data.get("columns"):
            left, right = data["columns"]
            self._draw_panel(slide, Inches(0.7), Inches(1.7), Inches(5.7), Inches(4.8), title="Point A")
            self._draw_panel(slide, Inches(6.9), Inches(1.7), Inches(5.7), Inches(4.8), title="Point B")
            self._add_textbox(slide, Inches(1.0), Inches(2.15), Inches(5.0), Inches(4.0), [f"• {item}" for item in left], 15)
            self._add_textbox(slide, Inches(7.2), Inches(2.15), Inches(5.0), Inches(4.0), [f"• {item}" for item in right], 15)
            return

        points = data.get("points") or data.get("items") or []
        self._draw_panel(slide, Inches(0.8), Inches(1.7), Inches(11.8), Inches(4.8), title=data.get("key_message"))
        self._add_textbox(slide, Inches(1.1), Inches(2.2), Inches(11.1), Inches(3.9), [f"• {item}" for item in points], 16)

    def _render_agenda(self, slide, data: dict) -> None:
        items = data.get("items", [])
        columns = 2 if len(items) > 4 else 1
        for idx, item in enumerate(items, start=1):
            col = (idx - 1) % columns
            row = (idx - 1) // columns
            x = Inches(0.9 + col * 6.0)
            y = Inches(1.9 + row * 1.15)
            number = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, Inches(0.55), Inches(0.55))
            number.fill.solid()
            number.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
            number.line.fill.background()
            self._set_shape_text(number, str(idx), 14, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            self._add_textbox(slide, x + Inches(0.75), y - Inches(0.02), Inches(5.0), Inches(0.7), [item], 17, self.settings.accent_color)

    def _render_compare(self, slide, data: dict) -> None:
        left_title = data.get("leftTitle", "Left")
        right_title = data.get("rightTitle", "Right")
        self._draw_panel(slide, Inches(0.8), Inches(1.8), Inches(5.7), Inches(4.7), title=left_title, header_fill=self._shade(self.settings.primary_color, 0.75))
        self._draw_panel(slide, Inches(6.8), Inches(1.8), Inches(5.7), Inches(4.7), title=right_title, header_fill=self.settings.primary_color)
        self._add_textbox(slide, Inches(1.1), Inches(2.25), Inches(5.0), Inches(3.8), [f"• {item}" for item in data.get("leftItems", [])], 15)
        self._add_textbox(slide, Inches(7.1), Inches(2.25), Inches(5.0), Inches(3.8), [f"• {item}" for item in data.get("rightItems", [])], 15)

    def _render_process(self, slide, data: dict) -> None:
        steps = data.get("steps", [])
        if not steps:
            return
        width = 11.0 / max(1, len(steps))
        for idx, step in enumerate(steps):
            x = Inches(1.0 + idx * width)
            box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(2.3), Inches(width - 0.3), Inches(1.2))
            box.fill.solid()
            box.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.3 + idx * 0.08))
            box.line.fill.background()
            self._set_shape_text(box, step, 15, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            if idx < len(steps) - 1:
                connector = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    x + Inches(width - 0.2),
                    Inches(2.9),
                    x + Inches(width + 0.1),
                    Inches(2.9),
                )
                connector.line.color.rgb = self._rgb(self.settings.primary_color)
                connector.line.width = Pt(2.5)

    def _render_process_list(self, slide, data: dict) -> None:
        steps = data.get("steps", [])
        for idx, step in enumerate(steps, start=1):
            y = Inches(1.9 + (idx - 1) * 0.8)
            badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.0), y, Inches(0.45), Inches(0.45))
            badge.fill.solid()
            badge.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
            badge.line.fill.background()
            self._set_shape_text(badge, str(idx), 12, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            self._add_textbox(slide, Inches(1.65), y - Inches(0.02), Inches(10.5), Inches(0.55), [step], 16)

    def _render_timeline(self, slide, data: dict) -> None:
        milestones = data.get("milestones") or data.get("phases") or []
        if not milestones:
            return
        width = 11.0 / max(1, len(milestones))
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1.0), Inches(4.1), Inches(12.1), Inches(4.1))
        line.line.color.rgb = self._rgb(self.settings.primary_color)
        line.line.width = Pt(2)
        for idx, milestone in enumerate(milestones):
            x = Inches(1.0 + idx * width)
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.18), Inches(3.92), Inches(0.35), Inches(0.35))
            dot.fill.solid()
            dot.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
            dot.line.fill.background()
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(2.3), Inches(width - 0.35), Inches(1.2))
            card.fill.solid()
            card.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.25 + idx * 0.08))
            card.line.fill.background()
            title = milestone.get("label") or milestone.get("title") or f"Phase {idx+1}"
            date = milestone.get("date", "")
            text = title if not date else f"{title}\n{date}"
            self._set_shape_text(card, text, 14, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)

    def _render_diagram(self, slide, data: dict) -> None:
        lanes = data.get("lanes", [])
        for idx, lane in enumerate(lanes):
            y = Inches(1.8 + idx * 1.1)
            self._draw_panel(slide, Inches(0.9), y, Inches(11.7), Inches(0.9), title=lane.get("title", f"Lane {idx+1}"), header_fill=self._shade(self.settings.primary_color, 0.2))
            items = lane.get("items", [])
            self._add_textbox(slide, Inches(3.3), y + Inches(0.16), Inches(9.0), Inches(0.5), ["  |  ".join(items)], 13)

    def _render_cycle(self, slide, data: dict) -> None:
        items = data.get("items", [])
        center = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5.4), Inches(3.0), Inches(2.3), Inches(1.2))
        center.fill.solid()
        center.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
        center.line.fill.background()
        self._set_shape_text(center, data.get("centerText", "Cycle"), 18, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        positions = [(1.0, 1.8), (8.8, 1.8), (8.8, 4.8), (1.0, 4.8)]
        for item, (x, y) in zip(items, positions):
            box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(2.9), Inches(0.9))
            box.fill.solid()
            box.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.18))
            box.line.fill.background()
            label = item.get("label", "")
            sub = item.get("subLabel")
            text = label if not sub else f"{label}\n{sub}"
            self._set_shape_text(box, text, 14, self.settings.accent_color, bold=True, align=PP_ALIGN.CENTER)

    def _render_cards(self, slide, data: dict) -> None:
        items = data.get("items", [])
        columns = int(data.get("columns", 3 if len(items) >= 3 else 2))
        self._draw_cards(slide, items, columns, header=False)

    def _render_header_cards(self, slide, data: dict) -> None:
        items = data.get("items", [])
        columns = int(data.get("columns", 3 if len(items) >= 3 else 2))
        self._draw_cards(slide, items, columns, header=True)

    def _render_table(self, slide, data: dict) -> None:
        headers = data.get("headers", [])
        rows = data.get("rows", [])
        shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(0.8), Inches(1.8), Inches(11.8), Inches(4.8))
        table = shape.table
        for col_idx, header in enumerate(headers):
            cell = table.cell(0, col_idx)
            cell.text = str(header)
            cell.fill.solid()
            cell.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
            self._style_cell(cell, "FFFFFF", True)
        for row_idx, row in enumerate(rows, start=1):
            for col_idx, value in enumerate(row):
                cell = table.cell(row_idx, col_idx)
                cell.text = str(value)
                self._style_cell(cell, self.settings.accent_color, False)

    def _render_progress(self, slide, data: dict) -> None:
        items = data.get("items", [])
        for idx, item in enumerate(items):
            y = Inches(2.0 + idx * 1.0)
            label = item.get("label", "")
            percent = max(0, min(100, int(item.get("percent", 0))))
            self._add_textbox(slide, Inches(1.0), y, Inches(2.0), Inches(0.4), [label], 15, bold=True)
            bar_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.0), y + Inches(0.06), Inches(7.8), Inches(0.32))
            bar_bg.fill.solid()
            bar_bg.fill.fore_color.rgb = self._rgb("DDE7F7")
            bar_bg.line.fill.background()
            bar_fg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.0), y + Inches(0.06), Inches(7.8 * percent / 100), Inches(0.32))
            bar_fg.fill.solid()
            bar_fg.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
            bar_fg.line.fill.background()
            self._add_textbox(slide, Inches(11.05), y - Inches(0.05), Inches(1.0), Inches(0.45), [f"{percent}%"], 15, bold=True)

    def _render_quote(self, slide, data: dict) -> None:
        quote_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(2.0), Inches(11.1), Inches(2.4))
        quote_box.fill.solid()
        quote_box.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.1))
        quote_box.line.fill.background()
        self._set_shape_text(quote_box, f"“{data.get('text', data.get('quote', ''))}”", 23, self.settings.accent_color, bold=True, align=PP_ALIGN.CENTER)
        author = data.get("author") or data.get("attribution")
        if author:
            self._add_textbox(slide, Inches(8.5), Inches(4.7), Inches(3.0), Inches(0.4), [author], 14, self.settings.primary_color, bold=True, align=PP_ALIGN.RIGHT)

    def _render_kpi(self, slide, data: dict) -> None:
        items = data.get("items", [])
        columns = max(2, min(4, len(items) or int(data.get("columns", 2))))
        width = 11.2 / columns
        for idx, item in enumerate(items):
            x = Inches(1.0 + (idx % columns) * width)
            y = Inches(2.1 + (idx // columns) * 1.9)
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(width - 0.25), Inches(1.45))
            card.fill.solid()
            card.fill.fore_color.rgb = self._rgb("FFFFFF")
            card.line.color.rgb = self._rgb(self.settings.primary_color)
            label = item.get("label", "")
            value = item.get("value", "")
            change = item.get("change", "")
            self._add_textbox(slide, x + Inches(0.12), y + Inches(0.12), Inches(width - 0.5), Inches(0.3), [label], 12, self.settings.accent_color, bold=True)
            self._add_textbox(slide, x + Inches(0.12), y + Inches(0.45), Inches(width - 0.5), Inches(0.55), [value], 24, self.settings.primary_color, bold=True)
            self._add_textbox(slide, x + Inches(0.12), y + Inches(1.0), Inches(width - 0.5), Inches(0.28), [change], 12, self._trend_color(item.get("status")))

    def _render_bullet_cards(self, slide, data: dict) -> None:
        items = data.get("items", [])
        self._draw_cards(slide, items, columns=min(3, max(1, len(items))), header=True, bullet_desc=True)

    def _render_faq(self, slide, data: dict) -> None:
        items = data.get("items", [])
        for idx, item in enumerate(items):
            y = Inches(1.8 + idx * 1.15)
            q_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.9), y, Inches(11.6), Inches(0.95))
            q_box.fill.solid()
            q_box.fill.fore_color.rgb = self._rgb("FFFFFF")
            q_box.line.color.rgb = self._rgb(self.settings.primary_color)
            self._add_textbox(slide, Inches(1.1), y + Inches(0.08), Inches(5.1), Inches(0.25), [f"Q. {item.get('q', '')}"], 15, self.settings.primary_color, bold=True)
            self._add_textbox(slide, Inches(1.1), y + Inches(0.38), Inches(10.8), Inches(0.3), [f"A. {item.get('a', '')}"], 13)

    def _render_stats_compare(self, slide, data: dict) -> None:
        left_title = data.get("leftTitle", "Before")
        right_title = data.get("rightTitle", "After")
        self._add_textbox(slide, Inches(3.6), Inches(1.65), Inches(1.8), Inches(0.4), [left_title], 15, bold=True, align=PP_ALIGN.CENTER)
        self._add_textbox(slide, Inches(7.9), Inches(1.65), Inches(1.8), Inches(0.4), [right_title], 15, bold=True, align=PP_ALIGN.CENTER)
        stats = data.get("stats", [])
        for idx, stat in enumerate(stats):
            y = Inches(2.1 + idx * 0.8)
            self._add_textbox(slide, Inches(1.0), y, Inches(2.2), Inches(0.35), [stat.get("label", "")], 14, bold=True)
            self._add_textbox(slide, Inches(3.4), y, Inches(2.2), Inches(0.35), [stat.get("leftValue", "")], 16, self.settings.accent_color, bold=True, align=PP_ALIGN.CENTER)
            self._add_textbox(slide, Inches(7.7), y, Inches(2.2), Inches(0.35), [stat.get("rightValue", "")], 16, self.settings.primary_color, bold=True, align=PP_ALIGN.CENTER)
            self._add_textbox(slide, Inches(6.1), y, Inches(1.0), Inches(0.35), [self._trend_symbol(stat.get("trend"))], 16, self._trend_color(stat.get("trend")), bold=True, align=PP_ALIGN.CENTER)

    def _render_bar_compare(self, slide, data: dict) -> None:
        stats = data.get("stats", [])
        max_value = max((self._numeric_value(stat.get("leftValue")) for stat in stats), default=100)
        max_value = max(max_value, max((self._numeric_value(stat.get("rightValue")) for stat in stats), default=100), 1)
        for idx, stat in enumerate(stats):
            y = Inches(2.0 + idx * 1.0)
            label = stat.get("label", "")
            left_value = self._numeric_value(stat.get("leftValue"))
            right_value = self._numeric_value(stat.get("rightValue"))
            self._add_textbox(slide, Inches(0.9), y, Inches(1.9), Inches(0.35), [label], 13, bold=True)
            self._draw_bar(slide, Inches(3.0), y, left_value / max_value, self._shade(self.settings.primary_color, 0.65), stat.get("leftValue", ""))
            self._draw_bar(slide, Inches(7.1), y, right_value / max_value, self.settings.primary_color, stat.get("rightValue", ""))

    def _render_triangle(self, slide, data: dict) -> None:
        items = data.get("items", [])
        positions = [(5.0, 1.9), (2.2, 4.4), (7.8, 4.4)]
        for idx, item in enumerate(items):
            x, y = positions[idx]
            box = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(x), Inches(y), Inches(2.3), Inches(1.5))
            box.fill.solid()
            box.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.2 + idx * 0.15))
            box.line.fill.background()
            text = item.get("title", "")
            if item.get("desc"):
                text = f"{text}\n{item['desc']}"
            self._set_shape_text(box, text, 12, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)

    def _render_pyramid(self, slide, data: dict) -> None:
        levels = data.get("levels", [])
        widths = [3.2, 4.6, 6.0, 7.4][-len(levels):]
        for idx, (level, width) in enumerate(zip(levels, widths)):
            y = Inches(4.9 - idx * 0.85)
            x = Inches((13.333 - width) / 2)
            shape = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, x, y, Inches(width), Inches(0.65))
            shape.fill.solid()
            shape.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.15 + idx * 0.1))
            shape.line.fill.background()
            self._set_shape_text(shape, f"{level.get('title', '')} | {level.get('description', '')}", 12, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)

    def _render_flow_chart(self, slide, data: dict) -> None:
        flows = data.get("flows", [])
        rows = flows if flows else [{"steps": data.get("steps", [])}]
        for row_idx, flow in enumerate(rows):
            steps = flow.get("steps", [])
            width = 10.5 / max(1, len(steps))
            y = Inches(2.1 + row_idx * 1.8)
            for idx, step in enumerate(steps):
                x = Inches(1.0 + idx * width)
                shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(width - 0.25), Inches(0.8))
                shape.fill.solid()
                shape.fill.fore_color.rgb = self._rgb("FFFFFF")
                shape.line.color.rgb = self._rgb(self.settings.primary_color)
                self._set_shape_text(shape, step, 13, self.settings.accent_color, bold=True, align=PP_ALIGN.CENTER)
                if idx < len(steps) - 1:
                    connector = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x + Inches(width - 0.15), y + Inches(0.4), x + Inches(width + 0.05), y + Inches(0.4))
                    connector.line.color.rgb = self._rgb(self.settings.primary_color)
                    connector.line.width = Pt(2)

    def _render_step_up(self, slide, data: dict) -> None:
        items = data.get("items", [])
        for idx, item in enumerate(items):
            x = Inches(0.95 + idx * 2.25)
            y = Inches(4.9 - idx * 0.55)
            shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.0), Inches(1.2))
            shape.fill.solid()
            shape.fill.fore_color.rgb = self._rgb(self._shade(self.settings.primary_color, 0.45 - idx * 0.06))
            shape.line.fill.background()
            text = f"{item.get('title', '')}\n{item.get('desc', '')}"
            self._set_shape_text(shape, text, 12, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)

    def _render_image_text(self, slide, data: dict) -> None:
        position = data.get("imagePosition", "left")
        img_x = Inches(0.9 if position == "left" else 7.1)
        text_x = Inches(7.0 if position == "left" else 0.9)
        image_path = self._resolve_image_path(data.get("image"))
        if image_path:
            try:
                slide.shapes.add_picture(str(image_path), img_x, Inches(2.0), Inches(5.2), Inches(3.2))
            except Exception:
                self._draw_image_placeholder(slide, img_x, Inches(2.0), Inches(5.2), Inches(3.2))
        else:
            self._draw_image_placeholder(slide, img_x, Inches(2.0), Inches(5.2), Inches(3.2))
        if data.get("imageCaption"):
            self._add_textbox(slide, img_x, Inches(5.35), Inches(5.2), Inches(0.35), [data["imageCaption"]], 11)
        self._add_textbox(slide, text_x, Inches(2.1), Inches(5.2), Inches(3.2), [f"• {item}" for item in data.get("points", [])], 15)

    def _render_issue_results(self, slide, data: dict) -> None:
        source_slide = self._load_template_slide(ISSUE_RESULTS_TEMPLATE_PATH)
        self._clone_slide_shapes(source_slide, slide)

        outer_bg = slide.shapes[0]
        inner_panel = slide.shapes[1]
        issue_header_group = slide.shapes[2]
        result_header_group = slide.shapes[3]
        main_group = slide.shapes[4]
        title_shape = slide.shapes[5]
        summary_shape = slide.shapes[6]

        self._set_shape_fill(outer_bg, self._shade(self.settings.secondary_color, 0.2))
        self._set_shape_fill(inner_panel, "FFFFFF")
        self._set_shape_line(inner_panel, self._shade(self.settings.primary_color, 0.8))

        self._set_shape_fill(title_shape, self.settings.primary_color)
        self._set_shape_line(title_shape, self.settings.primary_color)
        self._replace_existing_shape_text(title_shape, data.get("title", "論点と検討結果"), color="FFFFFF", bold=True)

        self._set_shape_fill(summary_shape, self.settings.secondary_color)
        self._set_shape_line(summary_shape, None)
        self._replace_existing_shape_text(summary_shape, self._stringify_text(data.get("summary")), color=self.settings.accent_color, fit=True)

        issue_header_text = issue_header_group.shapes[0]
        issue_header_line = issue_header_group.shapes[1]
        result_header_text = result_header_group.shapes[0]
        result_header_line = result_header_group.shapes[1]
        self._replace_existing_shape_text(issue_header_text, data.get("issueHeader", "解くべき問い（論点）"), color=self.settings.primary_color, bold=True)
        self._replace_existing_shape_text(result_header_text, data.get("resultHeader", "検討結果"), color=self.settings.primary_color, bold=True)
        self._set_shape_line(issue_header_line, self.settings.primary_color)
        self._set_shape_line(result_header_line, self.settings.primary_color)

        central_question_shape = main_group.shapes[0]
        self._set_shape_fill(central_question_shape, self.settings.primary_color)
        self._set_shape_line(central_question_shape, self.settings.primary_color)
        self._replace_existing_shape_text(central_question_shape, self._stringify_text(data.get("centralQuestion")), color="FFFFFF", bold=True, fit=True)

        for idx, child in enumerate(list(main_group.shapes)[1:], start=1):
            if child.shape_type == MSO_SHAPE_TYPE.LINE:
                line_color = self.settings.primary_color if idx in {4, 5, 6, 7, 8, 18, 19, 20} else self._shade(self.settings.primary_color, 0.82)
                self._set_shape_line(child, line_color)

        row_groups = [main_group.shapes[row_idx] for row_idx in range(10, 17)]
        for row_index, (row_group, item) in enumerate(zip(row_groups, data.get("items", [])), start=1):
            result_shape = row_group.shapes[0]
            issue_shape = row_group.shapes[1]
            number_shape = row_group.shapes[2]

            self._set_shape_fill(result_shape, "FFFFFF")
            self._set_shape_line(result_shape, None)
            self._replace_existing_shape_text(result_shape, self._stringify_text(item.get("result")), color=self.settings.accent_color, fit=True)

            self._set_shape_fill(issue_shape, self._shade(self.settings.secondary_color, 0.55))
            self._set_shape_line(issue_shape, self.settings.primary_color)
            self._replace_existing_shape_text(issue_shape, self._stringify_text(item.get("issue")), color=self.settings.accent_color, bold=True, fit=True)

            self._set_shape_fill(number_shape, self.settings.primary_color)
            self._set_shape_line(number_shape, self.settings.primary_color)
            self._replace_existing_shape_text(number_shape, str(item.get("no", row_index)), color="FFFFFF", bold=True)

    def _draw_cards(self, slide, items, columns: int, header: bool, bullet_desc: bool = False) -> None:
        if not items:
            return
        columns = max(1, min(3, columns))
        width = 11.2 / columns
        for idx, item in enumerate(items):
            x = Inches(0.9 + (idx % columns) * width)
            y = Inches(1.95 + (idx // columns) * 2.0)
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(width - 0.25), Inches(1.65))
            card.fill.solid()
            card.fill.fore_color.rgb = self._rgb("FFFFFF")
            card.line.color.rgb = self._rgb(self.settings.primary_color)
            if isinstance(item, str):
                title = item
                desc = ""
            else:
                title = item.get("title", "")
                desc = item.get("desc") or item.get("body") or ""
            if header:
                header_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(width - 0.25), Inches(0.4))
                header_shape.fill.solid()
                header_shape.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
                header_shape.line.fill.background()
                self._set_shape_text(header_shape, title, 12, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)
                body_text = f"• {desc}" if bullet_desc and desc else desc
                self._add_textbox(slide, x + Inches(0.12), y + Inches(0.55), Inches(width - 0.5), Inches(0.9), [body_text], 12)
            else:
                self._add_textbox(slide, x + Inches(0.12), y + Inches(0.15), Inches(width - 0.5), Inches(0.32), [title], 13, self.settings.accent_color, bold=True)
                body_text = f"• {desc}" if bullet_desc and desc else desc
                self._add_textbox(slide, x + Inches(0.12), y + Inches(0.55), Inches(width - 0.5), Inches(0.85), [body_text], 12)

    def _draw_header(self, slide, title: str, subhead: str | None) -> None:
        self._add_textbox(slide, Inches(0.8), Inches(0.35), Inches(11.0), Inches(0.55), [title], 24, self.settings.accent_color, bold=True)
        self._add_logo(slide, self.settings.header_logo_path, Inches(12.0), Inches(0.3), Inches(0.9), Inches(0.5))
        if self.settings.show_title_underline:
            line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.95), Inches(2.4), Inches(0.05))
            line.fill.solid()
            line.fill.fore_color.rgb = self._rgb(self.settings.primary_color)
            line.line.fill.background()
        if subhead:
            self._add_textbox(slide, Inches(0.8), Inches(1.05), Inches(11.2), Inches(0.42), [subhead], 12)

    def _draw_footer(self, slide, page_no: int) -> None:
        if self.settings.show_bottom_bar:
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(7.1), Inches(13.333), Inches(0.4))
            bar.fill.solid()
            bar.fill.fore_color.rgb = self._rgb(self.settings.footer_bar_color or self._shade(self.settings.primary_color, 0.15))
            bar.line.fill.background()
        footer = self.settings.footer_text or "Generated by PPTX Pattern Factory"
        self._add_textbox(slide, Inches(0.3), Inches(7.0), Inches(10.8), Inches(0.2), [footer], 10, self.settings.footer_text_color)
        self._add_textbox(slide, Inches(12.7), Inches(7.0), Inches(0.25), Inches(0.2), [str(page_no)], 10, self.settings.page_number_color, align=PP_ALIGN.RIGHT)

    def _apply_template_chrome(self, slide, title: str, page_no: int) -> None:
        self._set_title_placeholder_text(slide, title)
        self._set_placeholder_text(slide, PP_PLACEHOLDER.FOOTER, self.settings.footer_text or "Generated by PPTX Pattern Factory")
        self._set_placeholder_text(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(page_no))

    def _render_template_title(self, slide, data: dict) -> None:
        self._set_title_placeholder_text(slide, data.get("title", "Untitled Presentation"))
        body_placeholders = self._find_body_placeholders(slide)
        values: list[str] = []
        if data.get("subhead"):
            values.append(str(data["subhead"]))
        if self.settings.show_date_on_cover:
            values.append(str(data.get("date", "2026.03.31")))

        if not body_placeholders or not values:
            return
        if len(body_placeholders) == 1:
            self._replace_existing_shape_text(body_placeholders[0], "\n".join(values), color=self.settings.title_subhead_color)
            return
        for placeholder, value in zip(body_placeholders, values):
            self._replace_existing_shape_text(placeholder, value, color=self.settings.title_subhead_color)

    def _render_template_section(self, slide, data: dict, page_no: int) -> None:
        self._set_title_placeholder_text(slide, data.get("title", "Section"))
        body_placeholders = self._find_body_placeholders(slide)
        if body_placeholders:
            self._replace_existing_shape_text(
                body_placeholders[0],
                str(data.get("sectionNo", page_no or 1)),
                color=self.settings.primary_color,
                bold=True,
                align=PP_ALIGN.CENTER,
            )
        self._set_placeholder_text(slide, PP_PLACEHOLDER.FOOTER, self.settings.footer_text or "Generated by PPTX Pattern Factory")
        self._set_placeholder_text(slide, PP_PLACEHOLDER.SLIDE_NUMBER, str(page_no))

    def _render_template_closing(self, slide, data: dict) -> None:
        self._add_textbox(
            slide,
            Inches(0.8),
            Inches(2.3),
            Inches(11.8),
            Inches(1.2),
            [data.get("title", "Thank you")],
            font_size=28,
            color=self.settings.accent_color,
            bold=True,
        )
        next_actions = data.get("next_actions") or data.get("items") or ["ご質問をお受けします"]
        self._add_textbox(
            slide,
            Inches(0.8),
            Inches(3.6),
            Inches(8.0),
            Inches(2.0),
            [f"• {str(item)}" for item in next_actions],
            font_size=16,
            color=self.settings.accent_color,
        )

    def _draw_panel(self, slide, x, y, w, h, title: str | None = None, header_fill: str | None = None) -> None:
        panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
        panel.fill.solid()
        panel.fill.fore_color.rgb = self._rgb("FFFFFF")
        panel.line.color.rgb = self._rgb(self.settings.primary_color)
        if title:
            header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, Inches(0.42))
            header.fill.solid()
            header.fill.fore_color.rgb = self._rgb(header_fill or self.settings.primary_color)
            header.line.fill.background()
            self._set_shape_text(header, title, 12, "FFFFFF", bold=True, align=PP_ALIGN.CENTER)

    def _draw_bar(self, slide, x, y, ratio: float, color: str, label: str) -> None:
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(2.8), Inches(0.28))
        bg.fill.solid()
        bg.fill.fore_color.rgb = self._rgb("DFE8F4")
        bg.line.fill.background()
        fg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(2.8 * max(0, min(1, ratio))), Inches(0.28))
        fg.fill.solid()
        fg.fill.fore_color.rgb = self._rgb(color)
        fg.line.fill.background()
        self._add_textbox(slide, x, y + Inches(0.32), Inches(2.8), Inches(0.25), [label], 11)

    def _draw_image_placeholder(self, slide, x, y, w, h) -> None:
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
        shape.fill.solid()
        shape.fill.fore_color.rgb = self._rgb("E5E7EB")
        shape.line.color.rgb = self._rgb("94A3B8")
        self._set_shape_text(shape, "IMAGE", 18, "475569", bold=True, align=PP_ALIGN.CENTER)

    def _add_textbox(self, slide, x, y, w, h, lines, font_size: int, color: str | None = None, bold: bool = False, align=PP_ALIGN.LEFT):
        textbox = slide.shapes.add_textbox(x, y, w, h)
        tf = textbox.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        for idx, line in enumerate(lines):
            paragraph = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            paragraph.alignment = align
            run = paragraph.add_run()
            run.text = str(line)
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.name = self.settings.font_family
            run.font.color.rgb = self._rgb(color or self.settings.accent_color)
        return textbox

    def _set_shape_text(self, shape, text: str, font_size: int, color: str, bold: bool = False, align=PP_ALIGN.LEFT) -> None:
        tf = shape.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.name = self.settings.font_family
        run.font.color.rgb = self._rgb(color)

    def _style_cell(self, cell, color: str, bold: bool) -> None:
        paragraph = cell.text_frame.paragraphs[0]
        if not paragraph.runs:
            paragraph.add_run()
        run = paragraph.runs[0]
        run.font.name = self.settings.font_family
        run.font.size = Pt(12)
        run.font.bold = bold
        run.font.color.rgb = self._rgb(color)

    def _load_template_slide(self, template_path: Path, slide_index: int = 0):
        key = str(template_path.resolve())
        if key not in self._template_presentations:
            self._template_presentations[key] = Presentation(str(template_path))
        return self._template_presentations[key].slides[slide_index]

    def _load_base_template_slide(self, slide_index: int):
        if self._base_template_path is None:
            raise ValueError("Base template slide requested without base_template_path.")
        return self._load_template_slide(self._base_template_path, slide_index)

    def _clone_slide_shapes(self, source_slide, target_slide) -> None:
        for shape in source_slide.shapes:
            target_slide.shapes._spTree.insert_element_before(deepcopy(shape.element), "p:extLst")

    def _remove_all_slides(self, prs: Presentation) -> None:
        for idx in range(len(prs.slides) - 1, -1, -1):
            relation_id = prs.slides._sldIdLst[idx].rId
            prs.part.drop_rel(relation_id)
            del prs.slides._sldIdLst[idx]

    def _set_title_placeholder_text(self, slide, text: str, color: str | None = None, bold: bool | None = None) -> None:
        title_shape = slide.shapes.title
        if title_shape is None:
            return
        self._replace_existing_shape_text(title_shape, text, color=color, bold=bold)

    def _set_placeholder_text(self, slide, placeholder_type, text: str) -> None:
        if not text:
            return
        for placeholder in slide.placeholders:
            if placeholder.placeholder_format.type == placeholder_type:
                self._replace_existing_shape_text(placeholder, text)
                return

    def _find_body_placeholders(self, slide) -> list:
        placeholders = []
        for placeholder in slide.placeholders:
            placeholder_type = placeholder.placeholder_format.type
            if placeholder_type in {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}:
                placeholders.append(placeholder)
        return placeholders

    def _set_paragraph_text(self, paragraph, text: str, bold: bool | None = None, color: str | None = None) -> None:
        if paragraph.runs:
            first_run = paragraph.runs[0]
        else:
            first_run = paragraph.add_run()
        first_run.text = text
        if bold is not None:
            first_run.font.bold = bold
        if color is not None:
            first_run.font.color.rgb = self._rgb(color)
        for run in paragraph.runs[1:]:
            run.text = ""

    def _replace_group_texts(self, group_shape, texts) -> None:
        children = [shape for shape in group_shape.shapes if getattr(shape, "has_text_frame", False)]
        self._replace_shape_list_texts(children, texts)

    def _replace_shape_list_texts(self, shapes, texts) -> None:
        values = [self._stringify_text(text) for text in texts]
        for shape, value in zip(shapes, values):
            self._replace_existing_shape_text(shape, value, fit=True, align=PP_ALIGN.CENTER)
        for shape in shapes[len(values):]:
            self._replace_existing_shape_text(shape, "", fit=True, align=PP_ALIGN.CENTER)

    def _resolve_template_path(self, value: str | None) -> Path | None:
        if not value:
            return None
        candidate = Path(value)
        if not candidate.exists():
            raise FileNotFoundError(f"Base PPTX template not found: {candidate}")
        return candidate

    def _replace_existing_shape_text(
        self,
        shape,
        text: str,
        color: str | None = None,
        bold: bool | None = None,
        align=None,
        fit: bool = False,
    ) -> None:
        tf = shape.text_frame
        first_paragraph = tf.paragraphs[0]
        first_run = first_paragraph.runs[0] if first_paragraph.runs else None
        font_size = first_run.font.size.pt if first_run and first_run.font.size else 12
        font_bold = bold if bold is not None else bool(first_run.font.bold) if first_run and first_run.font.bold is not None else False
        font_color = color or self._font_color(first_run) or self.settings.accent_color
        paragraph_align = align if align is not None else first_paragraph.alignment or PP_ALIGN.LEFT
        vertical_anchor = tf.vertical_anchor

        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = vertical_anchor
        paragraph = tf.paragraphs[0]
        paragraph.alignment = paragraph_align
        run = paragraph.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = font_bold
        run.font.name = self.settings.font_family
        run.font.color.rgb = self._rgb(font_color)

        if fit:
            try:
                tf.fit_text(font_family=self.settings.font_family, max_size=int(round(font_size)), bold=font_bold)
            except Exception:
                pass

    def _set_shape_fill(self, shape, color: str | None) -> None:
        if color is None:
            shape.fill.background()
            return
        shape.fill.solid()
        shape.fill.fore_color.rgb = self._rgb(color)

    def _set_shape_line(self, shape, color: str | None) -> None:
        if color is None:
            shape.line.fill.background()
            return
        shape.line.color.rgb = self._rgb(color)

    def _font_color(self, run) -> str | None:
        if run is None:
            return None
        try:
            if run.font.color.rgb is not None:
                return f"#{str(run.font.color.rgb)}"
        except Exception:
            return None
        return None

    def _stringify_text(self, value) -> str:
        if isinstance(value, list):
            return "\n".join(str(item) for item in value)
        return str(value or "")

    def _apply_background(self, slide, image_path: str | None, fallback_color: str) -> None:
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = self._rgb(fallback_color)
        resolved = self._resolve_image_path(image_path)
        if resolved:
            try:
                slide.shapes.add_picture(str(resolved), 0, 0, SLIDE_W, SLIDE_H)
            except Exception:
                pass

    def _add_logo(self, slide, image_path: str | None, x, y, w, h) -> None:
        resolved = self._resolve_image_path(image_path)
        if not resolved:
            return
        try:
            slide.shapes.add_picture(str(resolved), x, y, w, h)
        except Exception:
            return

    def _resolve_image_path(self, value: str | None) -> Path | None:
        if not value:
            return None
        if value.startswith("http://") or value.startswith("https://"):
            target = self._temp_dir / f"asset-{abs(hash(value))}.img"
            urllib.request.urlretrieve(value, target)
            return target
        candidate = Path(value)
        return candidate if candidate.exists() else None

    def _trend_symbol(self, trend: str | None) -> str:
        return {"up": "↑", "down": "↓", "neutral": "→"}.get(str(trend), "→")

    def _trend_color(self, trend: str | None) -> str:
        mapping = {
            "up": "#15803D",
            "good": "#15803D",
            "down": "#B91C1C",
            "bad": "#B91C1C",
            "neutral": self.settings.accent_color,
        }
        return mapping.get(str(trend), self.settings.accent_color)

    def _numeric_value(self, value) -> float:
        if value is None:
            return 0
        match = re.search(r"-?\d+(?:\.\d+)?", str(value).replace(",", ""))
        return float(match.group(0)) if match else 0

    def _shade(self, color: str, factor: float) -> str:
        base = color.lstrip("#")
        r = int(base[0:2], 16)
        g = int(base[2:4], 16)
        b = int(base[4:6], 16)
        blend = lambda c: int(c + (255 - c) * factor)
        return f"#{blend(r):02X}{blend(g):02X}{blend(b):02X}"

    def _rgb(self, color: str) -> RGBColor:
        return RGBColor.from_string(color.replace("#", "").upper())
