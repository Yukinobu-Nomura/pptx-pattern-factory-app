from __future__ import annotations

import json
from pathlib import Path

import streamlit as st

from pptx_pattern_factory.gemini_client import GeminiConfigError, generate_slide_plan_json, gemini_status_message
from pptx_pattern_factory.models import RenderSettings, load_slide_plan
from pptx_pattern_factory.presets import PresetStore, get_builtin_presets
from pptx_pattern_factory.prompting import build_generation_prompt, build_source_bundle, extract_text_from_upload, extract_json_from_text
from pptx_pattern_factory.renderer import render_presentation
from pptx_pattern_factory.validation import load_manifest, validate_slide_plan


PROJECT_ROOT = Path(__file__).resolve().parent
MANIFEST_PATH = PROJECT_ROOT / "assets" / "pattern-manifest.json"
PROMPT_PATH = PROJECT_ROOT / "prompts" / "system_prompt_pptx.md"
SAMPLE_PLAN_PATH = PROJECT_ROOT / "examples" / "sample_slide_plan.json"
OUTPUT_DIR = PROJECT_ROOT / "outputs"
PRESET_STORE = PresetStore(PROJECT_ROOT / ".data" / "presets.json")


DEFAULT_SETTINGS = RenderSettings().model_dump()


def load_sample_plan() -> str:
    return SAMPLE_PLAN_PATH.read_text(encoding="utf-8")


def ensure_state() -> None:
    if "slide_plan_json" not in st.session_state:
        st.session_state.slide_plan_json = load_sample_plan()
    if "render_settings" not in st.session_state:
        st.session_state.render_settings = DEFAULT_SETTINGS.copy()
    if "gemini_prompt" not in st.session_state:
        st.session_state.gemini_prompt = ""


def settings_form() -> RenderSettings:
    stored = st.session_state.render_settings
    with st.sidebar:
        st.header("Render Settings")
        builtin_presets = get_builtin_presets(PROJECT_ROOT)
        builtin_names = [""] + sorted(builtin_presets.keys())
        selected_builtin = st.selectbox("Built-in theme", builtin_names)
        if st.button("Apply built-in theme", use_container_width=True):
            if selected_builtin:
                st.session_state.render_settings = builtin_presets[selected_builtin]
                st.rerun()

        st.divider()
        primary_color = st.color_picker("Primary color", stored["primary_color"])
        secondary_color = st.color_picker("Secondary color", stored["secondary_color"])
        accent_color = st.color_picker("Accent color", stored["accent_color"])
        title_background_color = st.color_picker("Title background", stored["title_background_color"])
        section_background_color = st.color_picker("Section background", stored["section_background_color"])
        main_background_color = st.color_picker("Main background", stored["main_background_color"])
        closing_background_color = st.color_picker("Closing background", stored["closing_background_color"])
        title_text_color = st.color_picker("Title text color", stored["title_text_color"])
        title_subhead_color = st.color_picker("Title subhead color", stored["title_subhead_color"])
        footer_text_color = st.color_picker("Footer text color", stored["footer_text_color"])
        page_number_color = st.color_picker("Page number color", stored["page_number_color"])
        font_family = st.selectbox(
            "Font",
            ["Aptos", "Arial", "Calibri", "Noto Sans JP", "Yu Gothic"],
            index=["Aptos", "Arial", "Calibri", "Noto Sans JP", "Yu Gothic"].index(stored["font_family"])
            if stored["font_family"] in ["Aptos", "Arial", "Calibri", "Noto Sans JP", "Yu Gothic"]
            else 0,
        )
        footer_text = st.text_input("Footer text", stored["footer_text"])
        footer_bar_color = st.text_input("Footer bar color (optional)", stored.get("footer_bar_color") or "")
        show_title_underline = st.checkbox("Show title underline", stored["show_title_underline"])
        show_bottom_bar = st.checkbox("Show bottom bar", stored["show_bottom_bar"])
        show_date_on_cover = st.checkbox("Show date on cover", stored["show_date_on_cover"])
        header_logo_path = st.text_input("Header logo path", stored.get("header_logo_path") or "")
        closing_logo_path = st.text_input("Closing logo path", stored.get("closing_logo_path") or "")
        title_bg_path = st.text_input("Title background path", stored.get("title_bg_path") or "")
        section_bg_path = st.text_input("Section background path", stored.get("section_bg_path") or "")
        main_bg_path = st.text_input("Main background path", stored.get("main_bg_path") or "")
        closing_bg_path = st.text_input("Closing background path", stored.get("closing_bg_path") or "")
        base_template_path = st.text_input("Base PPTX template path", stored.get("base_template_path") or "")
        template_title_layout_index = st.number_input("Template title layout index", min_value=0, value=int(stored.get("template_title_layout_index", 2)))
        template_section_layout_index = st.number_input("Template section layout index", min_value=0, value=int(stored.get("template_section_layout_index", 10)))
        template_main_layout_index = st.number_input("Template main layout index", min_value=0, value=int(stored.get("template_main_layout_index", 16)))
        template_closing_layout_index = st.number_input("Template closing layout index", min_value=0, value=int(stored.get("template_closing_layout_index", 20)))
        template_canvas_layout_index = st.number_input("Template canvas layout index", min_value=0, value=int(stored.get("template_canvas_layout_index", 17)))

        settings = RenderSettings(
            theme_name=stored.get("theme_name", "custom"),
            base_template_path=base_template_path or None,
            template_title_layout_index=int(template_title_layout_index),
            template_section_layout_index=int(template_section_layout_index),
            template_main_layout_index=int(template_main_layout_index),
            template_closing_layout_index=int(template_closing_layout_index),
            template_canvas_layout_index=int(template_canvas_layout_index),
            primary_color=primary_color,
            secondary_color=secondary_color,
            accent_color=accent_color,
            title_background_color=title_background_color,
            section_background_color=section_background_color,
            main_background_color=main_background_color,
            closing_background_color=closing_background_color,
            title_text_color=title_text_color,
            title_subhead_color=title_subhead_color,
            font_family=font_family,
            footer_text=footer_text,
            footer_text_color=footer_text_color,
            page_number_color=page_number_color,
            footer_bar_color=footer_bar_color or None,
            show_title_underline=show_title_underline,
            show_bottom_bar=show_bottom_bar,
            show_date_on_cover=show_date_on_cover,
            header_logo_path=header_logo_path or None,
            closing_logo_path=closing_logo_path or None,
            title_bg_path=title_bg_path or None,
            section_bg_path=section_bg_path or None,
            main_bg_path=main_bg_path or None,
            closing_bg_path=closing_bg_path or None,
        )
        st.session_state.render_settings = settings.model_dump()

        st.divider()
        st.subheader("Presets")
        presets = PRESET_STORE.load()
        preset_names = [""] + sorted(presets.keys())
        selected_preset = st.selectbox("Saved preset", preset_names)
        if st.button("Load preset", use_container_width=True):
            if selected_preset and selected_preset in presets:
                st.session_state.render_settings = presets[selected_preset]
                st.rerun()
        preset_name = st.text_input("Preset name")
        if st.button("Save preset", use_container_width=True):
            if preset_name.strip():
                PRESET_STORE.save(preset_name.strip(), settings.model_dump())
                st.success(f"Saved preset: {preset_name.strip()}")
        if st.button("Delete preset", use_container_width=True):
            if selected_preset:
                PRESET_STORE.delete(selected_preset)
                st.success(f"Deleted preset: {selected_preset}")
                st.rerun()

    return settings


def prompt_tab() -> None:
    st.subheader("1. Gemini Prompt Builder")
    st.caption(gemini_status_message())
    uploaded_files = st.file_uploader(
        "Upload source files",
        accept_multiple_files=True,
        type=["txt", "md", "json", "html", "csv", "pptx", "pdf", "docx"],
    )
    audience = st.text_input("Audience", "役員・部門責任者")
    purpose = st.text_input("Purpose", "意思決定用の提案")
    slide_count = st.text_input("Desired slide count", "10-15")
    tone = st.text_input("Tone", "executive, concise")
    extra_context = st.text_area("Extra context", height=120)

    if st.button("Build Gemini prompt", type="primary", use_container_width=True):
        if not uploaded_files and not extra_context.strip():
            st.error("At least one file or extra context is required.")
            return

        source_items = []
        for uploaded_file in uploaded_files:
            try:
                text = extract_text_from_upload(uploaded_file.name, uploaded_file.getvalue())
                source_items.append((uploaded_file.name, text))
            except Exception as exc:  # surfaced to user
                st.error(f"Failed to read {uploaded_file.name}: {exc}")
                return

        source_bundle = build_source_bundle(source_items, extra_context)
        prompt_text = build_generation_prompt(
            source_bundle=source_bundle,
            audience=audience,
            purpose=purpose,
            slide_count=slide_count,
            tone=tone,
            system_prompt_path=PROMPT_PATH,
        )
        st.session_state.gemini_prompt = prompt_text

    if st.session_state.gemini_prompt:
        st.text_area("Prompt for Gemini", value=st.session_state.gemini_prompt, height=420)
        model_name = st.text_input("Gemini model", "gemini-2.5-flash")
        if st.button("Generate slide_plan with Gemini", use_container_width=True):
            try:
                json_text = generate_slide_plan_json(st.session_state.gemini_prompt, model=model_name)
                st.session_state.slide_plan_json = extract_json_from_text(json_text)
                st.success("Gemini response loaded into Slide Plan tab.")
            except GeminiConfigError as exc:
                st.error(str(exc))
            except Exception as exc:
                st.error(f"Gemini generation failed: {exc}")


def slide_plan_tab(manifest) -> None:
    st.subheader("2. Slide Plan JSON")
    json_text = st.text_area("slide_plan JSON", key="slide_plan_json", height=420)

    col1, col2 = st.columns(2)
    if col1.button("Validate JSON", use_container_width=True):
        try:
            plan = load_slide_plan(extract_json_from_text(json_text))
        except Exception as exc:
            st.error(str(exc))
            return

        errors = validate_slide_plan(plan, manifest)
        if errors:
            st.error("Validation failed")
            for error in errors:
                st.write(f"- {error}")
        else:
            st.success(f"Validation passed: {len(plan.slides)} slides")

    if col2.button("Load sample JSON", use_container_width=True):
        st.session_state.slide_plan_json = load_sample_plan()
        st.rerun()


def render_tab(manifest, settings: RenderSettings) -> None:
    st.subheader("3. Render PPTX")
    output_name = st.text_input("Output file name", "generated-deck.pptx")
    render_clicked = st.button("Render PPTX", type="primary", use_container_width=True)
    if not render_clicked:
        return

    try:
        plan = load_slide_plan(extract_json_from_text(st.session_state.slide_plan_json))
    except Exception as exc:
        st.error(str(exc))
        return

    errors = validate_slide_plan(plan, manifest)
    if errors:
        st.error("Validation failed")
        for error in errors:
            st.write(f"- {error}")
        return

    OUTPUT_DIR.mkdir(exist_ok=True)
    target_path = OUTPUT_DIR / output_name
    render_presentation(plan, settings=settings, output_path=target_path)
    st.success(f"Rendered: {target_path}")
    st.download_button(
        "Download PPTX",
        data=target_path.read_bytes(),
        file_name=target_path.name,
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


def main() -> None:
    st.set_page_config(page_title="PPTX Pattern Factory", layout="wide")
    ensure_state()
    manifest = load_manifest(MANIFEST_PATH)
    settings = settings_form()

    st.title("PPTX Pattern Factory")
    st.caption("Gemini creates the slide plan. Python validates and renders a fixed-layout PPTX.")

    tab1, tab2, tab3 = st.tabs(["Prompt", "Slide Plan", "Render"])
    with tab1:
        prompt_tab()
    with tab2:
        slide_plan_tab(manifest)
    with tab3:
        render_tab(manifest, settings)


if __name__ == "__main__":
    main()
