from __future__ import annotations

import argparse
import json
from pathlib import Path

from .gemini_client import generate_slide_plan_json
from .models import RenderSettings, load_slide_plan
from .prompting import build_generation_prompt, build_source_bundle, read_text_file
from .renderer import render_presentation
from .template_inspector import format_inspection_report, inspect_template_pptx, inspection_as_json
from .validation import load_manifest, validate_slide_plan


PROJECT_ROOT = Path(__file__).resolve().parents[2]
MANIFEST_PATH = PROJECT_ROOT / "assets" / "pattern-manifest.json"
PROMPT_PATH = PROJECT_ROOT / "prompts" / "system_prompt_pptx.md"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="pptx-pattern-factory")
    subparsers = parser.add_subparsers(dest="command", required=True)

    prompt_parser = subparsers.add_parser("build-prompt")
    prompt_parser.add_argument("--input", nargs="+", required=True)
    prompt_parser.add_argument("--output", required=True)
    prompt_parser.add_argument("--audience", default="役員・部門責任者")
    prompt_parser.add_argument("--purpose", default="意思決定用の提案")
    prompt_parser.add_argument("--slide-count", default="10-15")
    prompt_parser.add_argument("--tone", default="executive, concise")
    prompt_parser.add_argument("--extra-context", default="")

    generate_parser = subparsers.add_parser("generate")
    generate_parser.add_argument("prompt_file")
    generate_parser.add_argument("output")
    generate_parser.add_argument("--model", default="gemini-2.5-flash")

    validate_parser = subparsers.add_parser("validate")
    validate_parser.add_argument("slide_plan")

    render_parser = subparsers.add_parser("render")
    render_parser.add_argument("slide_plan")
    render_parser.add_argument("output")
    render_parser.add_argument("--settings")

    inspect_template_parser = subparsers.add_parser("inspect-template")
    inspect_template_parser.add_argument("pptx_path")
    inspect_template_parser.add_argument("--output")
    inspect_template_parser.add_argument("--format", choices=["markdown", "json"], default="markdown")

    return parser


def command_build_prompt(args) -> int:
    source_items = [(Path(path).name, read_text_file(Path(path))) for path in args.input]
    bundle = build_source_bundle(source_items, args.extra_context)
    prompt = build_generation_prompt(
        source_bundle=bundle,
        audience=args.audience,
        purpose=args.purpose,
        slide_count=args.slide_count,
        tone=args.tone,
        system_prompt_path=PROMPT_PATH,
    )
    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(prompt, encoding="utf-8")
    print(output_path)
    return 0


def command_validate(args) -> int:
    manifest = load_manifest(MANIFEST_PATH)
    plan = load_slide_plan(Path(args.slide_plan))
    errors = validate_slide_plan(plan, manifest)
    if errors:
        print("Validation failed:")
        for error in errors:
            print(f"- {error}")
        return 1
    print(f"Validation passed: {len(plan.slides)} slides")
    return 0


def command_generate(args) -> int:
    prompt_text = Path(args.prompt_file).read_text(encoding="utf-8")
    json_text = generate_slide_plan_json(prompt_text, model=args.model)
    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json_text, encoding="utf-8")
    print(output_path)
    return 0


def command_render(args) -> int:
    manifest = load_manifest(MANIFEST_PATH)
    plan = load_slide_plan(Path(args.slide_plan))
    errors = validate_slide_plan(plan, manifest)
    if errors:
        print("Validation failed:")
        for error in errors:
            print(f"- {error}")
        return 1

    settings = RenderSettings()
    if args.settings:
        settings = RenderSettings.model_validate(json.loads(Path(args.settings).read_text(encoding="utf-8")))
    output_path = Path(args.output)
    render_presentation(plan, settings, output_path)
    print(output_path)
    return 0


def command_inspect_template(args) -> int:
    pptx_path = Path(args.pptx_path)
    slides = inspect_template_pptx(pptx_path)
    if args.format == "json":
        report = inspection_as_json(pptx_path, slides)
    else:
        report = format_inspection_report(pptx_path, slides)

    if args.output:
        output_path = Path(args.output)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(report, encoding="utf-8")
        print(output_path)
        return 0

    print(report, end="")
    return 0


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    if args.command == "build-prompt":
        return command_build_prompt(args)
    if args.command == "generate":
        return command_generate(args)
    if args.command == "validate":
        return command_validate(args)
    if args.command == "render":
        return command_render(args)
    if args.command == "inspect-template":
        return command_inspect_template(args)
    parser.error(f"Unknown command: {args.command}")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
