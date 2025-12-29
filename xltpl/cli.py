import argparse
import sys
from pathlib import Path

try:
    import tomllib  # Python 3.11+
except ImportError:  # pragma: no cover
    import tomli as tomllib  # type: ignore

from jinja2 import Template
import shutil
import glob
import os

from .writer import BookWriter
from .writerx import BookWriter as BookWriterx


def load_toml(toml_path: Path):
    with toml_path.open("rb") as f:
        return tomllib.load(f)


def choose_writer(template_path: Path, highlight: bool, highlight_color: str | None):
    ext = template_path.suffix.lower()
    # Treat macro-enabled and template xlsx as xlsx family
    xlsx_family = {".xlsx", ".xlsm", ".xltx", ".xltm"}
    if ext in xlsx_family:
        return BookWriterx(str(template_path), highlight=highlight, highlight_color=highlight_color)
    # Fallback to legacy .xls writer
    return BookWriter(str(template_path), highlight=highlight, highlight_color=highlight_color)


def _render_excel_job(template_str: str, outputs: list[dict], toml_dir: Path, template_context: dict, payloads: list[dict]):
    # Render template path with Jinja2
    if "{{" in template_str or "{%" in template_str:
        template_str = Template(template_str).render(template_context)
    template = (toml_dir / template_str).resolve()
    if not template.exists():
        raise SystemExit(f"Template file not found: {template}")

    for output_config in outputs:
        output_path_str = output_config.get("path")
        if not output_path_str:
            raise SystemExit("Each output entry must have 'path' field")
        if "{{" in output_path_str or "{%" in output_path_str:
            output_path_str = Template(output_path_str).render(template_context)
        output = (toml_dir / output_path_str).resolve()
        highlight = output_config.get("highlight", False)
        highlight_color = output_config.get("highlight_color")
        writer = choose_writer(template, highlight=highlight, highlight_color=highlight_color)
        writer.render_book(payloads)
        writer.save(str(output))
        print(f"Rendered: {output}")


def _glob_base(path_pattern: str) -> str:
    # Return the non-glob base directory of a glob pattern
    parts = Path(path_pattern).parts
    base_parts = []
    for p in parts:
        if any(ch in p for ch in ["*", "?", "[", "]", "{", "}"]):
            break
        base_parts.append(p)
    return str(Path(*base_parts)) if base_parts else ""


def _run_copy_job(job: dict, toml_dir: Path, template_context: dict):
    source = job.get("source")
    dest_dir_str = job.get("dest_dir")
    if not source or not dest_dir_str:
        raise SystemExit("copy task requires 'source' and 'dest_dir'")
    # Render with Jinja2
    if "{{" in source or "{%" in source:
        source = Template(source).render(template_context)
    if "{{" in dest_dir_str or "{%" in dest_dir_str:
        dest_dir_str = Template(dest_dir_str).render(template_context)
    # Resolve paths
    source_pattern = str((toml_dir / source).resolve())
    dest_dir = (toml_dir / dest_dir_str).resolve()
    dest_dir.mkdir(parents=True, exist_ok=True)
    preserve_tree = bool(job.get("preserve_tree", False))
    overwrite = bool(job.get("overwrite", True))

    base = _glob_base(source_pattern)
    matched = glob.glob(source_pattern, recursive=True)
    for src in matched:
        src_path = Path(src)
        if preserve_tree and base:
            rel = os.path.relpath(src, base)
            target = dest_dir / rel
            target.parent.mkdir(parents=True, exist_ok=True)
        else:
            target = dest_dir / src_path.name
        if target.exists() and not overwrite:
            continue
        shutil.copy2(src_path, target)
        print(f"Copied: {src_path} -> {target}")


def render_from_toml_new_format(toml_path: Path):
    """Render from TOML supporting [[xltpl_tasks]] or [xltpl_input]/[[xltpl_output]]."""
    data = load_toml(toml_path)

    # Variables context
    payloads = data.get("variables") or data.get("payloads") or data.get("payload")
    if payloads is None:
        raise SystemExit("TOML must contain [variables] or [[payloads]]")
    if isinstance(payloads, dict):
        payloads = [payloads]
    if not isinstance(payloads, list):
        raise SystemExit("variables/payloads must be a dict or list of dicts")
    template_context = payloads[0] if payloads else {}
    toml_dir = toml_path.parent

    # Prefer tasks if present
    tasks = data.get("xltpl_tasks")
    if tasks:
        if not isinstance(tasks, list):
            raise SystemExit("[[xltpl_tasks]] must be a list")
        for task in tasks:
            task_type = task.get("type", "excel")
            if task_type == "excel":
                template_str = task.get("template")
                outputs = task.get("outputs") or task.get("xltpl_output")
                if not template_str or not outputs:
                    raise SystemExit("excel task requires 'template' and 'outputs'")
                if not isinstance(outputs, list):
                    raise SystemExit("excel task 'outputs' must be a list")
                _render_excel_job(template_str, outputs, toml_dir, template_context, payloads)
            elif task_type == "copy":
                _run_copy_job(task, toml_dir, template_context)
            else:
                raise SystemExit(f"Unknown task type: {task_type}")
        return

    # Fallback to single excel job using [xltpl_input] + [[xltpl_output]]
    xltpl_input = data.get("xltpl_input")
    if not xltpl_input:
        raise SystemExit("TOML must contain [xltpl_input] or [[xltpl_tasks]]")
    template_str = xltpl_input.get("template")
    outputs = data.get("xltpl_output")
    if not template_str or not outputs:
        raise SystemExit("Config requires template and outputs")
    if not isinstance(outputs, list):
        raise SystemExit("'xltpl_output' must be a list")
    _render_excel_job(template_str, outputs, toml_dir, template_context, payloads)


def render_from_toml_legacy(template: Path, toml_path: Path, output: Path, dual_output: bool, highlight_color: str | None, highlight_suffix: str | None):
    """Legacy format: template, toml, output as separate arguments."""
    data = load_toml(toml_path)
    # Support both [variables] and [[payloads]] formats
    # [variables] is the new preferred format (single payload)
    # [[payloads]] is the legacy format (multiple payloads)
    payloads = data.get("variables") or data.get("payloads") or data.get("payload")
    if payloads is None:
        raise SystemExit("TOML must contain [variables] or [[payloads]]")
    if isinstance(payloads, dict):
        payloads = [payloads]
    if not isinstance(payloads, list):
        raise SystemExit("variables/payloads must be a dict or list of dicts")
    writer = choose_writer(template, highlight=False, highlight_color=highlight_color)
    writer.render_and_save(payloads, str(output), dual_output=dual_output, highlight_color=highlight_color, highlight_suffix=highlight_suffix)


def build_parser():
    p = argparse.ArgumentParser(description="Render Excel from template and variables (TOML)")
    p.add_argument("toml", help="path to TOML config file (new format) or template file (legacy format)")
    p.add_argument("second_arg", nargs="?", help="(legacy) path to variables TOML")
    p.add_argument("third_arg", nargs="?", help="(legacy) output file path")
    p.add_argument("--dual-output", action="store_true", help="(legacy) also emit highlighted file with suffix")
    p.add_argument("--highlight-suffix", default="_highlight", help="(legacy) suffix for highlighted file")
    p.add_argument("--highlight-color", default=None, help="(legacy) highlight color; xlsx: ARGB like FFFF9999, xls: colour name")
    return p


def main(argv: list[str] | None = None):
    args = build_parser().parse_args(argv)
    
    # Determine if using new format (1 arg) or legacy format (3 args)
    if args.second_arg is None and args.third_arg is None:
        # New format: single TOML file
        toml_path = Path(args.toml).expanduser().resolve()
        if not toml_path.exists():
            raise SystemExit(f"TOML file not found: {toml_path}")
        render_from_toml_new_format(toml_path)
    elif args.second_arg and args.third_arg:
        # Legacy format: template, toml, output
        template = Path(args.toml).expanduser().resolve()
        toml_path = Path(args.second_arg).expanduser().resolve()
        output = Path(args.third_arg).expanduser().resolve()
        render_from_toml_legacy(template, toml_path, output, args.dual_output, args.highlight_color, args.highlight_suffix)
    else:
        raise SystemExit("Usage: xltpl <config.toml> OR xltpl <template> <variables.toml> <output>")


if __name__ == "__main__":  # pragma: no cover
    main()
