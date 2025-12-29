import argparse
import sys
from pathlib import Path

try:
    import tomllib  # Python 3.11+
except ImportError:  # pragma: no cover
    import tomli as tomllib  # type: ignore

from jinja2 import Template

from .writer import BookWriter
from .writerx import BookWriter as BookWriterx


def load_toml(toml_path: Path):
    with toml_path.open("rb") as f:
        return tomllib.load(f)


def choose_writer(template_path: Path, highlight: bool, highlight_color: str | None):
    ext = template_path.suffix.lower()
    if ext.endswith("x"):  # .xlsx
        return BookWriterx(str(template_path), highlight=highlight, highlight_color=highlight_color)
    return BookWriter(str(template_path), highlight=highlight, highlight_color=highlight_color)


def render_from_toml_new_format(toml_path: Path):
    """Render Excel from TOML with template and outputs defined in TOML."""
    data = load_toml(toml_path)
    
    # Get variables first (needed for template rendering)
    payloads = data.get("variables") or data.get("payloads") or data.get("payload")
    if payloads is None:
        raise SystemExit("TOML must contain [variables] or [[payloads]]")
    if isinstance(payloads, dict):
        payloads = [payloads]
    if not isinstance(payloads, list):
        raise SystemExit("variables/payloads must be a dict or list of dicts")
    
    # Use the first payload for template rendering (typically there's only one)
    template_context = payloads[0] if payloads else {}
    
    # Get template path from [xltpl_input] section and render it with Jinja2
    xltpl_input = data.get("xltpl_input")
    if not xltpl_input:
        raise SystemExit("TOML must contain [xltpl_input] section")
    template_str = xltpl_input.get("template")
    if not template_str:
        raise SystemExit("[xltpl_input] section must contain 'template' field")
    
    # Render template path with Jinja2 if it contains template syntax
    if "{{" in template_str or "{%" in template_str:
        template_str = Template(template_str).render(template_context)
    
    # Resolve template path (relative to TOML file location)
    toml_dir = toml_path.parent
    template = (toml_dir / template_str).resolve()
    if not template.exists():
        raise SystemExit(f"Template file not found: {template}")
    
    # Get outputs from [[xltpl_output]] sections
    outputs = data.get("xltpl_output")
    if not outputs:
        raise SystemExit("TOML must contain [[xltpl_output]] sections")
    if not isinstance(outputs, list):
        raise SystemExit("'xltpl_output' must be a list of output configurations")
    
    # Render each output
    for output_config in outputs:
        output_path_str = output_config.get("path")
        if not output_path_str:
            raise SystemExit("Each [[xltpl_output]] entry must have 'path' field")
        
        # Render output path with Jinja2 if it contains template syntax
        if "{{" in output_path_str or "{%" in output_path_str:
            output_path_str = Template(output_path_str).render(template_context)
        
        # Resolve output path (relative to TOML file location)
        output = (toml_dir / output_path_str).resolve()
        
        # Get output-specific options
        highlight = output_config.get("highlight", False)
        highlight_color = output_config.get("highlight_color")
        
        # Create writer and render
        writer = choose_writer(template, highlight=highlight, highlight_color=highlight_color)
        writer.render_book(payloads)
        writer.save(str(output))
        print(f"Rendered: {output}")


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
