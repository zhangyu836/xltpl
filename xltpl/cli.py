import argparse
import sys
import re
from pathlib import Path

try:
    import yaml
except ImportError:
    yaml = None  # type: ignore

from jinja2 import Template

from .writer import BookWriter
from .writerx import BookWriter as BookWriterx


_TASKFILE_PLACEHOLDER_RE = re.compile(r"\{\{\s*\.(\w+)\s*\}\}")


def _normalize_taskfile_placeholders(obj):
    """Convert Taskfile-style {{ .VAR }} to Jinja2-style {{ VAR }} recursively."""
    if isinstance(obj, str):
        return _TASKFILE_PLACEHOLDER_RE.sub(r"{{ \1 }}", obj)
    if isinstance(obj, list):
        return [_normalize_taskfile_placeholders(v) for v in obj]
    if isinstance(obj, dict):
        return {k: _normalize_taskfile_placeholders(v) for k, v in obj.items()}
    return obj


def _render_inline_templates(obj, context: dict):
    """Render strings that still contain Jinja-style placeholders using the given context."""
    if isinstance(obj, str):
        if "{{" in obj or "{%" in obj:
            return Template(obj).render(context)
        return obj
    if isinstance(obj, list):
        return [_render_inline_templates(v, context) for v in obj]
    if isinstance(obj, dict):
        return {k: _render_inline_templates(v, context) for k, v in obj.items()}
    return obj


def load_yaml(yaml_path: Path):
    if yaml is None:
        raise SystemExit("PyYAML not installed. Install with: pip install pyyaml")
    with yaml_path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def choose_writer(template_path: Path):
    ext = template_path.suffix.lower()
    # Treat macro-enabled and template xlsx as xlsx family
    xlsx_family = {".xlsx", ".xlsm", ".xltx", ".xltm"}
    if ext in xlsx_family:
        return BookWriterx(str(template_path))
    # Fallback to legacy .xls writer
    return BookWriter(str(template_path))


def render_from_yaml(template_path: Path, output_path: Path, yaml_path: Path):
    """Render Excel from template using vars from YAML config."""
    data = load_yaml(yaml_path)
    
    # Get vars (Taskfile-style)
    payloads = data.get("vars")
    if payloads is None:
        raise SystemExit("YAML must contain 'vars' section")
    if not isinstance(payloads, dict):
        raise SystemExit("'vars' must be a dict")
    payloads = _normalize_taskfile_placeholders(payloads)
    payloads = _render_inline_templates(payloads, payloads)
    
    if not template_path.exists():
        raise SystemExit(f"Template file not found: {template_path}")
    
    # Create output directory if needed
    output_path.parent.mkdir(parents=True, exist_ok=True)
    
    # Render Excel
    writer = choose_writer(template_path)
    writer.render_book([payloads])
    writer.save(str(output_path))
    print(f"Rendered: {output_path}")


def build_parser():
    p = argparse.ArgumentParser(description="Render Excel from template and variables (YAML)")
    p.add_argument("template", help="path to Excel template file")
    p.add_argument("output", help="path to output Excel file")
    p.add_argument("yaml", help="path to YAML config file (contains vars)")
    return p


def main(argv: list[str] | None = None):
    args = build_parser().parse_args(argv)
    
    template_path = Path(args.template).expanduser().resolve()
    output_path = Path(args.output).expanduser().resolve()
    yaml_path = Path(args.yaml).expanduser().resolve()
    
    if not template_path.exists():
        raise SystemExit(f"Template file not found: {template_path}")
    if not yaml_path.exists():
        raise SystemExit(f"YAML file not found: {yaml_path}")
    
    render_from_yaml(template_path, output_path, yaml_path)


if __name__ == "__main__":  # pragma: no cover
    main()
