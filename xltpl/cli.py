import argparse
import sys
from pathlib import Path

try:
    import tomllib  # Python 3.11+
except ImportError:  # pragma: no cover
    import tomli as tomllib  # type: ignore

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


def render_from_toml(template: Path, toml_path: Path, output: Path, dual_output: bool, highlight_color: str | None, highlight_suffix: str | None):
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
    p.add_argument("template", help="path to xls/xlsx template")
    p.add_argument("toml", help="path to variables TOML ([variables] section)")
    p.add_argument("output", help="output file path")
    p.add_argument("--dual-output", action="store_true", help="also emit highlighted file with suffix")
    p.add_argument("--highlight-suffix", default="_highlight", help="suffix for highlighted file (set to '' for same name)")
    p.add_argument("--highlight-color", default=None, help="highlight color; xlsx: ARGB like FFFF9999, xls: colour name")
    return p


def main(argv: list[str] | None = None):
    args = build_parser().parse_args(argv)
    template = Path(args.template).expanduser().resolve()
    toml_path = Path(args.toml).expanduser().resolve()
    output = Path(args.output).expanduser().resolve()
    render_from_toml(template, toml_path, output, args.dual_output, args.highlight_color, args.highlight_suffix)


if __name__ == "__main__":  # pragma: no cover
    main()
