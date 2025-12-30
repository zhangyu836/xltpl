from pathlib import Path
import pytest

from xltpl import cli


def test_cli_simple_yaml(tmp_path):
    """Test CLI with template, output, and yaml vars file using a minimal template."""
    # Create a minimal template
    from openpyxl import Workbook
    
    template = tmp_path / "template.xlsx"
    wb = Workbook()
    ws = wb.active
    ws['A1'] = 'Name: {{ name }}'
    ws['A2'] = 'Date: {{ date }}'
    wb.save(template)
    
    # Create vars.yaml
    yaml_file = tmp_path / "vars.yaml"
    yaml_file.write_text("""vars:
  name: "Test User"
  date: "2025-12-30"
""", encoding="utf-8")
    
    output = tmp_path / "output.xlsx"
    
    # Run CLI
    cli.main([str(template), str(output), str(yaml_file)])
    
    # Verify output exists
    assert output.exists()
    
    # Verify content
    from openpyxl import load_workbook
    wb_out = load_workbook(output)
    ws_out = wb_out.active
    assert ws_out['A1'].value == 'Name: Test User'
    assert ws_out['A2'].value == 'Date: 2025-12-30'


def test_cli_taskfile_placeholder_normalization(tmp_path):
        """Taskfile-style placeholders {{ .name }} are normalized before rendering."""
        from openpyxl import Workbook, load_workbook

        template = tmp_path / "tpl.xlsx"
        wb = Workbook()
        ws = wb.active
        ws['A1'] = '{{ greeting }}'
        wb.save(template)

        yaml_file = tmp_path / "vars.yaml"
        yaml_file.write_text("""vars:
    name: "World"
    greeting: "Hello {{ .name }}"
""", encoding="utf-8")

        output = tmp_path / "out.xlsx"
        cli.main([str(template), str(output), str(yaml_file)])

        wb_out = load_workbook(output)
        ws_out = wb_out.active
        assert ws_out['A1'].value == 'Hello World'


def test_cli_missing_template(tmp_path):
    """Test CLI with missing template file."""
    yaml_file = tmp_path / "vars.yaml"
    yaml_file.write_text("vars:\n  name: test\n", encoding="utf-8")
    
    with pytest.raises(SystemExit) as exc_info:
        cli.main(["nonexistent.xlsx", "output.xlsx", str(yaml_file)])
    
    assert "Template file not found" in str(exc_info.value)


def test_cli_missing_yaml(tmp_path):
    """Test CLI with missing YAML file."""
    examples_dir = Path(__file__).resolve().parent.parent / "examples"
    template = examples_dir / "sample_invoice.xlsx"
    
    with pytest.raises(SystemExit) as exc_info:
        cli.main([str(template), "output.xlsx", "nonexistent.yaml"])
    
    assert "YAML file not found" in str(exc_info.value)


def test_cli_yaml_without_vars(tmp_path):
    """Test CLI with YAML file that doesn't contain vars."""
    examples_dir = Path(__file__).resolve().parent.parent / "examples"
    template = examples_dir / "sample_invoice.xlsx"
    
    yaml_file = tmp_path / "bad.yaml"
    yaml_file.write_text("other: value\n", encoding="utf-8")
    
    output = tmp_path / "output.xlsx"
    
    with pytest.raises(SystemExit) as exc_info:
        cli.main([str(template), str(output), str(yaml_file)])
    
    assert "must contain 'vars' section" in str(exc_info.value)
