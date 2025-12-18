from pathlib import Path
from datetime import datetime
import sys

from xltpl.writer import BookWriter
from xltpl.writerx import BookWriter as BookWriterx

# ensure examples directory is importable
EXAMPLES_DIR = Path(__file__).resolve().parent.parent / "examples"
if str(EXAMPLES_DIR) not in sys.path:
    sys.path.insert(0, str(EXAMPLES_DIR))
from box import get_items


def _build_payload():
    now = datetime.now()
    items = get_items()
    person = {
        "address": "No Where",
        "name": "No Name",
        "fm": 333,
        "date": now,
        "rows": items,
        "items": items,
        "sheet_name": "box",
    }
    return person


def _render_box(writer):
    person = _build_payload()
    top_left = None
    # 1周だけ描画して軽量化
    person["tpl_name"] = "top"
    top_box = writer.render_sheet(person, top_left)

    person["tpl_name"] = "left"
    left_box = writer.render_sheet(person, (top_box.bottom, top_box.left))

    person["tpl_name"] = "list1"
    middle_box = writer.render_sheet(person, (left_box.top, left_box.right))

    person["tpl_name"] = "right"
    writer.render_sheet(person, (middle_box.top, middle_box.right))


def test_box_xls(tmp_path):
    tpl = Path(__file__).resolve().parent.parent / "examples" / "box.xls"
    out = tmp_path / "box_out.xls"
    writer = BookWriter(str(tpl))
    _render_box(writer)
    writer.save(str(out))
    assert out.exists()


def test_box_xlsx(tmp_path):
    tpl = Path(__file__).resolve().parent.parent / "examples" / "box.xlsx"
    out = tmp_path / "box_out.xlsx"
    writer = BookWriterx(str(tpl))
    _render_box(writer)
    writer.save(str(out))
    assert out.exists()
