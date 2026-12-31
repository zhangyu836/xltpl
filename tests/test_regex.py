import unittest
import warnings
from pathlib import Path
from unittest.mock import Mock


class TemplateRegexTests(unittest.TestCase):
    def test_patterns_compile_without_invalid_escapes(self):
        package = Path(__file__).resolve().parents[1] / 'xltpl'
        with warnings.catch_warnings():
            warnings.filterwarnings('error', message='invalid escape sequence')
            for module in ('utils.py', 'jinja.py'):
                path = package / module
                with self.subTest(module=module):
                    compile(path.read_bytes(), str(path), 'exec')

    def test_cell_range_and_rich_text_tags(self):
        from xltpl.utils import parse_cell_tag, parse_range_tag, tag_fix

        self.assertEqual(parse_cell_tag('cell {{ AA12 }}')[0], 'AA12')
        self.assertEqual(parse_range_tag('range {{ A1:BC42 }}')[0], 'A1:BC42')
        self.assertEqual(tag_fix('___12___alpha___37___beta'), {12: 'alpha', 37: 'beta'})

    def test_debug_tag_coordinates(self):
        from xltpl.jinja import Env

        env = Env()
        env.node_map = Mock()
        env.offset = 0
        env.get_debug_info("cell '12,34,56'")
        env.node_map.get_tag_node.assert_called_once_with('12,34,56')
