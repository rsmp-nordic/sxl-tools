"""Run with python -m unittest discover -s tests (also requires Docutils)."""

import subprocess
import sys
import unittest
from pathlib import Path

from docutils import nodes
from docutils.core import publish_doctree


class AggregatedStatusTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        source = """\
objects:
  Controller: &controller
    description: Example
    aggregated_status:
      1: {title: Local}
    functional_position: [Start, Stop]
    functional_state: [On, Off, Stand-by]
    alarms: {}
    statuses: {}
    commands: {}
  Sign:
    <<: *controller
    functional_position: null
    functional_state: [Ready]
  Panel:
    <<: *controller
    functional_position: [Left, Right]
    functional_state: null
  Display:
    <<: *controller
    functional_position: null
    functional_state: null
"""
        script = Path(__file__).resolve().parents[1] / 'yaml2rst.py'
        result = subprocess.run([sys.executable, str(script)], input=source,
                                capture_output=True, text=True, check=True)
        # Parse just this table, without the Sphinx-only tabularcolumns directive.
        rst = result.stdout
        start = rst.index('.. table:: Aggregated status')
        end = rst.index('.. tabularcolumns::', start)
        substitutions = rst[rst.index('.. |br| replace::'):]
        doc = publish_doctree(rst[start:end] + substitutions,
                              settings_overrides={'halt_level': 2})
        cls.rows = next(doc.findall(nodes.tbody))

    def assert_bullets(self, cell, expected):
        self.assertEqual(len(cell), 1)
        self.assertIsInstance(cell[0], nodes.bullet_list)
        self.assertEqual([item.astext() for item in cell[0]], expected)

    def test_position_and_state_are_separate_lists(self):
        self.assertEqual(len(self.rows), 4)
        self.assert_bullets(self.rows[0][1], ['Start', 'Stop'])
        self.assert_bullets(self.rows[0][2], ['On', 'Off', 'Stand-by'])

    def test_single_value_next_to_unused_position(self):
        self.assertEqual(self.rows[1][1].astext(), '')
        self.assert_bullets(self.rows[1][2], ['Ready'])
        self.assertEqual(self.rows[1][3].astext(), 'functionalPosition not used (set to null)')

    def test_unused_state_has_no_leading_line_break(self):
        self.assertEqual(self.rows[2][3].astext(), 'functionalState not used (set to null)')
        self.assert_bullets(self.rows[2][1], ['Left', 'Right'])
        self.assertEqual(self.rows[2][2].astext(), '')

    def test_both_unused_fields_keep_their_notes(self):
        self.assertEqual(self.rows[3][1].astext(), '')
        self.assertEqual(self.rows[3][2].astext(), '')
        notes = self.rows[3][3].astext()
        self.assertIn('functionalPosition not used (set to null)', notes)
        self.assertIn('functionalState not used (set to null)', notes)
