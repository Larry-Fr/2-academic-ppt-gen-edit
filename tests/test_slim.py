"""Regression cases for v5. Uses the same synthetic presentation as v4."""
import importlib.util
import json
import sys
import unittest
from types import SimpleNamespace
from unittest.mock import patch

sys.dont_write_bytecode = True
import test_v4 as fixture
from build_fixtures import build_pdf

spec = importlib.util.spec_from_file_location('tested_tool', fixture.tool)
tool = importlib.util.module_from_spec(spec)
spec.loader.exec_module(tool)


class Evidence(unittest.TestCase):
    setUp = fixture.V4.setUp
    runcli = fixture.V4.runcli

    def warning(self, text):
        (self.i/'source.txt').write_text(text, encoding='utf8')
        self.assertEqual(self.runcli(), 0)
        return any('94.6%' in w for w in self.report['warnings'])

    def test_unit_spacing(self):
        for gap in (' ', '\u00a0', '\u202f'):
            self.assertFalse(self.warning('94.6'+gap+'%'))

    def test_not_substring(self):
        self.assertTrue(self.warning('Control 194.6%'))

    def test_no_rounding(self):
        self.assertTrue(self.warning('94.60%'))

    def test_full_index(self):
        self.assertFalse(self.warning(' '.join(f'{i}%' for i in range(40))+' 94.6%'))

    def test_ignore_task_and_removed_sources(self):
        (self.i/'task.md').write_text('94.6%')
        self.assertFalse(self.warning('94.6%'))
        (self.i/'source.txt').unlink()
        self.assertEqual(self.runcli(), 0)
        self.assertTrue(any('94.6%' in w for w in self.report['warnings']))

    def test_cache(self):
        src = self.i/'a.pdf'
        build_pdf(src, [['Table 1: 94.6 %'], ['Fig. 2: second page']])
        args = SimpleNamespace(input=self.i, work=self.w, output=self.o, sync_rendering=False)
        (self.i/'case.json').write_text(json.dumps(self.case))
        self.path.write_text(json.dumps(self.res))
        with patch.object(tool, 'extract_pdf_text', wraps=tool.extract_pdf_text) as extract, \
             patch.object(tool.shutil, 'which', return_value=None):
            self.assertEqual(tool.cmd_inspect(args), 0)
            self.assertEqual(tool.cmd_audit(args), 0)
            self.assertEqual(tool.cmd_audit(args), 0)
            print('Source parses after inspect and two audits:', extract.call_count)
            self.assertEqual(extract.call_count, 1)
            item=json.loads((self.w/'inspect_report.json').read_text(encoding='utf8'))['sources'][0]
            self.assertEqual(item['pages'], 2)
            cache = self.w/item['text_cache']
            self.assertIn('Table 1', cache.read_text(encoding='utf8'))
            cache.write_text('{corrupt')
            tool.cmd_audit(args)
            self.assertEqual(extract.call_count, 2)
            build_pdf(src, [['Table 1: 93.6 %'], ['Fig. 2: second page']])
            tool.cmd_audit(args)
            self.assertEqual(extract.call_count, 3)
            report=json.loads((self.w/'audit_report.json').read_text(encoding='utf8'))
            self.assertTrue(any('94.6%' in w for w in report['warnings']))

if __name__ == '__main__':
    unittest.main(verbosity=2)
