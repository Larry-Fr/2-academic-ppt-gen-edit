"""Local v6 regressions. Run from the workspace root with reportlab, pypdf and pdfplumber."""
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from reportlab.pdfgen.canvas import Canvas

sys.path.insert(0, str((Path(__file__).resolve().parents[1] / 'scripts').resolve()))
if Path('.tmp/libs').is_dir(): sys.path.insert(0, str(Path('.tmp/libs').resolve()))
from evidence import lookup


class EvidenceTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(dir='.tmp')
        self.addCleanup(tmp.cleanup)
        self.work = Path(tmp.name)
        self.pdf = self.work / 'source.pdf'

    def draw(self, rows=(), *, caption='Table 2. Rate by condition', above=False, copies=1):
        doc = Canvas(str(self.pdf), pagesize=(480, 600))
        doc.drawString(30, 550, 'See Table 2 and Figure 2 for context. Do not use Table 20.')
        doc.showPage()
        for _ in range(copies):
            doc.drawString(30, 530 if above else 478 - 20 * len(rows), caption)
            for i, row in enumerate([('Run', 'Temp (C)', 'Rate (%)'), *rows]):
                for x, value in zip((40, 150, 260), row):
                    if value:
                        doc.drawString(x, 490 - 20 * i, value)
            for y in (505, 485, 485 - 20 * len(rows)):
                doc.line(30, y, 360, y)
            doc.showPage()
        doc.save()

    def find(self, ref='Table 2', **args):
        return lookup(self.pdf, ref, work=self.work, **args)

    def test_row_binding_and_cache_invalidation(self):
        rows = [['A', '10', '91.20'], ['A', '20', '97.30']]
        self.draw(rows)
        got = self.find()
        self.assertEqual(got['status'], 'located')
        candidate = got['candidates'][0]
        self.assertEqual((candidate['page'], candidate['header']), (2, ['Run', 'Temp (C)', 'Rate (%)']))
        self.assertEqual(candidate['rows'], rows)
        self.assertEqual(self.find('表 2')['candidates'][0]['rows'], rows)
        self.draw([['A', '10', '97.30'], ['A', '20', '91.20']])
        self.assertEqual(self.find()['candidates'][0]['rows'][0], ['A', '10', '97.30'])

    def test_reordered_rows_and_blank_cells(self):
        rows = [['B', '', '0.00'], ['A', '20', '9.00']]
        self.draw(rows, above=True)
        self.assertEqual(self.find(page=2)['candidates'][0]['rows'], rows)

    def test_mentions_and_reference_boundaries(self):
        self.draw([['A', '10', '9.30']], caption='Table 20. Rate')
        self.assertNotEqual(self.find()['status'], 'located')
        self.assertNotEqual(self.find('Figure 2')['status'], 'located')
        self.assertFalse(self.find(page=1)['candidates'][0].get('rows'))
        self.assertFalse(self.find('Table 9')['candidates'])

    def test_ambiguous_pages_and_page_hint(self):
        self.draw([['A', '10', '9.30']], copies=2)
        self.assertEqual(self.find()['status'], 'review')
        self.assertEqual([c['page'] for c in self.find(page=3)['candidates']], [3])
        self.assertEqual(self.find(page=0)['status'], 'unavailable')
        self.assertEqual(self.find(page=22)['status'], 'unavailable')

    def test_figure_and_fallback(self):
        self.draw(caption='Figure 2. Diagram of the experiment')
        item = self.find('图2')['candidates'][0]
        self.assertEqual(item['page'], 2)
        self.assertIn('Diagram', item['caption'])
        self.assertNotIn('rows', item)
        self.draw([['A', '10', '9.30']])
        with patch.dict(sys.modules, {'pdfplumber': None}):
            fallback = self.find()
            self.assertEqual(fallback['status'], 'review')
            self.assertIn('9.30', fallback['candidates'][0]['context'])
            self.assertNotIn('rows', fallback['candidates'][0])

    def test_no_text_bad_file_and_invalid_reference(self):
        doc = Canvas(str(self.pdf))
        doc.rect(10, 10, 300, 400)
        doc.showPage()
        doc.save()
        self.assertEqual(self.find()['status'], 'unavailable')
        self.pdf.write_bytes(b'invalid pdf')
        self.assertEqual(self.find()['status'], 'unavailable')
        self.assertEqual(self.find('.*')['status'], 'unavailable')

    def test_reuse_inspect_cache(self):
        self.draw([['A', '10', '9.30']])
        self.find()
        with patch('ppt_tool.extract_pdf_text', side_effect=AssertionError('unexpected parse')):
            self.assertEqual(self.find()['candidates'][0]['rows'][0][2], '9.30')
        cache = next(self.work.glob('.source-v1-*.json'))
        cache.write_text('no', encoding='utf8')
        self.assertEqual(self.find()['status'], 'located')
        self.assertEqual(json.loads(cache.read_text(encoding='utf8'))[1], 2)

    def test_stacked_tables_and_multirow_header_require_review(self):
        for stacked in (True, False):
            doc = Canvas(str(self.pdf), pagesize=(480, 600))
            doc.drawString(30, 530, 'Table 2. Evaluation')
            for y in ([510, 490, 460, 410, 390, 360] if stacked else [510, 470, 440]):
                doc.line(30, y, 360, y)
            for y, fields in [(495, ('Run', 'Validation', 'Test')),
                              (475, ('A', '91.0', '94.0') if stacked else ('', 'Error (%)', 'Accuracy (%)')),
                              (395 if stacked else 450, ('Run', 'Validation', 'Test') if stacked else ('A', '5.0', '93.2'))]:
                for x, field in zip((40, 150, 260), fields):
                    doc.drawString(x, y, field)
            if stacked:
                doc.drawString(30, 430, 'Table 3.')
                doc.drawString(150, 430, 'Other results')
                doc.drawString(40, 370, 'A')
                doc.drawString(150, 370, '99.5')
            doc.save()
            with self.subTest(stacked=stacked):
                got = self.find()
                self.assertEqual(got['status'], 'review')
                self.assertNotIn('rows', got['candidates'][0])


if __name__ == '__main__':
    unittest.main(verbosity=2)
