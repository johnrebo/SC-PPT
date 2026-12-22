"""Regression tests using the included teaching deck and in-memory revisions."""
import csv
from io import BytesIO
from pathlib import Path
import subprocess
import sys
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / 'examples' / 'changeover.pptx'
SCRIPTS = ROOT / 'skills' / 'sc-ppt-skill' / 'scripts'
sys.path.insert(0, str(SCRIPTS))
from check_pptx import check  # noqa: E402


def revise(part, transform):
    result = BytesIO()
    with ZipFile(SAMPLE) as src, ZipFile(result, 'w') as dst:
        assert part in src.namelist()
        for name in src.namelist():
            data = src.read(name)
            if name == part:
                data = transform(data)
            if data is not None:
                dst.writestr(name, data)
    result.seek(0)
    return result


class TestCheck(unittest.TestCase):
    def test_inventory(self):
        report = check(SAMPLE, SAMPLE)
        self.assertEqual(report['changed_pages'], [])
        self.assertFalse(report['errors'])
        self.assertEqual(report['external_links'], 0)
        self.assertEqual(report['embedded_files'], 1)
        self.assertEqual([s['charts'] for s in report['slides']], [0, 1, 0])
        self.assertEqual([s['tables'] for s in report['slides']], [0, 0, 1])
        self.assertTrue(all(p['notes'] for p in report['slides']))

    def test_data_and_chart(self):
        with SAMPLE.with_suffix('.csv').open(encoding='utf-8-sig') as f:
            data = list(csv.reader(f))[1:]
        with ZipFile(SAMPLE) as z:
            chart = ET.fromstring(z.read('ppt/slides/charts/chart1.xml'))
            series = chart.findall('.//{*}ser')
            self.assertEqual(len(series), 2)
            for col, s in enumerate(series, 1):
                self.assertEqual([v.text for v in s.findall('./{*}cat//{*}v')], [r[0] for r in data])
                self.assertEqual([int(v.text) for v in s.findall('./{*}val//{*}v')], [int(r[col]) for r in data])
            old, new = [sum(int(r[k]) for r in data) for k in (1, 2)]
            self.assertIn(f'{1 - new / old:.0%}'.encode(), z.read('ppt/slides/slide2.xml'))

    def test_allowed_and_outside(self):
        deck = revise('ppt/slides/slide2.xml', lambda b: b.replace(b'32%', b'35%'))
        self.assertEqual(check(deck, SAMPLE, '1,3')['outside_scope'], [2])
        report = check(deck, SAMPLE, '2-3')
        self.assertEqual(report['content_changes'], [2])
        self.assertEqual(report['outside_scope'], [])

    def test_notes(self):
        deck = revise('ppt/notesSlides/notesSlide1.xml', lambda b: b.replace(b'15 ', b'20 '))
        self.assertEqual(check(deck, SAMPLE)['content_changes'], [1])

    def test_structure_only(self):
        deck = revise('ppt/slides/slide1.xml', lambda b: b + b'\n')
        report = check(deck, SAMPLE)
        self.assertEqual(report['other_changes'], [1])
        self.assertFalse(report['content_changes'])

    def test_shared_design(self):
        deck = revise('ppt/slideMasters/slideMaster1.xml', lambda b: b + b'\n')
        self.assertEqual(check(deck, SAMPLE, '2')['outside_scope'], [1, 3])

    def test_workbook_and_missing_target(self):
        part = 'ppt/embeddings/chart-data-snapshot-001.xlsx'
        deck = revise(part, lambda b: b + b'\n')
        self.assertEqual(check(deck, SAMPLE)['changed_pages'], [2])
        broken = revise(part, lambda b: None)
        self.assertTrue(check(broken)['errors'])

    def test_actual_order(self):
        def swap(data):
            root = ET.fromstring(data)
            ids = root.find('./{*}sldIdLst')
            ids[0], ids[1] = ids[1], ids[0]
            return ET.tostring(root)
        deck = revise('ppt/presentation.xml', swap)
        report = check(deck, SAMPLE)
        self.assertEqual(report['slides'][0]['charts'], 1)
        self.assertEqual(report['changed_pages'], [1, 2])

    def test_bad_arguments(self):
        for invalid in ('0', '4', '2-1', '1,', '-2', '1-9999999999'):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                check(SAMPLE, SAMPLE, invalid)
        with self.assertRaises(ValueError):
            check(SAMPLE, allow='2')

    def test_invalid_cli(self):
        reply = subprocess.run([sys.executable, str(SCRIPTS / 'check_pptx.py'),
                                str(SAMPLE.with_suffix('.csv')), '--json'], capture_output=True)
        self.assertEqual(reply.returncode, 2)
        self.assertIn(b'"error"', reply.stderr)


if __name__ == '__main__':
    unittest.main()
