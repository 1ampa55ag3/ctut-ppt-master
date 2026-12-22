import sys
import unittest
from pathlib import Path

from lxml import etree as ET
from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import composition
import inspect_qa as qa
import proofing


class DensityAndEditingTests(unittest.TestCase):
    def test_one_full_column_cannot_mask_a_short_column(self):
        page = Image.new('RGB', (640, 360), 'white')
        draw = ImageDraw.Draw(page)
        draw.rectangle((30, 83, 307, 328), fill='black')
        draw.rectangle((330, 83, 560, 272), fill='black')
        draw.line((330, 338, 580, 338), fill='black')
        issues = []
        metrics = qa._body_usage(page, {'page_size': [12192000, 6858000],
            'body_top': 1573200, 'discussion': [[6200000, 1573200, 5200000, 4800000]]}, 25, issues)
        self.assertLess(metrics['左图']['bottom_gap'], .10)
        self.assertGreater(metrics['右栏']['bottom_gap'], .24)
        self.assertIn('bottom_gap', [i['rule'] for i in issues])

    def test_bottom_table_does_not_hide_sparse_explanation(self):
        page = Image.new('RGB', (640, 360), 'white')
        draw = ImageDraw.Draw(page)
        for y in (90, 171, 264):
            draw.rectangle((360, y, 540, y + 4), fill='black')
        draw.rectangle((30, 294, 580, 337), fill='black')
        issues = []
        qa._body_usage(page, {'page_size': [12192000, 6858000], 'discussion': [[1, 2, 3, 4]],
            'body_top': 1573200, 'evidence_box': [480000, 5590000, 11232000, 900000]}, 26, issues)
        self.assertIn('discussion_density', [i['rule'] for i in issues])

    def test_comparison_cannot_drop_a_value(self):
        spec = {'purpose': 'chart', 'content': [{'text': '按年比较'}],
                'comparison': {'stub': '规模', 'categories': ['上年', '本年'],
                               'rows': [{'label': '份额', 'values': ['30%']}]}}
        with self.assertRaisesRegex(ValueError, '列数'):
            composition.validate_comparison(spec, 2)

    def test_proofing_persists_at_insertion_points(self):
        root = ET.fromstring(b'<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                             b'<a:r><a:rPr err="1"/><a:t>Example</a:t></a:r><a:br/><a:fld/></a:p>')
        proofing.disable_proofing(root)
        self.assertEqual(proofing.proofing_counts(root), (5, 0))
        saved = ET.tostring(root)
        proofing.disable_proofing(root)
        self.assertEqual(ET.tostring(root), saved)
        root.find('{*}endParaRPr').set('noProof', '0')
        self.assertEqual(proofing.proofing_counts(root)[1], 1)
