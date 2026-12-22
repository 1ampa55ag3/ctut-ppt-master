import io
import json
from pathlib import Path
import sys
import tempfile
import unittest
from contextlib import redirect_stderr
from zipfile import ZipFile

from lxml import etree
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import generate
from layout_guard import validate_branded_deck


class TemplateFidelity(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        directory = Path(temporary.name)
        self.result = directory / 'output.pptx'
        spec = directory / 'outline.json'
        spec.write_text(json.dumps({'slides': [
            {'purpose': 'cover', 'title': '模板核对', 'footer': '落款'},
            {'purpose': 'D1', 'title': '分点核对', 'cards': [
                {'title': label, 'points': [{'label': '记录', 'text': '按合同分期核对。'}]}
                for label in ('用量', '成本')]},
            {'purpose': 'ending', 'title': '谢谢'}]}), encoding='utf-8')
        with redirect_stderr(io.StringIO()):
            generate.generate('A', None, spec, self.result, allow_low_density=True)

    def test_card_and_bullet(self):
        deck = Presentation(self.result)
        slide = deck.slides[1]
        bullets = slide._element.xpath('.//a:pPr[a:buChar]')
        self.assertEqual(len(bullets), 2)
        for props in bullets:
            self.assertEqual(props.get('marL'), '285750')
            self.assertEqual(props.get('indent'), '-285750')
            self.assertEqual(props.xpath('./a:buFont/@typeface'), ['系统字体常规体'])
            self.assertEqual(props.xpath('./a:buChar/@char'), ['—'])
        bullets[0].xpath('./a:buFont')[0].set('typeface', '微软雅黑')
        deck.save(self.result)
        self.assertTrue(any('短横杠' in error for error in validate_branded_deck(self.result, 'A')))

    def test_native_ending_and_cover(self):
        with ZipFile(self.result) as deck:
            cover = etree.fromstring(deck.read('ppt/slideLayouts/slideLayout1.xml'))
            self.assertEqual(len(cover.findall('.//{*}pic')), 2)
            ending = etree.fromstring(deck.read('ppt/slideLayouts/slideLayout5.xml'))
            self.assertEqual(len(ending.findall('.//{*}outerShdw')), 2)
            self.assertEqual([stop.get('pos') for stop in ending.findall('.//{*}gradFill/{*}gsLst/{*}gs')], ['0', '87000'])
        doc = Presentation(self.result)
        layout = doc.slides[-1].slide_layout._element
        effect = layout.xpath('.//a:outerShdw')[0]
        effect.getparent().remove(effect)
        doc.save(self.result)
        self.assertTrue(any('A5' in error for error in validate_branded_deck(self.result, 'A')))
