import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.util import Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import grid
import layout_guard


class SpacingTests(unittest.TestCase):
    def slide(self):
        doc = Presentation()
        return doc.slides.add_slide(doc.slide_layouts[6])

    def test_photo_row(self):
        with tempfile.TemporaryDirectory() as folder:
            items = []
            for i, width in enumerate((160, 240, 170, 190, 140, 180), 1):
                src = Path(folder) / f'{i}.png'
                Image.new('RGB', (width, 120)).save(src)
                items.append({'src': str(src), 'label': str(i)})
                for box in (grid.Box(38, 125, 884, 325), grid.Box(95, 80, 550, 142)):
                    with self.subTest(count=i, width=box.w):
                        slide = self.slide()
                        grid._pictures(slide, {'kind': 'gallery', 'items': items}, box)
                        photos = [s for s in slide.shapes if s.name == '组合·实景']
                        labels = [s for s in slide.shapes if s.has_text_frame]
                        self.assertEqual((len(photos), len(labels)), (i, i))
                        center = Pt(box.x + box.w / 2)
                        left, right = photos[(i-1)//2], photos[i//2]
                        self.assertAlmostEqual(left.left + left.width + right.left, 2*center, delta=3)
                        outer = photos[0].left + photos[-1].left + photos[-1].width
                        self.assertAlmostEqual(outer, 2*center, delta=3)
                        for photo, label in zip(photos, labels):
                            self.assertAlmostEqual(photo.height, photos[0].height, delta=2)
                            self.assertAlmostEqual(photo.top, photos[0].top, delta=2)
                            iw, ih = photo.image.size
                            visible_width = iw * (1 - photo.crop_left - photo.crop_right)
                            visible_height = ih * (1 - photo.crop_top - photo.crop_bottom)
                            self.assertAlmostEqual(photo.width / photo.height, visible_width / visible_height, delta=.00005)
                            self.assertAlmostEqual(label.left, photo.left, delta=2)
                            self.assertAlmostEqual(label.width, photo.width, delta=2)
                            self.assertTrue(0 <= label.top-photo.top-photo.height <= Pt(5))
                            self.assertGreaterEqual(photo.left, Pt(box.x)-2)
                            self.assertLessEqual(photo.left+photo.width, Pt(box.x+box.w)+2)
                        for first, second in zip(photos, photos[1:]):
                            self.assertAlmostEqual(second.left-first.left-first.width, Pt(grid.GAP), delta=3)

    def test_compact_award(self):
        panel = {'items': [{'label': '年度创新奖', 'note': '授奖单位'}]}
        slide = self.slide()
        grid._honors(slide, panel, grid.Box(0, 0, 520, 180))
        left, right, name, note = slide.shapes
        self.assertLessEqual(right.left+right.width-left.left, Pt(180))
        self.assertLessEqual(left.height, Pt(54))
        self.assertLessEqual(note.top+note.height-name.top, Pt(51))

    def test_chart_gap_and_media_gap(self):
        for kinds in [('line', 'column'), ('chart', 'line'), ('gallery', 'case')]:
            parts = []
            grid._allocate({'cols': [{'kind': k} for k in kinds]}, grid.Box(30, 0, 900, 220), parts)
            first, second = [b for _, b in parts]
            self.assertGreaterEqual(second.x-first.x-first.w, 24)
            self.assertEqual(second.x+second.w, 930)

    def test_levels_identified_without_variable_bars(self):
        slide = self.slide()
        items = [{'label': '任务', 'text': '规则'} for _ in range(5)]
        grid._structure(slide, {'kind': 'maturity', 'items': items, 'current': 3}, grid.Box(0,0,870,160))
        levels = [s for s in slide.shapes if s.name == '组合·级别']
        self.assertEqual([s.text for s in levels], [f'第{i}级' for i in range(1, 6)])
        self.assertEqual(len({(s.top, s.height) for s in levels}), 1)
        self.assertEqual(len({s.height for s in slide.shapes if not s.text}), 1)

    def test_body_rows_cannot_borrow_edges_from_each_other(self):
        slide = self.slide()
        margin = Pt(24)
        def block(x, y, width, role):
            obj = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(width), Pt(50))
            obj.text = obj.name = role
            return obj

        block(24, 70, 912, '横幅总结句 [S]')
        block(24, 445, 912, '组合·自由组合出处')
        block(24, 145, 912, '组合·图注')
        upper = block(24, 145, 890, '上行')
        lower = block(46, 280, 890, '下行')
        def check():
            errors = []
            layout_guard._check_body_rows(slide.shapes, margin, errors)
            return errors
        self.assertTrue(any('第1行' in msg for msg in check()))
        self.assertTrue(any('第2行' in msg for msg in check()))
        upper.left = lower.left = Pt(35)
        self.assertTrue(any('至少一行' in msg for msg in check()))
        lower.left, lower.width = margin, Pt(912)
        self.assertEqual(check(), [])
        upper.left = Pt(38)
        self.assertTrue(any('第1行' in msg for msg in check()))

    def test_photo_on_outer_column_aligns_with_guide(self):
        with tempfile.TemporaryDirectory() as directory:
            src = Path(directory) / 'photo.png'
            Image.new('RGB', (300, 200)).save(src)
            gallery = {'kind': 'gallery', 'items': [{'src': str(src), 'label': '图注'}]}
            notes = {'kind': 'case', 'items': [{'label': '要点', 'text': '交付范围'}]}
            for margin in (479425, 304800):
                for edge in (0, 1):
                    slide = self.slide()
                    cols = [notes, notes]
                    cols[edge] = gallery
                    spec = {'source': '资料来源', '_guide_margin': margin,
                            'grid': {'rows': [{'cols': cols}, notes, notes]}}
                    grid.draw(slide, spec, 673200, None, None, None)
                    for obj in slide.shapes:
                        if obj.name in ('组合·实景', '组合·图注'):
                            distance = obj.left if edge == 0 else layout_guard.PAGE_W-obj.left-obj.width
                            self.assertAlmostEqual(distance, margin, delta=2)

    def test_full_width_requires_vertical_overlap_at_the_guides(self):
        slide = self.slide()
        for x, y, w, h in ((24, 140, 300, 80), (360, 140, 200, 190), (610, 250, 326, 80)):
            box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
            box.text = '正文'
        errors = []
        layout_guard._check_body_rows(slide.shapes, Pt(24), errors)
        self.assertTrue(any('至少一行' in msg for msg in errors))

    def test_legacy_narrow_image_and_caption_touch_outer_guide(self):
        import image_v2
        with tempfile.TemporaryDirectory() as directory:
            src = Path(directory) / 'portrait.png'
            Image.new('RGB', (100, 240)).save(src)
            for side in ('left', 'right'):
                deck = Presentation()
                slide = deck.slides.add_slide(deck.slide_layouts[6])
                spec = {'_guide_margin': Pt(24), 'image': {
                    'src': str(src), 'position': side, 'caption': '项目现场'}}
                image_v2.post_process_images(None, [spec], document=deck)
                pic, label = slide.shapes
                self.assertEqual((pic.left, pic.width), (label.left, label.width))
                dist = pic.left if side == 'left' else deck.slide_width - pic.left - pic.width
                self.assertEqual(dist, Pt(24))
