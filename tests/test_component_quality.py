import sys
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import generate as g
import outline_v2 as o
import inspect_qa as qa
from PIL import Image, ImageDraw
import tempfile


class ComponentQuality(unittest.TestCase):
    def test_compact_flow_reserves_space_for_explanation(self):
        self.assertLess(g._flow_detail_y(457200), 2800000)

    def test_chart_and_comment_share_the_width(self):
        spec = {'purpose': 'chart', 'chart': {
            'type': 'bar', 'categories': ['A','B','C'],
            'series': [{'name': 'Value', 'values': [3,2,1]}]},
            'content': [{'text': 'Sample note ' * 12}]}
        y, width, height = g._chart_geometry(spec, g.PAGE_W, g.PAGE_H, 457200)
        inner = g.PAGE_W - 2*548640
        self.assertEqual(width * 2 + g.CHART_GAP, inner)
        spec['chart']['categories'] = list('ABCDEFGHIJ')
        spec['chart']['series'][0]['values'] = list(range(10))
        self.assertEqual(g._chart_geometry(spec, g.PAGE_W, g.PAGE_H, 457200)[1], width)
        self.assertLess(height, 4.5 * 914400)

    def test_banner_preserves_decimal_and_version(self):
        self.assertEqual(o.clean_banner('V4.1 成绩提高 1.5%。复测后上线。'), 'V4.1 成绩提高 1.5%，复测后上线')
        self.assertEqual(o.clean_banner('第一行。\n第二行.'), '第一行\n第二行')

    def test_picture_card_uses_horizontal_space(self):
        card = {'title': '图片', 'image': {'src': 'source.png'},
                'content': [{'text': '对照同一统计周期内两类业务的使用量。'}]}
        slots = g._card_slots([card] * 4, '2x2-image', g.PAGE_W, g.PAGE_H, 673200)
        for box in slots:
            self.assertGreater(box.side_width, box.width / 2)
            self.assertEqual(box.text_width + box.side_width, box.width)
            self.assertEqual(box.text_height + box.heading, box.height)

    def test_legacy_chart_comment_keeps_its_topic(self):
        self.assertEqual(g._comment_parts({'text': '客户数量：按月统计。'}), ('客户数量', '按月统计。'))
        self.assertEqual(g._comment_parts({'text': '完整段落。'}), ('', '完整段落。'))

    def test_chart_comments_use_explicit_topics(self):
        page = {'purpose': 'chart', 'title': '用量', 'content': [
            {'label': '同期变化', 'text': '逐月核对。'}, {'text': '按地区核对。'}],
            'chart': {'type': 'gauge', 'min': 0, 'max': 100, 'value': 10, 'target': 12}}
        with self.assertRaisesRegex(ValueError, 'label'):
            o.normalize_validate_outline({'slides': [page]})

    def test_icon_catalog_is_optional_but_limited_and_real(self):
        self.assertTrue(g.validate_icon_catalog())
        page = {'purpose': 'cards', 'title':'Title', 'cards': [
            {'title':'Cost', 'icon':'wallet','points':[{'label':'成本','text':'可量化的经营支出。'}]},
            {'title':'Energy', 'icon':'zap','points':[{'label':'用电','text':'需要按实际负载核算。'}]}]}
        result, _ = o.normalize_validate_outline({'slides':[page]})
        self.assertEqual([c['icon'] for c in result['slides'][0]['cards']], ['wallet','zap'])
        page['cards'].append({'title':'Data','icon':'database','points':[{'label':'数据','text':'保留版本和来源记录。'}]})
        with self.assertRaises(ValueError):
            o.normalize_validate_outline({'slides':[page]})

    def test_flow_stage_count_is_enforced(self):
        base = {'purpose':'flow','title':'Process','nodes':[{'name':'One','note':'first step'}],
                'content':[{'lvl':'body','text':'x'*180}]}
        with self.assertRaises(ValueError):
            o.normalize_validate_outline({'slides':[base]})

    def test_timeline_rows_use_readable_content_fitted_type(self):
        spec = {'purpose':'timeline', 'items':[{'date':'2026','title':'Milestone','detail':'Details'} for _ in range(3)]}
        rows = g.timeline_geometry(spec, g.PAGE_W, g.PAGE_H, 457200)
        self.assertLessEqual(max(r['height'] for r in rows), 1.2*914400)
        self.assertGreaterEqual(min(r['font_size'] for r in rows), 14)
        long_spec = {'purpose':'timeline', 'items':[{'date':'2026','title':'Milestone','detail':'A long note about model cost and deployment conditions. '*3} for _ in range(3)]}
        long_rows = g.timeline_geometry(long_spec, g.PAGE_W, g.PAGE_H, 457200)
        self.assertGreater(long_rows[0]['height'], rows[0]['height'])
        overpacked = {'purpose':'timeline','items':[{'date':'2026','title':'Event','detail':'d'*280} for _ in range(7)]}
        self.assertIn('超过可用高度', g._overflow_reason(overpacked))

    def test_cover_whitespace_is_not_reported_as_an_empty_slide(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'cover.png'
            image = Image.new('RGB', (160,90), 'white')
            ImageDraw.Draw(image).rectangle((0,0,12,89), fill='#c00000')
            image.save(path)
            summary = {'page_size':[g.PAGE_W,g.PAGE_H], 'card_boxes':[]}
            issues, metrics = qa.visual_qa([path], 1, [{'summary':summary}])
            self.assertFalse([i for i in issues if i['level']=='warn'])
            self.assertEqual(metrics[0]['slide'], 1)

if __name__ == '__main__':
    unittest.main()
