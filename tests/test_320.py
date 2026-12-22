import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import deliver
import facts
import generate
import grid
import outline_v2


class Delivery320(unittest.TestCase):
    def test_single_image_beside_titled_cards(self):
        picture = Path(__file__).resolve().parents[1] / 'assets/icons'
        gallery = dict(kind='gallery', title='现场记录', items=[dict(src=str(next(picture.glob('*.png'))), label='记录')])
        items = [dict(title=name, points=[dict(label='要点', text='核实进度')]) for name in ('申请','核准')]
        cards = dict(kind='cards', title='核对安排', items=items)
        spec = dict(grid=dict(rows=[gallery,cards]), source='工作记录')
        first,_ = grid.plan(spec, 673200)
        second,_ = grid.plan(spec, 673200)
        self.assertEqual(first, second)
        self.assertEqual(first[0][1].y, first[1][1].y)
        self.assertEqual(first[1][0]['title'], '核对安排')
        self.assertGreater(first[0][1].w, 280)

    def test_cards_borrow_width_only_when_needed(self):
        def card(count):
            return dict(title='交接', content=[dict(lvl='h3',text='核' * count)])
        def slots(cards):
            return generate._card_slots(cards, '1x4', generate.PAGE_W, generate.PAGE_H, 673200, 479425)
        even = slots([card(80)] * 4)
        self.assertLess(max(s.width for s in even) - min(s.width for s in even), 4)
        items = [card(155), card(98), card(100), card(105)]
        fitted = slots(items)
        self.assertGreater(fitted[0].width, even[0].width)
        self.assertEqual(fitted[-1].x + fitted[-1].width, generate.PAGE_W - 479425)
        for i, slot in enumerate(fitted):
            self.assertLessEqual(generate._card_lines(items[i], slot.width) * generate.BODY_LINE + 91440, slot.text_height)
            if i:
                self.assertEqual(slot.x - fitted[i-1].x - fitted[i-1].width, generate.CARD_GUTTER)

    def test_labeled_board_and_narrow_metric_column(self):
        board = dict(kind='board', title='进度', categories=['启动','复核'],
                     items=[dict(label='进度', cells=['拟定计划','核对结果'])])
        page = dict(purpose='compose', title='交付', banner='按月核对', source='月报', grid=board)
        normalized = outline_v2.normalize_validate_outline(dict(slides=[page]))[0]['slides'][0]
        self.assertEqual(normalized['grid']['periods'], ['启动','复核'])
        tiles = dict(kind='numbers', weight=2, items=[dict(label='订单', value=3456, unit='件', note='上月完工')]*2)
        plot = dict(kind='column', weight=5, title='年度进度', categories=['去年','今年'],unit='单',values=[5,6])
        notes = dict(kind='case', weight=3, items=[dict(label='核对', text='按月复查交接记录')]*2)
        spec = dict(grid=dict(cols=[tiles,plot,notes]), source='台账')
        boxes,_ = grid.plan(spec, 673200)
        self.assertEqual([item['kind'] for item, _ in boxes], ['numbers','column','case'])
        self.assertLess(boxes[0][1].y, boxes[1][1].y)

    def test_renaming_does_not_reset_managed_task(self):
        with tempfile.TemporaryDirectory() as folder, patch.dict(os.environ, CTUT_TASK_DIR=folder):
            root = Path(folder)
            path = root / 'outline.json'
            path.write_text(json.dumps({'slides': [{'purpose': 'D1', 'cards': []}]}))
            deliver.run('A', path, root / 'job')
            renamed = root / 'second.json'
            renamed.write_text(path.read_text())
            with self.assertRaisesRegex(ValueError, '绑定'):
                deliver.run('A', renamed, root / 'job2')
            (root/'job').rename(root/'archived')
            with patch.dict(os.environ):
                os.environ.pop('CTUT_TASK_DIR')
                with self.assertRaisesRegex(ValueError,'绑定|缺失'):
                    deliver.run('A', path, root/'job')

    def test_panel_and_plot_title(self):
        item = dict(kind='chart', title='核对依据', chart=dict(title='月度件数', type='column',
                    categories=['三月','四月'],series=[dict(name='数量',values=[4,6])]))
        page = dict(purpose='compose',title='交付',banner='按月核对',source='月报',grid=item)
        normalized = outline_v2.normalize_validate_outline(dict(slides=[page]))[0]['slides'][0]
        self.assertEqual(normalized['grid']['title'], '核对依据')
        self.assertEqual(normalized['grid']['chart']['title'], '月度件数')

    def test_vertical_shares(self):
        part = dict(kind='shares',title='客户构成',stub='分组',categories=['占比'],
                    rows=[dict(label='本地',values=[60]),dict(label='异地',values=[40])])
        page = dict(purpose='compose',title='构成',banner='按区域统计',source='台账',grid=part)
        spec = outline_v2.normalize_validate_outline(dict(slides=[page]))[0]['slides'][0]
        self.assertEqual(spec['grid']['categories'],['本地','异地'])
        self.assertEqual(spec['grid']['rows'][0]['values'],[60,40])

    def test_table_and_units(self):
        table = dict(kind='matrix', stub='组别', table_title='月度进展', categories=['订单','验收'],
                     rows=[dict(label=str(i), values=['8','6']) for i in range(12)])
        specs = dict(facts=[dict(id='count', metric='验收', subject='全组', status='实际',
                               period='当月', unit='项', value=72, source='月报')],
                     slides=[dict(purpose='compose', title='验收{{count}}项', source='月报',
                                  banner='分组核对', grid=table)])
        page = outline_v2.normalize_validate_outline(specs, strict=True)[0]['slides'][0]
        self.assertEqual(page['title'],'验收72项')
        self.assertEqual(grid.plan(page,673200)[0][0][0]['title'],'月度进展')

    def test_rank_ties_and_wrong_claim(self):
        page = dict(title='甲组退回率最低', grid=dict(kind='matrix', stub='组别', title='各组统计',
                    categories=['退回率','单量'], rows=[dict(label=k,values=[v,'30'])
                    for k,v in [('甲组','10%'),('乙组','9%'),('丙组','9%')]]))
        self.assertIn('乙组', facts.rank_review([page])[0][0])
        page['title']='丙组退回率最低'
        self.assertFalse(facts.rank_review([page])[0])

    def test_two_line_number_note(self):
        tile = dict(label='订单',value='21',unit='单',note='只统计本月完成初审且已通过复核的订单')
        page = dict(grid=dict(kind='numbers',items=[tile]*4),source='台账')
        self.assertEqual(len(grid.plan(page,673200)[0]),1)

    def test_nested_chart_and_ranking_fit(self):
        trend = dict(kind='line', title='进度', categories=['一月','二月'],unit='单',values=[5,6])
        rank = dict(kind='ranking', title='处理量', unit='单',
                    items=[dict(label=str(i),value=i) for i in range(12)])
        flow = dict(kind='chain', items=[dict(label='复核', text='按月跟踪进度和完成情况')]*3)
        page = dict(grid={'rows':[{'cols':[trend,rank]},flow]},source='月报')
        boxes,_ = grid.plan(page,673200)
        self.assertGreater(boxes[1][1].w,boxes[0][1].w)
