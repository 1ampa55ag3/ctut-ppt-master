import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import deliver
import grid
import outline_v2 as outline


class Revisions(unittest.TestCase):
    def test_formula_and_sets(self):
        rows = [dict(id=key, subject='部门', metric='销量', period=key,
                     status='实际', source='月报', value=v, unit='件')
                for key, v in [('prior', 40), ('now', 50)]]
        spec = dict(facts=rows, calculations=[
            dict(id='growth', op='growth', args=['now', 'prior']),
            dict(id='shared', op='intersection', args=[['甲','乙','乙'], ['乙','丙']], unit='地')],
            slides=[dict(purpose='cover', title='同比{{growth}}，重叠{{shared}}')])
        self.assertEqual(outline.normalize_validate_outline(spec)[0]['slides'][0]['title'], '同比25%，重叠1地')
        rows[0]['unit'] = '万件'
        with self.assertRaisesRegex(ValueError, '单位'):
            outline.normalize_validate_outline(spec)

    def test_same_groups_different_views(self):
        groups = [dict(title=name, points=[dict(label='交付', text='核定实际成本'),
                    dict(label='验收', text='按合同复核')]) for name in ('甲区','乙区')]
        for kind, expected in [('D1','cards'),('D2','ruled'),('matrix','compose')]:
            page = dict(purpose=kind, title='资源', groups=groups, banner='先核实订单。')
            if kind == 'matrix':
                page['source'] = '月报'
            item = outline.normalize_validate_outline(dict(slides=[page]), strict=True)[0]['slides'][0]
            self.assertEqual(item['purpose'], expected)
            self.assertIn('核定实际成本', str(item))
            self.assertEqual(item['banner'],'先核实订单')

    def test_preflight_and_budget(self):
        with tempfile.TemporaryDirectory() as folder, patch.object(deliver.qa, 'find_soffice', return_value=None):
            root = Path(folder)
            path = root/'outline.json'
            job = root/'job'
            path.write_text(json.dumps(dict(slides=[dict(purpose='D1',cards=[]),
                                dict(title='进度',purpose='D3',content=[dict(text='项目'*2500)])])))
            bad = deliver.run('A',path,job)
            self.assertEqual({a['page'] for a in bad['actions']},{1,2})
            self.assertFalse(bad['stop'])
            for idx in (1,2,3):
                path.write_text(json.dumps(dict(slides=[dict(purpose='cover',title='经营'+str(idx))])))
                if idx==3:
                    with self.assertRaisesRegex(ValueError, '上限|绑定'):
                        deliver.run('A',path,root/'moved')
                else:
                    result = deliver.run('A',path,job)
                    self.assertEqual(result['attempt'],idx)
                    self.assertTrue(result['selected'])

    def test_compact_composition(self):
        parts = [dict(kind='numbers',items=[dict(label='验收',value=9,unit='户',note='当月')]),
                 dict(kind='cards',items=[dict(title=s,points=[dict(label='安排',text='核对项目交付节点')]) for s in ['项目','运维']])]
        page = dict(purpose='compose',title='交付计划',source='工作清单',banner='按合同交付',parts=parts)
        result = outline.normalize_validate_outline({'slides':[page]},strict=True)[0]['slides'][0]
        self.assertEqual([p['kind'] for p,b in grid.plan(result,673200)[0]],['numbers','cards'])
        self.assertGreaterEqual(len(grid.RECIPES),12)

    def test_conflicting_claims(self):
        for t,b in [('本地规模领先','口径不同不可直比'),('十分钟前获批','作出批准或者不予批准的决定')]:
            self.assertTrue(outline.review_wording(t, '', b))

    def test_summary_arithmetic(self):
        self.assertTrue(outline.review_wording('两地重叠三项', '', '甲、乙同时入选'))
        self.assertFalse(outline.review_wording('两地重叠二项', '', '甲、乙同时入选'))
        self.assertTrue(outline.review_wording('接近翻番', '', '由40单增至100单'))
        self.assertFalse(outline.review_wording('接近翻番', '', '由40单增至80单'))

    def test_second_invalid_preflight_stops(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            path = root/'draft.json'
            for i in range(2):
                path.write_text(json.dumps(dict(slides=[dict(purpose='D1', title=str(i), cards=[])])))
                result = deliver.run('A',path,root/'job')
                self.assertEqual(result['stop'], i == 1)
                self.assertEqual(deliver.run('A',path,root/'job'), result)
            path.write_text('{}')
            with self.assertRaisesRegex(ValueError, '上限'):
                deliver.run('A',path,root/'job')

    def test_qualified_inputs(self):
        facts = [dict(id=x, metric='人数', period=x, subject='服务组', unit='人', source='月报',
                      value=5, status='实际') for x in ['a','b']]
        spec = dict(facts=facts, calculations=[dict(op='diff',id='delta',args=['a','b'])],
                    slides=[dict(purpose='cover',title='变化{{delta}}')])
        facts[0]['qualifier'] = '超过'
        with self.assertRaisesRegex(ValueError,'限定'):
            outline.normalize_validate_outline(spec)
        del facts[0]['qualifier']
        facts[0]['basis'] = '含借调'
        with self.assertRaisesRegex(ValueError,'口径'):
            outline.normalize_validate_outline(spec)
