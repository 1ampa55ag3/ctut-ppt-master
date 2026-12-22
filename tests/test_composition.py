import sys, unittest, tempfile
from pathlib import Path
from unittest.mock import patch
from PIL import Image
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import generate as g
import inspect_qa as qa
import outline_v2 as o
import layout_guard as guard

class CompositionTests(unittest.TestCase):
    def setUp(self):
        self.s={'purpose':'compose','title':'统计期比较','banner':'各期的金额与笔数变化方向相反。','source':'测试口径',
                'panels':[dict(kind='column',title='金额',unit='亿元',categories=['甲','乙','丙'],
                               values=[3,6,5], rows=[dict(label='笔数',values=[4,3,5])])],
                'findings':[dict(label='统计范围',text='按各期成交口径计算。'),dict(label='差异',text='成交量与金额分别记录。')]}
    def check(self):
        return o.normalize_validate_outline({'slides':[self.s]},strict=True)[0]['slides'][0]
    def test_compose_supported(self):
        self.assertEqual(self.check()['purpose'],'compose')
    def test_guard(self):
        self.s['panels'][0]['width']=8
        with self.assertRaises(ValueError):guard.check_inputs({'slides':[self.s]})
    def test_bad_row(self):
        self.s['panels'][0]['rows'][0]['values'].pop()
        with self.assertRaisesRegex(ValueError,'列数'):self.check()
    def test_bad_numbers(self):
        self.s['panels'][0]['values'][0]=True
        with self.assertRaisesRegex(ValueError,'数值'):self.check()
    def test_no_source(self):
        self.s['source']=' '
        with self.assertRaisesRegex(ValueError,'来源'):self.check()
    def test_duplicate_findings(self):
        self.s['findings'][1]['text']=self.s['findings'][0]['text']
        with self.assertRaisesRegex(ValueError,'重复'):self.check()
    def test_overflow(self):
        self.s['findings'][1]['text']='长段落'*300
        with self.assertRaisesRegex(ValueError,'容纳|超过|超出|过长'):g._overflow_reason(self.check())
    def test_old_threshold(self):
        with tempfile.TemporaryDirectory() as t, patch.object(qa,'_card_fill',return_value=[.65]):
            p=Path(t)/'a.png'
            Image.new('RGB',(160,90),'#666666').save(p)
            issues,_=qa.visual_qa([p],1,[{'summary':{}}])
            self.assertTrue(any(v['rule']=='card_fill' for v in issues))
    def test_no_hidden_panel(self):
        self.s['purpose']='D1'
        with self.assertRaisesRegex(ValueError,'panels'):self.check()
    def test_rate_denominator(self):
        p=self.s['panels'][0]
        p['change']='relative'
        p['values'][-2]=0
        with self.assertRaisesRegex(ValueError,'分母'):self.check()
    def test_unbalanced_shares(self):
        self.s['panels']=[dict(kind='shares',title='阶段',stub='类别',categories=['A','B'],rows=[
            {'label':'一','values':[41,30]},{'label':'二','values':[60,40]}])]
        with self.assertRaisesRegex(ValueError,'合计'):self.check()
    def test_matrix_is_not_optional_padding(self):
        self.s['panels'][0]['rows'].append({'label':'未提供','values':['','','']})
        with self.assertRaisesRegex(ValueError,'空白'):self.check()
    def test_reject_too_few_evidence(self):
        p=self.s['panels'][0]
        self.s.pop('findings')
        p.pop('rows')
        self.assertFalse(g._slide_density_result(self.check(),1)['ok'])
    def test_do_not_omit_legacy_text(self):
        self.s['content']=[{'text':'正文'}]
        with self.assertRaisesRegex(ValueError,'content'):self.check()
    def test_contiguous_whitespace(self):
        with tempfile.TemporaryDirectory() as t:
            p=Path(t)/'b.png'
            im=Image.new('RGB',(960,540),'white')
            im.paste('#382b25',(30,130,930,300))
            im.paste('#382b25',(30,504,400,508))
            im.save(p)
            issues,_=qa.visual_qa([p],1,[{'summary':{'has_body':True,'page_size':[g.PAGE_W,g.PAGE_H],'card_boxes':[]}}])
            self.assertTrue(any(v['rule']=='body_gap' for v in issues))
    def test_chart_and_comparison_can_be_paired(self):
        import composition
        self.s['panels'][0].pop('rows')
        self.s['panels'].append(dict(kind='matrix',stub='指标',title='同口径比较',
            categories=['甲','乙','丙'],rows=[dict(label='业务量',values=[2,3,4]),dict(label='交易量',values=[2,2,1])]))
        parts,_,_=composition.plan(self.check(),673200)
        self.assertGreater(parts[1]['band'].w,parts[0]['band'].w)
    def test_no_sparse_chart_under_l3(self):
        p=self.s['panels'][0]
        p.pop('rows')
        self.s['findings'][0]['text']='同一段说明应优先说明对象及比较期。'*4
        with patch.object(g,"log"), self.assertRaises(SystemExit):
            g.validate_outline_density([self.check()],strict=True,density_level='L3')
    def test_one_finding_does_not_require_filler(self):
        import composition
        self.s['findings'].pop()
        areas, notes, src = composition.plan(self.check(),673200)
        self.assertEqual(len(notes),1)
        self.assertGreater(notes[0].y,areas[0]['band'].y)
    def test_mismatched_bar_rows(self):
        import composition
        self.s['panels'][0].pop('rows')
        self.s['panels'][0]['kind']='bar'
        self.s['panels'].append(dict(kind='matrix',stub='指标',title='同口径比较',categories=['现值','目标'],
            rows=[dict(label=n,values=[2,3]) for n in ['乙','甲','丙']]))
        with self.assertRaisesRegex(ValueError,'相同顺序'):composition.plan(self.check(),673200)
    def test_solo_short_series_needs_comparison_in_l3(self):
        self.s.pop('findings')
        p=self.s['panels'][0]
        p.pop('rows')
        p['categories']=list('甲乙丙丁戊己')
        p['values']=list(range(6))
        with patch.object(g,'log'),self.assertRaises(SystemExit):
            g.validate_outline_density([self.check()],strict=True,density_level='L3')
    def test_no_placeholder_source(self):
        self.s['source']='<出处>'
        with self.assertRaisesRegex(ValueError,'来源'):self.check()
