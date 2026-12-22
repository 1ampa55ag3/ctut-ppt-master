import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image, ImageDraw
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import generate
import grid
import inspect_qa as qa
import outline_v2 as outline


class EditingTests(unittest.TestCase):
    def test_batch_invalid_pages(self):
        with self.assertRaises(ValueError) as err:
            outline.normalize_validate_outline({'slides': [
                {'purpose': 'D1', 'cards': []}, {'purpose': 'D2', 'sections': []},
                {'purpose': 'D3', 'content': 42}]}, strict=True)
        for page in ['P1', 'P2', 'P3']:
            self.assertIn(page, str(err.exception))

    def test_protected_quotations_and_process_language(self):
        self.assertFalse(outline.review_wording('验收', '', '合同要求：按《管理办法》执行。“三道闸门”'))
        for words in ['本次素材未提供收入', '随附《资料摘记.md》', '用三道闸门管住投入', '说白了，先查回款']:
            self.assertTrue(outline.review_wording('经营情况', '', words), words)

    def test_label(self):
        item = {'title':'运营', 'points':[{'label':'回款: ', 'text':'：核对发票'}]}
        outline._normalize_card(item, 'P1')
        self.assertEqual(item['content'][0]['text'], '回款：核对发票')

    def test_fact_reuse(self):
        fact = dict(id='sites', subject='甲', metric='站点', period='上月', value=12,
                    unit='个', status='实绩', source='月报')
        spec = {'facts':[fact], 'slides':[{'title':'建设{{sites}}', 'content':[{'text':'开通{{sites}}'}]},
                {'title':'分布', 'chart':{'categories':['甲'], 'series':[{'name':'数量','values':['{{sites.value}}']}]}}]}
        result, _ = outline.normalize_validate_outline(spec)
        self.assertEqual(result['slides'][0]['title'], '建设12个')
        self.assertEqual(result['slides'][1]['chart']['series'][0]['values'], [12])
        self.assertEqual(spec['slides'][0]['title'], '建设{{sites}}')
        fact['qualifier']='超过'
        with self.assertRaisesRegex(ValueError, '限定'):
            outline.normalize_validate_outline(spec)
        spec['slides'].pop()
        self.assertEqual(outline.normalize_validate_outline(spec)[0]['slides'][0]['title'], '建设超过12个')
        spec['facts'].append(dict(fact,id='other',value=8))
        with self.assertRaisesRegex(ValueError, '冲突'):
            outline.normalize_validate_outline(spec)

    def test_gallery_safe_by_default(self):
        doc=Presentation()
        slide=doc.slides.add_slide(doc.slide_layouts[6])
        items=[]
        with tempfile.TemporaryDirectory() as tmp:
            for w in (240,320):
                path=Path(tmp)/f'{w}.png'
                Image.new('RGB',(w,160),'black').save(path)
                items.append({'src':str(path),'label':'海报'})
            grid._gallery(slide,items,grid.Box(10,10,800,215))
            for pic in [s for s in slide.shapes if s.name=='组合·实景']:
                self.assertLessEqual(max(pic.crop_left,pic.crop_right,pic.crop_top,pic.crop_bottom),0)

    def test_approved_photo_crop_does_not_clip_poster(self):
        doc = Presentation()
        slide = doc.slides.add_slide(doc.slide_layouts[6])
        with tempfile.TemporaryDirectory() as folder:
            items = []
            for width in (300, 360):
                src = Path(folder) / f'{width}.png'
                Image.new('RGB', (width, 180), 'white').save(src)
                items.append({'src':str(src), 'label':'资料'})
            items[1]['fit'] = 'cover'
            grid._gallery(slide, items, grid.Box(10, 10, 800, 215))
            poster, photo = [s for s in slide.shapes if s.name == '组合·实景']
            self.assertEqual(poster.crop_right, 0)
            self.assertGreater(photo.crop_left, 0)
            self.assertAlmostEqual(poster.width, photo.width, delta=2)

    def test_duplicate_bottom_gap(self):
        im=Image.new('RGB',(640,360),'white')
        ImageDraw.Draw(im).rectangle((40,83,577,211),fill='black')
        issues=[]
        qa._body_usage(im,{'page_size':[12192000,6858000],'body_top':1573200},10,issues)
        self.assertEqual([w['rule'] for w in issues],['bottom_gap'])

    def test_small_chart(self):
        spec={'purpose':'chart','chart':{'type':'column','categories':['甲','乙','丙'],
              'series':[{'name':'数量','values':[3,2,4]}]}}
        _,width,height=generate._chart_geometry(spec,generate.PAGE_W,generate.PAGE_H,673200)
        self.assertLess(height,3500000)
        self.assertGreaterEqual(height,qa.MIN_CHART_HEIGHT_EMU)

    def test_delivery_stops_and_preserves(self):
        import deliver
        with tempfile.TemporaryDirectory() as tmp:
            job=Path(tmp)/'work'
            path=Path(tmp)/'outline.json'
            path.write_text(json.dumps({'slides':[{'purpose':'cover','title':'经营专题会'}]}))
            with patch.object(qa,'find_soffice',return_value=None):
                first=deliver.run('A',path,job)
                self.assertTrue(Path(first['selected']).is_file())
                self.assertEqual(deliver.run('A',path,job)['attempt'],1)
                path.write_text('{')
                second=deliver.run('A',path,job)
                self.assertEqual(second['selected'],first['selected'])
                self.assertEqual(second['attempt'],2)
                path.write_text('{}')
                with self.assertRaisesRegex(ValueError, '上限'):
                    deliver.run('A',path,job)

    def test_sparse_draft_is_available_but_requires_review(self):
        import deliver
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)/'outline.json'
            spec = {'slides':[{'purpose':'D3', 'title':'履约', 'banner':'核实续约时间',
                               'content':[{'text':'核对合同。'}]}]}
            path.write_text(json.dumps(spec))
            with patch.object(qa, 'inspect', return_value=dict(verdict='PASS', all_issues=[])):
                state = deliver.run('A',path,Path(tmp)/'job')
            self.assertEqual(state['status'], 'review')
            self.assertTrue(Path(state['selected']).is_file())
            self.assertIn('density', state['actions'][0]['rules'])

    def test_locked_layout_is_preserved(self):
        slide = dict(purpose='cards', layout='2x2', cards=[{'title':'项目', 'content':[{'text':'交付'}]}]*4)
        generate._fit_unpinned_cards(slide, 1, 'L2')
        self.assertEqual(slide['layout'], '2x2')

    def test_rejected_dual_content(self):
        spec = {'purpose':'dual', 'title':'交付', 'sections':[{'content':[{'text':'正文'}]}]*2,
                'content':[{'text':'这段不能丢'}]}
        with self.assertRaisesRegex(ValueError,'两栏'):
            outline.normalize_validate_outline({'slides':[spec]}, strict=True)

    def test_planned_quantity_with_object(self):
        fact = dict(id='sites', subject='甲', metric='站点', period='本年', value=12,
                    unit='个', status='目标', source='计划表')
        spec = {'facts':[fact], 'slides':[{'purpose':'cover','title':'已开通站点{{sites}}'}]}
        with self.assertRaisesRegex(ValueError,'状态'):
            outline.normalize_validate_outline(spec, strict=True)
        spec['slides'][0]['title']='已开通站点数与目标{{sites}}的差距'
        outline.normalize_validate_outline(spec, strict=True)

    def test_fallback_keeps_sources(self):
        import deliver
        fact = dict(id='sites', subject='甲', metric='站点', period='本年', value=12,
                    unit='个', status='实绩', source='首稿来源')
        spec = {'facts':[fact], 'slides':[{'purpose':'cover','title':'已开通站点{{sites}}'}]}
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)/'outline.json'
            job = Path(tmp)/'job'
            path.write_text(json.dumps(spec))
            with patch.object(qa, 'find_soffice', return_value=None):
                first = deliver.run('A',path,job)
            fact['source'] = '改稿来源'
            path.write_text(json.dumps(spec))
            with patch.object(qa, 'inspect', return_value=dict(verdict='FAIL', all_issues=[])):
                second = deliver.run('A',path,job)
            self.assertEqual(second['status'], 'previous_draft')
            self.assertEqual(first['facts'], second['facts'])
            self.assertEqual(first['selected'], second['selected'])
