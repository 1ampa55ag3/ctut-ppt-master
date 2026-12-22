"""Pack independent evidence blocks into the existing D area, in PowerPoint points."""
import math
from decimal import Decimal
from dataclasses import dataclass
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import (XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE,
                             XL_TICK_LABEL_POSITION, XL_TICK_MARK)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt
from theme_tokens import CTUT_COLORS as C
from layout_guard import PAGE_W, D_BOTTOM, body_top

PLOTS = {'column': XL_CHART_TYPE.COLUMN_CLUSTERED, 'bar': XL_CHART_TYPE.BAR_CLUSTERED,
         'line': XL_CHART_TYPE.LINE_MARKERS}
RED, GRAY, INK = C['telecom_red'], C['muted'], C['ink']
U = 12700
FONT = '微软雅黑'


def _num(v):
    return type(v) in (int, float) and abs(v)<1e15 and math.isfinite(v)


def _real(v):
    return isinstance(v, str) and v.strip() and not (v.strip().startswith(('<','＜')) and v.strip().endswith(('>','＞'))) and v.strip() not in ('待补充', '示例', '待填', '待核', '来源', '略', 'TBD', '...')


def _need(test, msg):
    if not test:
        raise ValueError(msg)


def _keys(obj, allowed, who):
    extra = set(obj) - set(allowed.split())
    _need(not extra, f'{who} 请核对未识别字段 {", ".join(sorted(extra))}')


def _distinct(entries, name):
    _need(isinstance(entries, list) and all(_real(t) for t in entries), name+'须为文字数组。')
    _need(len(set(t.strip() for t in entries)) == len(entries), name+'重复。')


def validate(spec, number):
    tag = f'P{number} 组合页'
    _keys(spec, 'purpose title section_titles subtitle banner panels findings source arrangement', tag)
    _need(_real(spec.get('title')),tag+'请提供页面标题。')
    _need(_real(spec.get('source')) and not any(v in spec['source'] for v in ('<','>','待填','待补充')), tag+'须写明来源、统计期或判断依据。')
    _need(_real(spec.get('banner')), tag+'须提供横幅结论。')
    _need(not spec.get('subtitle') or not spec.get('section_titles'),tag+'只填一种章节字段。')
    panels, notes = spec.get('panels'), spec.get('findings', [])
    _need(isinstance(panels, list) and 1 <= len(panels) <= 3, tag+'使用 1–3 个 panels。')
    _need(isinstance(notes, list) and len(notes)<=3,tag+'findings 使用 1–3 项或省略。')
    for note in notes:
        _need(isinstance(note,dict) and set(note)=={'label','text'} and all(_real(v) for v in note.values()), tag+'解读需 label、text。')
    _distinct([''.join(v.split()).rstrip('。.!！') for v in [spec['banner'],spec['title']]+[t['text'] for t in notes]],tag+'标题、解读与横幅')
    _distinct([v['label'] for v in notes], tag+'解读小标题')
    order = spec.get('arrangement','auto')
    _need(order in ('auto','below','beside'),tag+'arrangement 仅支持 auto、below、beside。')
    if order=='beside':
        _need(len(panels)==1 and notes, tag+'侧栏适合一个证据区搭配解读。')
    for i,p in enumerate(panels,1):
        who=f'{tag} 第{i}组'
        _need(isinstance(p,dict) and _real(p.get('title')),who+'缺少 title。')
        kind=p.get('kind')
        _need(isinstance(kind,str) and kind in (*PLOTS,'pairs','matrix','stages','shares'),who+'请检查 kind。')
        cols=p.get('categories',[])
        _distinct(cols,who+'分类')
        rows=p.get('rows',[])
        _need(isinstance(rows,list),who+'rows 需要数组。')
        if kind in PLOTS:
            _keys(p,'kind title categories unit values decimals rows focus change',who)
            vals=p.get('values')
            _need(2<=len(cols)<=10 and _real(p.get('unit')),who+'图表需单位与 2–10 个分类。')
            _need(isinstance(vals,list) and len(vals)==len(cols) and all(_num(v) for v in vals),who+'数值须有限且与分类列数相同。')
            _need(not rows or (kind=='column' and len(rows)<=3),who+'仅柱图支持 1–3 行附表。')
            if kind=='column' and rows:
                _need(min(vals)>=0,who+'对齐附表仅支持非负值，请将负值改用普通图或矩阵。')
            if 'change' in p:
                _need(rows and p['change']=='relative',who+'相对变化只用于按时间排列的柱图附表。')
                _need(vals[-2]>0,who+'相对变化需要正分母。')
                _need(abs((vals[-1]/vals[-2]-1)*100)<10000,who+'相对变化过大，改写绝对差。')
            if 'focus' in p:
                _need(p['focus'] in cols and kind!='line',who+'focus 须为柱图或条图中已有的分类。')
        else:
            _keys(p,'kind title categories rows'+(' decimals' if kind=='pairs' else ' stub focus'),who)
            _need(len(panels)==1 or (kind=='matrix' and len(panels)==2 and
                any(isinstance(other,dict) and str(other.get('kind')) in PLOTS for other in panels)),
                who+'表格可配一幅图，阶段、占比和成对比较独立使用。')
            if kind=='pairs':
                _need(len(cols)==2 and 3<=len(rows)<=9,who+'两组百分比对照需要两列、3–9 行。')
            else:
                minimum = 1 if kind == 'shares' else 2
                _need(2<=len(cols)<=5 and minimum<=len(rows)<=12,who+f'需要 2–5 列、{minimum}–12 行。')
                _need(_real(p.get('stub')),who+'请用 stub 命名首列。')
        if kind in PLOTS or kind=='pairs':
            d=p.get('decimals',0)
            _need(type(d)==int and 0<=d<=3,who+'decimals 取 0–3。')
            if kind=='pairs':_need(d<=2,who+'百分数对照最多保留两位小数。')
            nums=p['values'] if kind in PLOTS else []
            _need(all(round(v,d)==v for v in nums),who+'标值精度不足，请按原数据填写 decimals。')
        for row in rows:
            _need(isinstance(row,dict) and set(row)=={'label','values'} and _real(row['label']),who+'每行仅用 label 和 values。')
            values=row['values']
            _need(isinstance(values,list) and len(values)==len(cols),who+'表格列数需要与分类一一对应。')
            if kind=='shares':
                _need(all(_num(v) and 0<=v<=100 for v in values),who+'比例需要 0–100 数值。')
                _need(abs(sum(values)-100)<=1.001,who+'各行占比合计应在 99%–101% 内。')
            elif kind=='pairs':
                _need(all(_num(v) and 0<=v<=100 and round(v,d)==v for v in values),who+'请按百分数填写两组 0–100 的数值，核对精度。')
            else:
                _need(all(_num(v) or _real(v) for v in values),who+'含空白或无效数据。')
        labels=[r['label'] for r in rows]
        _distinct(labels,who+'行名')
        if 'focus' in p and kind not in PLOTS:
            _need(p['focus'] in labels,who+'focus 须指向已有行名。')
    _distinct([p['title'] for p in panels],tag+'图题')
    for i,p in enumerate(panels):
        for prior in panels[:i]:
            if set(p['categories'])==set(prior['categories']):
                _need(p['categories']==prior['categories'],tag+'相同分类必须按相同顺序。')
    for i,p in enumerate(panels):
        _need(not any({k:v for k,v in p.items() if k not in ('title','focus','kind','decimals')} ==
                      {k:v for k,v in other.items() if k not in ('title','focus','kind','decimals')}
                      for other in panels[:i]),tag+'不同图重复同一组数据，请合并。')


def metrics(spec):
    pp=spec['panels']
    cells=sum(len(p.get('values',[]))+sum(len(r['values']) for r in p.get('rows',[])) for p in pp)
    prose=[n['text'] for n in spec.get('findings',[])]
    prose += [v for p in pp for r in p.get('rows',[]) for v in r['values'] if isinstance(v,str)]
    return cells, sum(len(''.join(t.split())) for t in prose if any(c.isalpha() for c in t))


def units(text):
    return sum(1 if not c.isascii() else .58 for c in str(text))


def lines(text,w,sz):
    return sum(max(1,math.ceil(units(t)*sz/(w-3))) for t in str(text).split('\n'))


@dataclass(frozen=True)
class Box:
    x:float
    y:float
    w:float
    h:float

    def emu(self):
        x,y,x2,y2=[round(v*U) for v in (self.x,self.y,self.x+self.w,self.y+self.h)]
        return x,y,x2-x,y2-y


def _split(b,n,gap=19):
    w=(b.w-gap*(n-1))/n
    return [Box(b.x+i*(w+gap),b.y,w,b.h) for i in range(n)]


def _distribute(needed,total,reason):
    extra=total-sum(needed)
    _need(extra>=-0.01,f'{reason}超过可用高度约 {max(1,math.ceil(-extra))} 磅，请改分组或拆页。')
    return [h+extra/len(needed) for h in needed]


PLOT_ROW_MIN = 23


def _matrix_columns(panel, available, size):
    headers = panel['categories']
    rows = panel['rows']
    minima = [max(52, units(t)*14+17) for t in headers]
    _need(sum(minima) <= available, '表头超过可用宽度。')
    demand = [max(units(row['values'][i]) for row in rows) for i in range(len(headers))]
    weights = [math.sqrt(max(3, v)) for v in demand]
    slack = available - sum(minima)
    weighted = [base + slack*w/sum(weights) for base,w in zip(minima, weights)]
    even = [available/len(headers)] * len(headers)
    # Allocate scarce space to multi-line columns before spreading the remainder.
    proportional = [base + slack * v / max(1, sum(demand)) for base,v in zip(minima,demand)]
    candidates = [weighted, proportional] if sum(demand) else [weighted]
    if min(even) >= max(minima):
        candidates.insert(0, even)

    def required(widths):
        padding = max(2.5, min(6, 9 - len(rows)))
        return [max(lines(v,w-15,size) for v,w in zip(row['values'], widths))*size*1.46+padding
                for row in rows]

    best = min(candidates, key=lambda widths: sum(required(widths)))
    return best, required(best)


def _layout(spec,bh,side,canvas=None):
    left=spec.get('_guide_margin',479425)/U
    top=body_top(bh)/U
    canvas=canvas or Box(left,top,PAGE_W/U-left*2,(D_BOTTOM/U-top)-23)
    panels,notes=spec['panels'],spec.get('findings',[])
    _need(lines(spec['source'],canvas.w,10.5)==1,'页底来源过长，请将链接及计算明细另附。')
    main=canvas
    boxes=[]
    if notes:
        if side:
            nw=min(canvas.w*.395,max(canvas.w*.318,max(units(t['label']) for t in notes)*16+15))
            main=Box(left,top,canvas.w-nw-25,canvas.h)
            start=left+main.w+25
            hs=_distribute([35+lines(n['text'],nw,14)*20.8 for n in notes],canvas.h,'侧栏解读')
            y=top
            for h in hs:
                boxes.append(Box(start,y,nw,h)); y+=h
        else:
            ww=_split(canvas,len(notes))
            nh=36+max(lines(n['text'],b.w,14)*20.6 for n,b in zip(notes,ww))
            nh=max(nh,canvas.h*(.20 if len(notes)==1 else .277))
            boxes=[Box(b.x,top+canvas.h-nh,b.w,nh) for b in ww]
            main=Box(left,top,canvas.w,canvas.h-nh-13)
        for b,n in zip(boxes,notes):
            _need(lines(n['label'],b.w,16)==1,'解读小标题超过一行。')
    out=[]
    areas=_split(main,len(panels))
    if len(panels)==2 and any(p['kind']=='matrix' for p in panels):
        idx=next(i for i,p in enumerate(panels) if p['kind']=='matrix')
        tab=panels[idx]
        stub=max(88,max(units(v)*14+18 for v in [tab['stub']]+[r['label'] for r in tab['rows']]))
        total=main.w-19
        tw=max(total*.56,stub+len(tab['categories'])*100)
        _need(total-tw>=260,'表格过宽，请减少并列列数或独立成页。')
        first=tw if idx==0 else total-tw
        areas=[Box(left,top,first,main.h),Box(left+first+19,top,total-first,main.h)]
    for p,b in zip(panels,areas):
        _need(lines(p['title'],b.w,16)==1,'组标题过长，请精简。')
        content=Box(b.x,b.y+32,b.w,b.h-32)
        kind=p['kind'];n=len(p['categories']);rows=p.get('rows',[])
        part={'band':b,'content':content}
        if kind in PLOTS:
            _need(units(p['title'])*16+units(p['unit'])*12+24 < b.w,'图题与单位超过栏宽。')
            if rows:
                stub=max([100 if 'change' in p else 74]+[units(r['label'])*12+12 for r in rows])
                cw=(b.w-stub)/n
                row_count = 1 + len(rows)
                th = max(PLOT_ROW_MIN * row_count, min(29 * row_count, content.h - 142))
                _need(cw>=41 and all(lines(s,cw-6,12)==1 for s in p['categories']+[v for r in rows for v in r['values']]),'附表列数或单元格文字超过可用宽度。')
                part['table']=Box(b.x,b.y+b.h-th,b.w,th)
                part['stub']=stub
                content=Box(b.x+stub,content.y,b.w-stub,content.h-th)
            elif kind!='bar':
                _need(all(lines(c,b.w/n-6,11.5)==1 for c in p['categories']),'分类名超过单列宽度，建议横条图。')
            else:
                _need(max(units(c)*12 for c in p['categories'])<=b.w*.43,'横条标签过长。')
            _need(content.h>=max(142, n*26 if kind=='bar' else 0),'原生图表容纳不下，少放一组或精简解读。')
            if kind=='bar':
                _need(max(len(f"{v:,.{p.get('decimals',0)}f}") for v in p['values'])*7.4+4<=
                      (content.w-max(units(c)*12 for c in p['categories']))*.21,'横条末端数值标签过长，请换算单位。')
            _need(kind=='bar' or max(len(f"{v:,.{p.get('decimals',0)}f}") for v in p['values'])*7+8<=content.w/n,'图表数值标签过长。')
            part['plot']=content
        elif kind=='pairs':
            _need(content.h>=30+len(rows)*28 and content.w*.159>=84,'对照行数超过可用空间。')
            _need(all(lines(c,content.w*.155,12)==1 for c in p['categories']) and
                  all(lines(r['label'],content.w*.30,13)==1 for r in rows),'成对比较的行名或列名过长。')
        else:
            stub=max(88,max(units(t)*14+18 for t in [p['stub']]+[r['label'] for r in rows]))
            size=14 if n<=4 and len(rows)<=6 else 13
            hh=38 if kind=='stages' else 34
            widths, needed = _matrix_columns(p,b.w-stub,size)
            part.update(stub=stub,size=size,widths=widths,heights=[hh]+_distribute(needed,content.h-hh,'矩阵内容'))
        out.append(part)
    if len(panels)==2 and {p['kind'] for p in panels}=={'bar','matrix'}:
        k=next(i for i,p in enumerate(panels) if p['kind']=='bar')
        tab=panels[1-k]
        labels=[r['label'] for r in tab['rows']]
        cats=panels[k]['categories']
        if set(labels)==set(cats):
            _need(cats==labels,'横条图与表格对象相同，请按相同顺序排列。')
            hs=out[1-k]['heights']
            if max(hs[1:])-min(hs[1:])<.01:
                b=out[k]['plot']
                _need(b.h-hs[0]>=max(142,len(cats)*26),'图表共用行高时高度不足。')
                out[k]['plot']=Box(b.x,b.y+hs[0],b.w,b.h-hs[0])
    return out,boxes,Box(left,D_BOTTOM/U-17,canvas.w,17)


def plan(spec,bh):
    order=spec.get('arrangement','auto')
    if order!='auto' or len(spec['panels'])!=1 or not spec.get('findings'):
        return _layout(spec,bh,order=='beside')
    p=spec['panels'][0]
    side=len(spec['findings'])>1 and p['kind'] in ('pairs','bar','line','column') and len(p['categories'])<=7
    try:
        return _layout(spec,bh,side)
    except ValueError as e:
        try:
            return _layout(spec,bh,not side)
        except ValueError as alt:
            raise ValueError(f'两种布局均放不下。{e} {alt}') from alt

def _rgb(v):
    return RGBColor.from_string(v)


def _write(frame,value,size,color,bold=False,align=PP_ALIGN.LEFT,spacing=1.0):
    frame.clear()
    frame.auto_size=MSO_AUTO_SIZE.NONE
    frame.word_wrap=True
    frame.vertical_anchor=MSO_ANCHOR.MIDDLE
    for i,line in enumerate(str(value).split('\n')):
        q=frame.add_paragraph() if i else frame.paragraphs[0]
        q.space_before=q.space_after=Pt(0); q.line_spacing=spacing; q.alignment=align
        r=q.add_run();r.text=line;r.font.name=FONT;r.font.size=Pt(size)
        r.font.bold=bold;r.font.color.rgb=_rgb(color)
        pr=r._r.get_or_add_rPr()
        ea=OxmlElement('a:ea');ea.set('typeface',FONT);pr.append(ea)


def _label(slide,name,b,value,sz,color=INK,strong=False,align=PP_ALIGN.LEFT,body=False):
    s=slide.shapes.add_textbox(*b.emu());s.name='组合·'+name
    f=s.text_frame
    f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0
    _write(f,value,sz,color,strong,align,1.21 if body else 1.)
    if body:f.vertical_anchor=MSO_ANCHOR.TOP
    return s


def _mark(slide,b,color,round_dot=False):
    s=slide.shapes.add_shape(MSO_SHAPE.OVAL if round_dot else MSO_SHAPE.RECTANGLE,*b.emu())
    s.name='组合·对照点' if round_dot else '组合·比较线'
    s.fill.solid();s.fill.fore_color.rgb=_rgb(color);s.line.fill.background()
    s.shadow.inherit=False


def _table(slide,p,b,stub,heights,sz,chart=False,column_widths=None):
    rows=p.get('rows',[])
    n=len(p['categories'])
    data=[[p.get('stub',''),*p['categories']]]+[[r['label'],*r['values']] for r in rows]
    gf=slide.shapes.add_table(len(data),n+1,*b.emu())
    gf.name='组合·图下数据' if chart else '组合·'+('阶段对照' if p['kind']=='stages' else '横向对照')
    t=gf.table;t.first_row=t.horz_banding=t.vert_banding=t.first_col=False
    for child in list(t._tbl.tblPr):t._tbl.tblPr.remove(child)
    column_widths = column_widths or [(b.w-stub)/n]*n
    widths = [round(stub*U)] + [round(w*U) for w in column_widths]
    widths[-1]=b.emu()[2]-sum(widths[:-1])
    for j,w in enumerate(widths):t.columns[j].width=w
    heights=[round(h*U) for h in heights]
    heights[-1]=b.emu()[3]-sum(heights[:-1])
    for i,row in enumerate(data):
        t.rows[i].height=heights[i]
        focus=i>0 and row[0]==p.get('focus')
        for j,v in enumerate(row):
            cell=t.cell(i,j)
            cell.margin_left=Pt(6 if not chart else 2);cell.margin_right=Pt(6 if not chart else 2)
            cell.margin_top=cell.margin_bottom=Pt(0)
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            props=cell._tc.get_or_add_tcPr()
            for edge in ('L','R','T','B'):
                ln=OxmlElement('a:ln'+edge); ln.set('w',str(round(.7*U)))
                if edge=='B':
                    fill=OxmlElement('a:solidFill')
                    cl=OxmlElement('a:srgbClr');cl.set('val',C['line'] if i or chart else C['ochre'])
                    fill.append(cl);ln.append(fill)
                else:ln.append(OxmlElement('a:noFill'))
                props.append(ln)
            cell.fill.solid()
            cell.fill.fore_color.rgb=_rgb('F8F0DC' if focus else C['surface'] if i==0 or (not chart and not j) else 'FFFFFF')
            compact=all(units(t['values'][j-1])<=9 for t in rows) if j else False
            al=PP_ALIGN.CENTER if j and (not i or chart or compact) else PP_ALIGN.LEFT
            highlight = p['kind']=='shares' and i and j and v==max(row[1:])
            if p['kind']=='shares' and i and j:
                cell.fill.fore_color.rgb=_rgb('EAC579' if highlight else 'FFFCF6')
            if p['kind']=='stages' and i==0 and j:
                cell.fill.fore_color.rgb=_rgb(RED)
            _write(cell.text_frame,v,(14 if i==0 and not chart else sz),'FFFFFF' if (i==0 and j and p['kind']=='stages') else RED if focus and j==0 else INK,bool(not i or not j or highlight),al,1.06)


def comparison_height(table):
    if not table:
        return 0
    return (1 + len(table['rows'])) * 29 * U


def validate_comparison(spec, number):
    tag = f'P{number} 图下对照表'
    table = spec['comparison']
    _need(spec.get('purpose') == 'chart' and spec.get('content') or
          spec.get('purpose') == 'single' and spec.get('image') and spec.get('content'),
          tag + '需要单图或图文页及解读。')
    _need(isinstance(table, dict) and set(table) == {'stub', 'categories', 'rows'},
          tag + '须提供 stub、categories 和 rows。')
    names, rows = table['categories'], table['rows']
    _need(isinstance(names, list) and 2 <= len(names) <= 8 and all(_real(v) for v in names),
          tag + '请提供 2–8 项分类。')
    _need(isinstance(rows, list) and 1 <= len(rows) <= 2, tag + '需要 1–2 行对照数据。')
    _distinct(names, tag + '分类')
    cells = list(names)
    labels = [table['stub']]
    for row in rows:
        _need(isinstance(row, dict) and set(row) == {'label', 'values'}, tag + '每行只填 label、values。')
        values = row['values']
        _need(isinstance(values, list) and len(values) == len(names), tag + '请核对列数。')
        cells.extend(values)
        labels.append(row['label'])
    _need(all(_real(v) and units(v) <= 10 for v in labels), tag + '首列需简明标明口径与单位。')
    _distinct(labels[1:], tag + '行名')
    _need(all((_num(v) or _real(v)) and lines(v, 724 / len(names) - 5, 13) == 1 for v in cells),
          tag + '缺值或文字过长，请精简或减少列数。')


def draw_comparison(slide, spec, page_width, page_height):
    margin = spec.get('_guide_margin', 548640)
    table = spec['comparison']
    height = comparison_height(table)
    box = Box(margin / U, (page_height - 360000 - height) / U,
              (page_width - 2 * margin) / U, height / U)
    _table(slide, dict(table, kind='matrix'), box, 154, [29] * (1 + len(table['rows'])), 13, chart=True)
    slide.shapes[-1].name = '图下对照表'


def _plot(slide,p,b,axis_ids):
    kind=p['kind'];cats=p['categories'];values=p['values']
    d=p.get('decimals',0)
    fmt='#,##0'+('.'+'0'*d if d else '')
    data=CategoryChartData();data.categories=cats;data.add_series(p['title'],values,number_format=fmt)
    gf=slide.shapes.add_chart(PLOTS[kind],*b.emu(),data)
    gf.name='组合·原生图表'
    ch=gf.chart; ch.has_title=False;ch.has_legend=False
    ch.font.name=FONT;ch.font.size=Pt(12);ch.font.color.rgb=_rgb(INK)
    plot=ch.plots[0];s=plot.series[0]
    cat,val=ch.category_axis,ch.value_axis
    for ax in (cat,val):
        ax.tick_labels.font.name=FONT;ax.tick_labels.font.size=Pt(12)
        ax.tick_labels.font.color.rgb=_rgb(INK)
        ax.format.line.fill.background()
        ax.major_tick_mark=ax.minor_tick_mark=XL_TICK_MARK.NONE
        ax.has_major_gridlines=False
    val.tick_label_position=XL_TICK_LABEL_POSITION.NONE
    if min(values)>=0 and max(values)>0:
        val.minimum_scale=0
        val.maximum_scale=max(values)*(1.29 if kind=='bar' else 1.22)
    if kind=='bar':
        cat.reverse_order=True
        cat.tick_labels.offset=115
    if p.get('rows'):
        cat.tick_label_position=XL_TICK_LABEL_POSITION.NONE
    if kind!='bar' and not p.get('rows'):
        cat.tick_labels.font.size=Pt(11.5)
    if kind=='line':
        s.smooth=False;s.format.line.color.rgb=_rgb(RED);s.format.line.width=Pt(2.4)
        s.marker.style=XL_MARKER_STYLE.CIRCLE;s.marker.size=7
        s.marker.format.fill.solid();s.marker.format.fill.fore_color.rgb=_rgb(RED)
        s.marker.format.line.color.rgb=_rgb('FFFFFF')
    else:
        plot.gap_width=104 if len(values)<6 else 70
        s.format.fill.solid();s.format.fill.fore_color.rgb=_rgb(C['comparison'] if 'focus' in p else C['gold'])
        s.format.line.fill.background()
        if 'focus' in p:
            pt=s.points[cats.index(p['focus'])]
            pt.format.fill.solid();pt.format.fill.fore_color.rgb=_rgb(RED)
            pt.format.line.fill.background()
    plot.has_data_labels=True;lab=plot.data_labels;lab.show_value=True
    lab.position=XL_LABEL_POSITION.ABOVE if kind=='line' else XL_LABEL_POSITION.OUTSIDE_END
    lab.number_format=fmt;lab.font.size=Pt(13);lab.font.name=FONT;lab.font.bold=True;lab.font.color.rgb=_rgb(INK)
    axis_ids(ch)


def _pairs(slide,p,b):
    names=p['categories'];rows=p['rows'];d=p.get('decimals',0)
    ww=[.30,.158,.225,.158,.159]
    widths=[b.w*v for v in ww]
    h=(b.h-29)/len(rows)
    for i,row in enumerate([None]+rows):
        y=b.y+(29+h*(i-1) if i else 0);rh=h if i else 29
        if i:
            a,c=row['values'];diff=Decimal(str(c))-Decimal(str(a))
            delta=('+' if diff>0 else '')+f'{diff:.{d}f}'
            texts=(row['label'],f'{a:.{d}f}%',None,f'{c:.{d}f}%',delta)
        else:
            texts=('比较项目',names[0],'占比（0–100%）',names[1],'差值（百分点）')
        x=b.x
        for j,(wwid,v) in enumerate(zip(widths,texts)):
            if v is not None:
                _label(slide,'比较项',Box(x,y,wwid,rh-1),v,13 if i else 11.5,
                    RED if j in (3,4) else GRAY if j==1 else INK,j in (0,3,4) or not i,
                    PP_ALIGN.CENTER if j else PP_ALIGN.LEFT)
            else:
                a1,a2=[x+7+(wwid-14)*vv/100 for vv in (a,c)]
                _mark(slide,Box(x+6,y+rh*.5-.5,wwid-12,.9),C['line'])
                if a1!=a2:_mark(slide,Box(min(a1,a2),y+rh*.5-1,abs(a2-a1),2),C['gold'])
                for pos,col,diam in ((a1,GRAY,9),(a2,RED,6 if a1==a2 else 9)):
                    _mark(slide,Box(pos-diam/2,y+(rh-diam)/2,diam,diam),col,True)
            x+=wwid
        _mark(slide,Box(b.x,y+rh-.6,b.w,.6),C['line'])


def draw_panel(slide,p,part,axis_ids,heading=True):
    b=part['band']
    if heading:
        unit=p.get('unit','');uw=units(unit)*12+16 if unit else 0
        _label(slide,'组题',Box(b.x,b.y,b.w-uw,24),p['title'],16,INK,True)
        if unit:_label(slide,'单位',Box(b.x+b.w-uw,b.y,uw,24),unit,12,GRAY,False,PP_ALIGN.RIGHT)
        if p['kind']!='stages':_mark(slide,Box(b.x,b.y+27,b.w,1.35),RED)
    if 'plot' in part:
        _plot(slide,p,part['plot'],axis_ids)
        if 'change' in p:
            v=p['values']
            rate=100*(Decimal(str(v[-1]))/Decimal(str(v[-2]))-1)
            y=part['plot'].y+part['plot'].h*.33
            _label(slide,'较上期',Box(b.x,y,part['stub']-6,22),'较上期变化',13,GRAY)
            _label(slide,'相对变化',Box(b.x,y+24,part['stub']-6,34),f'{rate:+.1f}%',22 if abs(rate)<1000 else 17,RED,True)
        if 'table' in part:
            count = 1 + len(p['rows'])
            _table(slide, p, part['table'], part['stub'], [part['table'].h / count] * count, 12, True)
    elif p['kind']=='pairs':
        _pairs(slide,p,part['content'])
    else:
        _table(slide,p,part['content'],part['stub'],part['heights'],part['size'],column_widths=part['widths'])


def draw(slide,spec,bh,axis_ids):
    parts,boxes,src=plan(spec,bh)
    for p,part in zip(spec['panels'],parts):
        draw_panel(slide,p,part,axis_ids)
    for b,n in zip(boxes,spec.get('findings',[])):
        _mark(slide,Box(b.x,b.y,b.w,1.15),C['gold'])
        _label(slide,'解读标题',Box(b.x,b.y+4,b.w,24),n['label'],16,RED,True)
        _label(slide,'解读正文',Box(b.x,b.y+31,b.w,b.h-31),n['text'],14,INK,body=True)
    _label(slide,'出处',src,spec['source'],10.5,GRAY)
