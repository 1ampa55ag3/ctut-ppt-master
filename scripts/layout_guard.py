"""Built-in master invariants and measured body slots, in PowerPoint EMU."""
from hashlib import sha256
from zipfile import ZipFile

from lxml import etree as ET
from pptx import Presentation
from proofing import disable_proofing

from template_names import ASSETS, BUILTINS, SCRIPTS, TEMPLATES, template_key

PAGE_W, PAGE_H = 12192000, 6858000
D_BOTTOM = PAGE_H - 360000
# Number x/width, chapter x/width, top and last row origins, row height.
TOC_SLOTS = {
    'A2': (2194902, 749021, 3327663, 6669436, 2361363, 4648494, 582805),
    'B2': (3111137, 705394, 3907971, 5172892, 1789610, 4585062, 705394),
}
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'


def body_top(banner_h):
    return max(1080000, 900000 + banner_h)


def toc_rows(code, count):
    if not 2 <= count <= 5:
        raise ValueError('目录需要 2–5 项。')
    first, last, height = TOC_SLOTS[code][-3:]
    step = max(height + 36000, (last - first) / (count - 1))
    return [int(first + i * step) for i in range(count)]


def guide_margin(archive):
    """Read the actual outer master guides. One guide unit is 1/8 pt."""
    master = ET.fromstring(archive.read('ppt/slideMasters/slideMaster1.xml'))
    positions = sorted(int(g.get('pos')) * 12700 // 8
                       for g in master.findall('.//{*}sldGuideLst/{*}guide')
                       if g.get('orient', 'vert') == 'vert')
    if len(positions) < 2 or not 0 < positions[0] < PAGE_W // 2 or positions[0] + positions[-1] != PAGE_W:
        raise ValueError('母版缺少左右对称的正文参考线。')
    return positions[0]


def ruled_geometry(count, subtitles, banner_h, left=457200):
    gap = 360000
    col_width = (PAGE_W - 2 * left - (count - 1) * gap) // count
    top = body_top(banner_h)
    rule = top + (658000 if subtitles else 386000)
    start = rule + 64000
    slots = []
    for i in range(count):
        x = left + i * (col_width + gap)
        width = PAGE_W - left - x if i == count - 1 else col_width
        slots.append({'title': (x, top, width, 310000),
                      'subtitle': (x, top + 310000, width, 282000),
                      'rule': (x, rule, width, 19050),
                      'body': (x, start, width, D_BOTTOM - start)})
    return slots


def protect_output(out, *inputs):
    target = out.resolve()
    if (target in {p.resolve() for p in inputs} or target.suffix.lower() == '.potx'
            or target == SCRIPTS.parent / 'SKILL.md'
            or any(d in target.parents for d in (SCRIPTS, TEMPLATES, SCRIPTS.parent / 'references'))):
        raise ValueError(f'输出路径占用源文件或只读目录：{target.name}。请输出到任务目录。')


def check_assets(key, template, mapping):
    for path, expected in zip((template, mapping), ASSETS[key]):
        if sha256(path.read_bytes()).hexdigest() != expected:
            raise ValueError(f'{BUILTINS[key][0]} 的模板或映射已更改：{path.name}。请使用当前版本的模板与映射。')


def check_inputs(raw):
    """Disallow manual geometry/style overrides. Keep real x/y data in charts and quadrants."""
    reserved = {'font','fontsize','fontfamily','typeface','fontcolor','textcolor','bold','align','alignment',
                'fill','color','background','shadow','gradient','style','styles','master','template',
                'layoutid','slidelayout','placeholder','phidx','header','logo','transform','rotation',
                'margin','indent','linespacing','padding','left','top','width','height','cx','cy','w','h',
                'coordinates','position','guidemargin','x','y','z1','z2','t','s','d','r','g','l','p','f',
                'xcm','ycm','wcm','hcm','textbox','shapes','styleid','masterid','theme'}

    errors = []

    def visit(value, path, role=''):
        if isinstance(value, list):
            for i, child in enumerate(value, 1):
                visit(child, f'{path}[{i}]', role)
        elif isinstance(value, dict):
            for field, child in value.items():
                name = field.lower().replace('_', '').replace('-', '')
                if name in ('x', 'y') and role in ('quadrant', 'chart', 'charts'):
                    continue
                if (role == 'image' and field == 'position') or (role == 'bodies' and field == 'ph_idx'):
                    continue
                if name in reserved:
                    errors.append(f'{path}.{field}: 模板样式和位置由生成器控制，请只填内容字段。')
                child_role = 'quadrant' if field == 'items' and value.get('purpose') == 'quadrant' else field
                visit(child, f'{path}.{field}', child_role)

    if not isinstance(raw, dict):
        return
    if isinstance(raw.get('slides'), list):
        for page, slide in enumerate(raw['slides'], 1):
            visit(slide, f'P{page}')
    visit({key: value for key, value in raw.items() if key != 'slides'}, 'outline')
    if errors:
        raise ValueError('\n'.join(errors))


def chart_axis_error(root):
    """Check the ID graph of a DrawingML plot, including scatter and secondary axes."""
    ns = {'c': CHART_NS}
    plot = root.find('.//c:plotArea', ns)
    if plot is None:
        return ''
    axis_tags = {f'{{{CHART_NS}}}{name}' for name in ('catAx', 'valAx', 'dateAx', 'serAx')}
    axes = [element for element in plot if element.tag in axis_tags]
    declared = [axis.find('c:axId', ns) for axis in axes]
    references = plot.findall('.//c:axId', ns) + [axis.find('c:crossAx', ns) for axis in axes]
    if any(item is None or not item.get('val', '').isdecimal() or int(item.get('val')) > 4294967295
           for item in declared + references):
        return '坐标轴编号须为无符号 32 位整数。'
    ids = {int(item.get('val')) for item in declared}
    if len(ids) != len(declared) or any(int(item.get('val')) not in ids for item in references):
        return '坐标轴编号重复或引用了不存在的轴。'
    return ''


def _master_errors(deck, original, key):
    errors = []
    files = {n for n in original.namelist() if n.startswith(('ppt/slideMasters/', 'ppt/slideLayouts/', 'ppt/media/'))}
    files.add('ppt/theme/theme1.xml')
    if key == 'WRKJ-N':
        files.add('ppt/theme/theme3.xml')
    for part in sorted(files):
        if part not in deck.namelist():
            errors.append(f'模板缺少 {part}')
            continue
        before, after = original.read(part), deck.read(part)
        if before == after:
            continue
        if part.endswith('.rels'):
            def rels(data):
                return sorted(sorted(r.attrib.items()) for r in ET.fromstring(data))
            if rels(before) != rels(after):
                errors.append(f'母版关联被改动 {part}')
        elif part.endswith('.xml'):
            source = ET.fromstring(before)
            if part.startswith(('ppt/slideMasters/', 'ppt/slideLayouts/')):
                disable_proofing(source)
            if ET.tostring(source, method='c14n') != ET.tostring(ET.fromstring(after), method='c14n'):
                title = source.find('{*}cSld')
                label = title.get('name') if title is not None else part
                errors.append(f'{label} 母版、版式或主题样式被改动。')
        else:
            errors.append(f'品牌图或背景被改动 {part}')
    extra = {n for n in deck.namelist() if n.startswith(('ppt/slideMasters/', 'ppt/slideLayouts/'))} - files
    if extra:
        errors.append('成品包含额外的母版或版式。')
    return errors


def _box(shape):
    return (shape.left, shape.top, shape.width, shape.height)


def _check_toc(slide, code, errors):
    nx, nw, tx, tw, _, _, h = TOC_SLOTS[code]
    items = [s for s in slide.shapes if not s.is_placeholder]
    numbers = sorted((s for s in items if s.name.startswith('目录序号')), key=lambda s: s.top)
    titles = sorted((s for s in items if s.name.startswith('目录标题')), key=lambda s: s.top)
    if not 2 <= len(titles) <= 5 or len(numbers) != len(titles) or len(items) != 2 * len(titles):
        errors.append('目录仅允许 2–5 组对应的序号和章节文字。')
        return
    for i, (number, title, y) in enumerate(zip(numbers, titles, toc_rows(code, len(titles))), 1):
        if (abs(number.left - nx) > 1 or _box(number)[1:] != (y, nw, h)
                or _box(title) != (tx, y, tw, h)):
            errors.append(f'目录第{i}行序号或章节框偏离预设位置。')
    if code == 'A2':
        pages = [s for s in slide.shapes if s.is_placeholder]
        if (len(pages) != 1 or _box(pages[0]) != (11763375, 6426200, 428625, 295275)
                or not pages[0]._element.xpath('.//a:fld[@type="slidenum"]')):
            errors.append('P 目录页码必须保留原位自动域。')


def _check_header(slide, code, errors):
    layout = {s.name.partition(' ')[0]: s for s in slide.slide_layout.shapes if s.is_placeholder}
    placeholders = [s for s in slide.shapes if s.is_placeholder]
    if code == 'A5':
        numbers = [p for p in placeholders if p.placeholder_format.idx == 4294967295]
        if (len(numbers) != 1 or _box(numbers[0]) != (11763375, 517525, 428625, 295275)
                or not numbers[0]._element.xpath('.//a:fld[@type="slidenum"]')):
            errors.append('A5 封底须保留原稿右上角自动页码。')
        placeholders = [p for p in placeholders if p.placeholder_format.idx != 4294967295]
    for role, anchor in layout.items():
        if role not in ('Z1','Z2','T','P','F'):
            continue
        matches = [s for s in placeholders if s.placeholder_format.idx == anchor.placeholder_format.idx]
        if len(matches) != 1:
            errors.append(f'{role} 应绑定原占位符 #{anchor.placeholder_format.idx}。')
            continue
        shape = matches[0]
        node = shape._element
        if shape.placeholder_format.type != anchor.placeholder_format.type or _box(shape) != _box(anchor):
            errors.append(f'{role} 原占位符类型或位置已改变。')
        if node.xpath('./p:spPr/*|./p:style'):
            errors.append(f'{role} 应继承版式位置和外观。')
        if role in ('Z1','Z2'):
            props = node.xpath('./p:txBody/a:p/a:pPr')
            align = 'ctr' if code == 'A3' else 'just'
            if (len(props) != 1 or props[0].get('algn') != align or
                    any(props[0].get(k) != '0' for k in ('marL','marR','indent')) or
                    not props[0].xpath('./a:buNone') or len(shape.text) > 6 or shape.text != shape.text.strip()
                    or node.xpath('.//a:br|./p:txBody/a:p[2]') or '\t' in shape.text):
                errors.append(f'{role} 应为单行、零缩进、无项目符号，最多六字。')
        if node.xpath('./p:txBody/a:bodyPr/@*|./p:txBody/a:bodyPr/*|./p:txBody/a:lstStyle/*'
                      '|.//a:rPr/@sz|.//a:rPr/@b|.//a:rPr/a:solidFill|.//a:rPr/a:ea|.//a:rPr/a:latin'):
            errors.append(f'{role} 字体、颜色或内边距被覆盖。')
        if role in ('T', 'P', 'F') and node.xpath(
                './/a:pPr/@*|.//a:pPr/*[not(self::a:defRPr)]|.//a:pPr/a:defRPr/*'
                '|.//a:pPr/a:defRPr/@*[not(name()="noProof" or name()="dirty" or name()="err")]'):
            errors.append(f'{role} 段落格式应继承母版。')
        if role == 'P' and not node.xpath('.//a:fld[@type="slidenum"]'):
            errors.append('P 必须保留母版自动页码。')
        if role == 'T' and code in ('A3', 'A4', 'B2'):
            if (node.xpath('.//a:br|./p:txBody/a:p[2]') or not shape.text.strip()
                    or shape.text != shape.text.strip() or '\t' in shape.text):
                errors.append('T 正文页标题限一行，禁止留空或用空格定位。')
    if len(placeholders) != len(layout):
        errors.append('页眉占位符数量与原版式不符。')


def _check_cards(contents, top, margin, errors, nested=False):
    frames = [s for s in contents if s.name.startswith('卡片边框')]
    titles = [s for s in contents if s.name.startswith('卡片标题')]
    bodies = [s for s in contents if s.name.startswith('卡片正文')]
    if not frames or len(frames) != len(titles) or len(frames) != len(bodies):
        errors.append('D1 每张卡需要一组边框、标题和正文。')
        return
    if not nested and (min(s.left for s in frames) != margin or max(s.left + s.width for s in frames) != PAGE_W - margin):
        errors.append('D1 最左与最右卡框必须分别对齐母版的两条竖向参考线。')
    if not nested and min(s.top for s in frames) != top:
        errors.append('D1 卡片组上沿偏离正文区。')
    stages = any(s.name.startswith('阶段前提') for s in contents)
    plots = any(s.has_chart for s in contents)
    for i, (frame, title, body) in enumerate(zip(frames, titles, bodies), 1):
        x, y, width, height = _box(frame)
        if (not frame._element.xpath('./p:spPr/a:ln[@w="9525"]/a:solidFill/a:srgbClr[@val="000000"]')
                or not title._element.xpath('./p:spPr/a:solidFill/a:srgbClr[@val="C00000"]')
                or title._element.xpath('.//a:r[not(a:rPr[@sz="1400" and @b="1"]/a:solidFill/a:srgbClr[@val="FFFFFF"])]')):
            errors.append(f'D1 第{i}卡应使用经典黑边框和红底白字标题。')
        if _box(title)[:3] != (x, y, width) or title.height not in (456840, 720000):
            errors.append(f'D1 第{i}卡标题条与边框错位。')
        pictures = [s for s in contents if s.name.startswith('卡片图片')
                    and x <= s.left < x + width and y < s.top < y + height]
        if body.width != width:
            if (len(pictures) != 1 or pictures[0].left < body.left + body.width
                    or pictures[0].left + pictures[0].width > x + width
                    or pictures[0].top < y + title.height or pictures[0].top + pictures[0].height > y + height):
                errors.append(f'D1 第{i}卡图文须左右分列，图片完整放在卡内。')
        if (body.left != x or body.top < y + title.height
                or body.top + body.height > y + height
                or (not stages and not plots and body.top != y + title.height)):
            errors.append(f'D1 第{i}卡正文偏离标题条或边框。')


def _check_body_rows(contents, margin, errors):
    """Measure physical objects, independently of the outline and its layout slots."""
    excluded = ('横幅总结句', '组合·自由组合出处', '组合·出处', '组合·图注', '图片说明')
    boxes = []
    for shape in contents:
        if shape.is_placeholder or shape.name.startswith(excluded):
            continue
        x, y, w, h = _box(shape)
        if None in (x, y, w, h) or h < 12700 * 2 or w <= 0:
            continue
        if shape.has_text_frame and not shape.text.strip() and shape._element.xpath('./p:spPr/a:noFill'):
            if not shape.name.startswith('卡片边框'):
                continue
        boxes.append((y, y + h, x, x + w))

    # Only merge vertically connected objects. Allow for EMU rounding at joins.
    bands = []
    for y, bottom, left, right in sorted(boxes):
        if not bands or y > bands[-1][0] + 4:
            bands.append((bottom, left, right))
        else:
            prev_bottom, prev_left, prev_right = bands[-1]
            bands[-1] = max(bottom, prev_bottom), min(left, prev_left), max(right, prev_right)

    # An object spanning several rows must not join two unrelated guide contacts.
    left_hits = [(y, end) for y, end, x, _ in boxes if abs(x - margin) <= 4]
    right_hits = [(y, end) for y, end, _, x in boxes if abs(PAGE_W - margin - x) <= 4]
    full = any(max(y1, y2) < min(end1, end2)
               for y1, end1 in left_hits for y2, end2 in right_hits)
    for row, (_, left, right) in enumerate(bands, 1):
        lpad, rpad = left - margin, PAGE_W - margin - right
        if abs(lpad - rpad) > 4:
            errors.append(f'正文第{row}行左右距参考线 {lpad/12700:.2f}、{rpad/12700:.2f} 磅，须两端贴线或等距内收。')
    if not full:
        errors.append('正文至少一行须同时贴齐左右参考线。请重排图文或加入同口径的通栏正文。')


def _check_text_area(slide, errors, spec, margin):
    contents = [s for s in slide.shapes if not s.is_placeholder]
    banners = [s for s in contents if s.name.startswith('横幅总结句')]
    if not any(s not in banners for s in contents):
        errors.append('D 区缺少正文对象。')
    if len(banners) > 1 or (spec and bool(spec.get('banner', '').strip()) != bool(banners)):
        errors.append('S 横幅缺失或重复。')
    height = 0
    if banners:
        banner = banners[0]
        if '。' in banner.text or any(line.endswith(('.', '．')) for line in banner.text.splitlines()):
            errors.append('S 横幅不能出现句号。')
        lines = len(banner.text_frame.paragraphs)
        height = lines * 457200 + 216000
        if (lines > 2 or _box(banner) != (margin, 900000, PAGE_W - 2 * margin, height - 216000)
                or banner._element.xpath('.//a:br|./p:spPr/a:xfrm/@rot')
                or not banner._element.xpath('.//a:bodyPr[@anchor="ctr" and @lIns="0" and @rIns="0" and @tIns="0" and @bIns="0"]')):
            errors.append('S 横幅偏离预设位置或超过两行。')
        for i, para in enumerate(banner.text_frame.paragraphs):
            color = 'C00000' if i == 0 else '282521'
            if not para.text.strip() or not para._p.xpath('./a:pPr[@algn="ctr"]/a:lnSpc/a:spcPct[@val="125000"]') or any(
                    not r._r.xpath(f'./a:rPr[@sz="1800" and @b="1"]/a:solidFill/a:srgbClr[@val="{color}"]')
                    for r in para.runs):
                errors.append('S 横幅应为 18 磅加粗居中，首行红、次行炭黑。')
                break
    top = body_top(height)
    for shape in contents:
        if shape in banners:
            continue
        x,y,w,h = _box(shape)
        if None in (x,y,w,h) or x < margin - 2 or x+w > PAGE_W-margin+2 or y < top-2 or y+h > D_BOTTOM+2:
            errors.append(f'D 区越界或覆盖受保护区域，检查 {shape.name}。')
        if shape._element.xpath('./p:spPr/a:xfrm[@rot and @rot!="0"]') and shape.name.startswith(('卡片', '正文内容', '分栏', '栏内红线')):
            errors.append(f'D 区 {shape.name} 禁止旋转。')
        if not shape.has_text_frame:
            continue
        if shape.name.startswith(('卡片正文', '分栏正文', '正文内容')):
            if shape._element.xpath('.//a:rPr[@sz and @sz!="1400"]|.//a:bodyPr[@anchor!="t"]|.//a:spAutoFit|.//a:normAutofit'):
                errors.append(f'D 区 {shape.name} 正文应使用 14 磅、顶对齐、固定文本框。')
        for p in shape._element.xpath('.//a:pPr[a:buChar and not(a:buChar[@char="p"])]'):
            if (p.get('marL') != '285750' or p.get('indent') != '-285750'
                    or not p.xpath('./a:buFont[@typeface="系统字体常规体"]')
                    or not p.xpath('./a:buChar[@char="—"]')
                    or not p.xpath('./a:lnSpc/a:spcPct[@val="150000"]')
                    or p.xpath('./a:buSzPct|./a:buSzPts')):
                errors.append(f'D 区 {shape.name} 须用模板短横杠、1.5 倍行距和 22.5 磅悬挂缩进。')
                break
        for p in shape._element.xpath('.//a:pPr[a:buChar[@char="p" or @char="□"] or a:buFont[@typeface="Wingdings"]]'):
            if (p.get('marL') != '285750' or p.get('indent') != '-285750'
                    or not p.xpath('./a:buFont[@typeface="Wingdings" and @charset="2" and @panose="05000000000000000000"]')
                    or not p.xpath('./a:buChar[@char="p"]')):
                errors.append(f'D 区 {shape.name} 须用 Wingdings 原生方块和 22.5 磅悬挂缩进。')
                break
    _check_body_rows(contents, margin, errors)
    mixed = [s for s in contents if s.name == '组合·自由组合出处']
    frames = [s for s in contents if s.name.startswith('卡片边框')]
    if frames or any(s.name.startswith(('卡片正文', '卡片标题')) for s in contents):
        _check_cards(contents, top, margin, errors, nested=bool(mixed))
    charts = [s for s in contents if s.has_chart]
    tables = [s for s in contents if s.name == '图下对照表']
    if spec and bool(spec.get('comparison')) != bool(tables):
        errors.append('图下对照表与大纲不一致。')
    if tables:
        table = tables[0]
        if (len(tables) != 1 or not table.has_table or table.left != margin
                or table.left + table.width != PAGE_W - margin or table.top + table.height != D_BOTTOM
                or any(s.top + s.height > table.top for s in contents if s.name != table.name)):
            errors.append('图下对照表须对齐正文底线和两条竖线，禁止覆盖主图或解读。')
    composed = [s for s in contents if s.name.startswith('组合·')]
    quadrants = [s for s in contents if s.name.startswith('象限底纹')]
    if quadrants or (spec and spec.get('purpose') == 'quadrant'):
        fills = [s._element.xpath('./p:spPr/a:solidFill/a:srgbClr/@val') for s in quadrants]
        if len(fills) != 4 or not all(fills) or len({v[0] for v in fills}) != 4:
            errors.append('四象限需要四种不同的纯色底纹。')
    if mixed or (spec and 'grid' in spec):
        if len(mixed) != 1 or not mixed[0].text.strip() or _box(mixed[0]) != (margin, D_BOTTOM-17*12700, PAGE_W-2*margin,17*12700):
            errors.append('自由组合来源缺失或偏离底线。')
        if spec and 'grid' in spec:
            from grid import leaves, PLOTS, TABLES
            panels = list(leaves(spec['grid']))
            from outline_v2 import NATIVE_CHART_TYPES
            if len(charts) != sum(p['kind'] in PLOTS or (p['kind']=='chart' and p['chart']['type'] in NATIVE_CHART_TYPES) for p in panels):
                errors.append('组合页原生图表缺失。')
            expected_tables = sum(p['kind'] in TABLES - {'pairs'} or
                                  (p['kind'] == 'column' and bool(p.get('rows'))) for p in panels)
            if sum(s.has_table for s in contents) != expected_tables:
                errors.append('组合页表格缺失。')
            if len(frames) != sum(len(p['items']) for p in panels if p['kind']=='cards'):
                errors.append('组合页经典卡片缺失。')
    elif composed or (spec and spec.get('purpose')=='compose'):
        if not composed or len([s for s in composed if s.name=='组合·出处' and s.text.strip()])!=1:
            errors.append('组合页缺少来源。')
        blocks=[s for s in composed if s.name!='组合·出处']
        if not blocks or min(s.left for s in blocks)!=margin or max(s.left+s.width for s in blocks)!=PAGE_W-margin:
            errors.append('组合正文两端应贴齐参考线。')
        if min((v.top for v in blocks), default=-1)!=top:
            errors.append('组合正文上沿偏移。')
        if any(v.has_text_frame and v.name=='组合·解读正文' and
               v._element.xpath('.//a:rPr[@sz!="1400"]|.//a:spAutoFit|.//a:normAutofit') for v in blocks):
            errors.append('组合解读保持14磅，不得自动缩字。')
        if spec and len(charts)!=sum(p['kind'] in ('bar','line','column') for p in spec['panels']):
            errors.append('组合页图表数量与大纲不一致。')
        if spec:
            nt=sum(p['kind'] in ('matrix','shares','stages') or bool(p.get('rows') and p['kind']=='column') for p in spec['panels'])
            if sum(s.has_table for s in blocks)!=nt:
                errors.append('组合页表格缺失。')
            if len(spec.get('findings',[]))!=sum(v.name=='组合·解读正文' for v in blocks):
                errors.append('组合页遗漏分点。')
    elif any(s.name.startswith('图表解读') for s in contents):
        comments = [s for s in contents if s.name.startswith('图表解读')]
        if any(s.left < PAGE_W // 2 or s.left + s.width != PAGE_W - margin for s in comments):
            errors.append('图表解读须在中线右侧并齐右参考线。')
        if charts:
            plot = charts[0]
            if (plot.left != margin or plot.width != comments[0].width or plot.top != comments[0].top
                    or plot.left + plot.width > PAGE_W // 2
                    or abs(comments[-1].top + comments[-1].height - plot.top - plot.height) > len(comments)):
                errors.append('图与解读应分居中线两侧，等宽且上下对齐。')
    elif len(charts) == 1:
        if charts[0].left != margin or charts[0].left + charts[0].width != PAGE_W - margin:
            errors.append('D 图表和解读外沿须对齐左右参考线。')
    by_name = {s.name:s for s in contents}
    count = sum(s.name.startswith('分栏正文') for s in contents)
    if count or any(s.name.endswith('[D2]') for s in contents):
        if count not in (2, 3):
            errors.append('D2 需要两栏或三栏正文。')
            return
        sub = any(s.name.startswith('分栏副题') for s in contents)
        for i, slot in enumerate(ruled_geometry(count, sub, height, margin),1):
            for key, label in [('title','分栏标题'),('subtitle','分栏副题'),('rule','栏内红线'),('body','分栏正文')]:
                shape = by_name.get(f'{label}{i} [D2]')
                if key == 'subtitle' and shape is None:
                    continue
                if shape is None or _box(shape) != slot[key]:
                    errors.append(f'D2 第{i}栏 {label} 缺失或偏移。')
                elif key == 'rule' and not shape._element.xpath('./p:spPr/a:solidFill/a:srgbClr[@val="C00000"]'):
                    errors.append(f'D2 第{i}栏须使用电信红细线。')
                elif key in ('title', 'subtitle'):
                    size, color = ('1600', 'C00000') if key == 'title' else ('1400', '000000')
                    if (not shape._element.xpath('.//a:pPr[@algn="ctr"]') or not shape.text.strip() or any(
                            not r._r.xpath(f'./a:rPr[@sz="{size}" and @b="1"]/a:solidFill/a:srgbClr[@val="{color}"]')
                            for p in shape.text_frame.paragraphs for r in p.runs)):
                        errors.append(f'D2 第{i}栏{label}的字号、颜色或对齐已改变。')
    boxes = [s for s in contents if s.name.startswith('正文内容')]
    if boxes and not any(s._element.tag.endswith('}pic') for s in contents):
        if len(boxes) > 2 or len(contents) != len(boxes) + len(banners):
            errors.append('D3 只放一个通栏正文框，D4 只放两个正文框。')
        gap = 600000 if len(boxes) == 2 else 0
        width = (PAGE_W - 2 * margin - gap) // len(boxes)
        for i,box in enumerate(boxes):
            if _box(box) != (margin+i*(width+gap),top,width,D_BOTTOM-top):
                errors.append(f'D 区第{i+1}个正文框偏离预设位置。')


def validate_branded_deck(path, template=None, slides=None):
    """For generated A/B decks compare native layout parts and protected positions."""
    doc = Presentation(path)
    key = template_key(template) if template else None
    if not key:
        names = {layout.name for layout in doc.slide_layouts}
        if 'A3 单节正文' in names:
            key = 'CTUT'
        elif 'B2 标题正文与目录' in names:
            key = 'WRKJ-N'
        else:
            return []
    name, mapping = BUILTINS[key]
    source = TEMPLATES / (name + '.potx')
    check_assets(key, source, SCRIPTS / mapping)
    with ZipFile(path) as deck, ZipFile(source) as original:
        errors = _master_errors(deck, original, key)
        margin = guide_margin(original)
        scheme = original.read('ppt/theme/themeOverride1.xml') if key == 'CTUT' else None
    if (doc.slide_width, doc.slide_height) != (PAGE_W,PAGE_H):
        errors.append('画布尺寸已改变。')
    if slides and len(slides) != len(doc.slides):
        errors.append('成品页数与大纲不一致。')
    overrides = {}
    for i, slide in enumerate(doc.slides):
        code = slide.slide_layout.name.split(' ')[0]
        spec = slides[i] if slides and i < len(slides) else None
        local = []
        themes = [rel for rel in slide.part.rels.values() if rel.reltype.endswith('/themeOverride')]
        if len(themes) != (1 if key == 'CTUT' else 0):
            local.append('页级主题数量与内置模板不符。')
        for rel in themes:
            if rel.is_external:
                local.append('页级主题必须包含在演示文稿内。')
                continue
            part = rel.target_part.partname
            if scheme is not None and rel.target_part.blob != scheme:
                local.append('页级配色与母版原件不符。')
            if part in overrides:
                local.append(f'与 P{overrides[part]} 共用了页级主题，PowerPoint 会提示修复。')
            overrides[part] = i + 1
        ids = slide._element.xpath('.//p:cNvPr/@id')
        if len(ids) != len(set(ids)):
            local.append('页面对象编号重复，请检查占位符和新增对象。')
        if slide._element.get('showMasterSp') in ('0', 'false') or slide._element.xpath('./p:cSld/p:bg|./p:clrMapOvr/a:overrideClrMapping'):
            local.append('禁止隐藏母版、覆盖背景或替换主题色。')
        if code in ('A1', 'A5', 'B1', 'B3') and any(not s.is_placeholder for s in slide.shapes):
            local.append('封面、过渡页和封底只能填写母版占位符。')
        if not code.startswith(name[0]):
            local.append('页面挂接了其他模板。')
        if code not in ('A2', 'B4'):
            _check_header(slide, code, local)
        toc = code == 'A2' or (code == 'B2' and any(s.name.startswith(('目录序号', 'T 目录标题')) for s in slide.shapes))
        if toc:
            _check_toc(slide, code, local)
        elif code in ('A3','A4','B2'):
            _check_text_area(slide, local, spec, margin)
        errors.extend(f'P{i+1} {code} {msg}' for msg in local)
    return errors
