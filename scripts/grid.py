"""Recursive row/column composition within the protected content area, in points."""

from pathlib import Path
from math import ceil
from decimal import Decimal
from copy import deepcopy
from lxml import etree
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt
import composition as comp
from composition import Box, U, RED, GRAY, INK, C, units, lines, _need, _keys, _num, _real
from layout_guard import PAGE_W, D_BOTTOM, body_top
from image_v2 import _prepared_image, add_image

GAP = 13
GOLD = C["ochre"]
PALE = "F9EED5"
FILL = "F6F3ED"
WHITE = "FFFFFF"
CENTER = PP_ALIGN.CENTER
RIGHT = PP_ALIGN.RIGHT
PLOTS = set(comp.PLOTS)
TABLES = {"matrix", "shares", "stages", "pairs"}
# One field contract per component. A group can take the place of any leaf.
FIELDS = {
    "numbers": "label value unit note",
    "records": "label value unit note",
    "honors": "label note",
    "insights": "label text",
    "case": "label text",
    "cards": "title points",
    "strategy": "label text",
    "architecture": "label cells",
    "tree": "label cells",
    "decision": "label cells",
    "chain": "label text",
    "maturity": "label text",
    "board": "label cells",
    "tracks": "label cells",
    "gantt": "label owner start end",
    "milestones": "label cells",
    "bars": "label value",
    "ranking": "label value",
    "gap": "label actual target",
    "compare": "label text",
    "gallery": "src label",
    "screenshot": "label text",
}
EXTRA = {
    "strategy": "base",
    "tree": "root",
    "decision": "root",
    "gantt": "periods",
    "tracks": "periods",
    "milestones": "periods",
    "ranking": "unit reference decimals",
    "bars": "unit reference decimals",
    "gap": "unit decimals baseline observed",
    "screenshot": "src",
    "compare": "",
    "chain": "",
    "maturity": "current",
}
OPTIONAL = {
    "gallery": "fit",
    "ranking": "note",
    "bars": "note",
    "compare": "src",
    "screenshot": "anchor",
    "gantt": "result",
    "cards": "icon",
}


# Each tuple is one row. Widths remain relative, never absolute coordinates.
RECIPES = {
    'C01': (('numbers',), ('cards',)),
    'C02': (('column', 'line'), ('cards',)),
    'C03': (('line', 'ranking'), ('chain',)),
    'C04': (('chart', 'insights'),),
    'C05': (('gallery',), ('cards',)),
    'C06': (('honors', 'gallery'), ('case',)),
    'C07': (('matrix', 'insights'),),
    'C08': (('numbers',), ('shares', 'case')),
    'C09': (('chain',), ('cards',)),
    'C10': (('matrix', 'board'),),
    'C11': (('column', 'line'), ('insights', 'insights')),
    'C12': (('architecture', 'insights'), ('case',)),
}


def catalog(names):
    for name in names or list(RECIPES):
        if name == 'C06':
            yield 'C06  honors gallery case（左栏奖项与说明，右栏图片）'
        elif name in RECIPES:
            yield name + '  ' + ' / '.join(' + '.join(row) for row in RECIPES[name])
        elif name in FIELDS:
            yield f'{name}  items 每项 {FIELDS[name]}  可选 {OPTIONAL.get(name, "—")}  组件字段 {EXTRA.get(name, "—")}'
        elif name in PLOTS:
            yield f'{name}  title unit categories values，2–10 项，精度 decimals 0–3'
        elif name in TABLES:
            header = 'title categories' if name == 'pairs' else 'title stub categories'
            yield f'{name}  {header} rows 每行 label values'
        elif name == 'chart':
            yield 'chart  chart 对象内含 title type categories series，系列含 name values'
        else:
            raise ValueError(f'未知组件 {name}。')


def expand_parts(page):
    parts = page.pop('parts')
    recipe = page.pop('recipe', None)
    _need(isinstance(parts, list) and parts and all(isinstance(p,dict) for p in parts),
          'parts 须为非空组件数组。')
    _need('grid' not in page and 'panels' not in page, 'parts、grid 和 panels 只选一种。')
    if recipe is not None:
        _need(recipe in RECIPES, 'recipe 请选 C01–C12。')
        rows = RECIPES[recipe]
        kinds = [kind for row in rows for kind in row]
        _need(len(kinds) == len(parts), f'{recipe} 按顺序填写 {kinds}。')
        for part, kind in zip(parts, kinds):
            if 'cols' not in part and ('rows' not in part or kind in TABLES or kind in PLOTS):
                part.setdefault('kind', kind)
        if recipe == 'C06':
            award, image, evidence = parts
            page['grid'] = {'cols':[{'rows':[award,evidence]}, image]}
            return
        sizes = [len(row) for row in rows]
    else:
        kinds = [part.get('kind') for part in parts]
        compact = PLOTS | TABLES | {'chart','gallery','ranking','architecture','case','insights','board'}
        sizes = [1] * len(parts)
        if len(parts) >= 2 and all(k in compact for k in kinds[:2]):
            sizes = [2] + sizes[2:]
    rows = []
    start = 0
    for size in sizes:
        row = parts[start:start + size]
        if size == 2 and row[0].get('kind') in TABLES and not any('weight' in p for p in row):
            row[0]['weight'], row[1]['weight'] = 6, 4
        rows.append(row[0] if size == 1 else {'cols': row})
        start += size
    page['grid'] = rows[0] if len(rows) == 1 else {'rows':rows}


def _aliases(node):
    if not isinstance(node,dict):
        return
    if 'kind' not in node:
        for child in node.get('rows',node.get('cols',[])):
            _aliases(child)
        return
    kind = node['kind']
    if kind == 'board' and 'categories' in node and 'periods' not in node:
        node['kind'] = kind = 'tracks'
        node['periods'] = node.pop('categories')
    if kind == 'shares' and len(node.get('categories', [])) == 1 and 'focus' not in node:
        rows = node.get('rows', [])
        if 2 <= len(rows) <= 5 and all(isinstance(r,dict) and set(r) == {'label','values'}
                                       and isinstance(r['values'],list) and len(r['values']) == 1 for r in rows):
            label = node['categories'][0]
            node['categories'] = [r['label'] for r in rows]
            node['rows'] = [dict(label=label,values=[r['values'][0] for r in rows])]
    if kind in TABLES and 'table_title' in node and 'title' not in node:
        node['title'] = node.pop('table_title')
    if kind in TABLES and 'title' not in node and _real(node.get('stub')):
        node['title'] = node['stub'] + '对照'
    field = {'cards':'cards','insights':'points','case':'points'}.get(kind)
    if field and field in node and 'items' not in node:
        node['items'] = node.pop(field)
    if kind in PLOTS and 'decimals' not in node:
        nums = [n for n in node.get('values',[]) if _num(n)]
        node['decimals'] = max([0] + [-Decimal(str(n)).normalize().as_tuple().exponent for n in nums])


def clean_point(point):
    if not isinstance(point, dict) or not isinstance(point.get('label'), str):
        return
    point['label'] = point['label'].strip().rstrip('：:').rstrip()
    if isinstance(point.get('text'), str):
        point['text'] = point['text'].strip().lstrip('：:').lstrip()


def leaves(node):
    if "kind" in node:
        yield node
    else:
        for child in node.get("cols", node.get("rows", [])):
            yield from leaves(child)


def _picture(record, base, where):
    _need(_real(record["src"]), where + " 请指定图片。")
    path = (base / record["src"]).resolve()
    _prepared_image(path)
    record["src"] = str(path)


def validate(spec, page, base):
    tag = f"P{page} 自由组合"
    _aliases(spec['grid'])
    if 'findings' in spec:
        spec['grid'] = {'rows':[spec['grid'], {'kind':'insights', 'items':spec.pop('findings')}]}
    _keys(spec, "purpose title banner source section_titles subtitle grid", tag)
    _need(
        all(_real(spec.get(key)) for key in ("title", "banner", "source")),
        tag + " 须有标题、横幅和来源。",
    )

    def visit(node, where, depth):
        _need(isinstance(node, dict) and depth <= 12, where + " 请检查分组层次。")
        weight = node.get("weight", 1)
        _need(_num(weight) and 0 < weight <= 100, where + " 相对权重应在 0 到 100 之间。")
        kind = node.get("kind")
        if kind is None:
            axis = "cols" if "cols" in node else "rows"
            _keys(node, axis + " weight", where)
            group = node.get(axis)
            _need(isinstance(group, list) and group, where + " 请提供非空的 rows 或 cols。")
            for i, child in enumerate(group, 1):
                visit(child, where + f"/{axis}{i}", depth + 1)
            return
        if kind == "chart":
            _keys(node, "kind chart weight title", where)
            _need('title' not in node or _real(node['title']), where + '组题不能为空。')
            _need(
                isinstance(node.get("chart"), dict) and _real(node["chart"].get("title")),
                where + " 图表须有图名。",
            )
            return
        _need(
            isinstance(kind, str) and kind in FIELDS.keys() | PLOTS | TABLES,
            where + " 不支持的组件 " + str(kind),
        )
        where += " " + kind
        if kind in PLOTS | TABLES:
            panel = {k: v for k, v in node.items() if k != "weight"}
            comp.validate(
                dict(
                    purpose="compose",
                    title=spec["title"],
                    banner=spec["banner"],
                    source=spec["source"],
                    panels=[panel],
                ),
                page,
            )
            return
        _keys(node, "kind title weight items " + EXTRA.get(kind, ""), where)
        _need("title" not in node or _real(node["title"]), where + " 组题不能为空。")
        items = node.get("items")
        _need(isinstance(items, list) and items, where + " 缺少 items。")
        if kind in ("tracks", "milestones", "gantt"):
            periods = node.get("periods")
            _need(isinstance(periods, list) and len(periods) >= 2, where + " 请写出有序列名。")
            comp._distinct(periods, where)
        if kind in ("tree", "decision"):
            _need(_real(node.get("root")), where + " 缺少根节点。")
        if kind == "tree":
            _need(len(items) >= 2, where + " 至少需要两个分支。")
        if kind == "strategy":
            _need(_real(node.get("base")) and _real(node.get("title")), where + " 缺少目标或支撑条件。")
        if kind == "screenshot":
            _need("src" in node, where + " 缺少截图。")
            _picture(node, base, where)
        if kind in ("gap", "ranking", "bars"):
            _need(_real(node.get("unit")) and _real(node.get("title")), where + " 请写明组题和单位。")
        if "decimals" in node:
            _need(
                type(node["decimals"]) == int and 0 <= node["decimals"] <= 4,
                where + " 精度须为 0–4 位小数。",
            )
        for label in ("baseline", "observed"):
            if label in node:
                _need(_real(node[label]), where + " 请提供对照列名。")
        if "reference" in node:
            _need(_num(node["reference"]) and node["reference"] >= 0, where + " 参照值须为非负数。")
        if kind == "maturity" and "current" in node:
            _need(
                type(node["current"]) == int and 1 <= node["current"] <= len(items),
                where + " 当前阶段越界。",
            )
        if kind == "compare":
            _need(
                all(isinstance(v, dict) for v in items)
                and len(items) == 2
                and ("src" in items[0]) == ("src" in items[1]),
                where + " 前后两项需同样提供图片或纯文字。",
            )
        for i, row in enumerate(items, 1):
            path = f"{where} 第{i}项"
            _need(isinstance(row, dict), path + " 须为对象。")
            fields = FIELDS[kind]
            _keys(row, fields + " " + OPTIONAL.get(kind, ""), path)
            _need(all(k in row for k in fields.split()), path + " 所需字段 " + fields)
            for key, value in row.items():
                if key == "cells":
                    _need(
                        isinstance(value, list) and value and all(_real(c) for c in value),
                        path + " 请提供非空的文字数组。",
                    )
                    if kind in ("tracks", "milestones"):
                        _need(len(value) == len(periods), path + " 数据列与列名不匹配。")
                    if kind == "decision":
                        _need(len(value) == 2, path + " 两个分支按“是、否”排列。")
                elif key == "points":
                    _need(isinstance(value, list) and value, path + " 卡内应有分点。")
                    for point in value:
                        clean_point(point)
                        _need(
                            isinstance(point, dict)
                            and set(point) == {"label", "text"}
                            and all(_real(v) for v in point.values())
                            and 2 <= len(point["label"]) <= 8
                            and not any(c.isspace() or c in "：:" for c in point["label"]),
                            path + " 卡内使用 2–8 字概括语和正文。",
                        )
                elif key in ("actual", "target") or (key == "value" and kind in ("bars", "ranking")):
                    _need(_num(value) and value >= 0, path + " 数值须为非负数。")
                elif key == "value":
                    _need(_real(value) or _num(value), path + " 需要有效数值。")
                elif key == "fit":
                    _need(value in ("contain", "cover"), path + " fit 可选 contain、cover。")
                elif key == "src":
                    _picture(row, base, path)
                elif key == "anchor":
                    _need(
                        isinstance(value, list)
                        and len(value) == 2
                        and all(_num(v) and 0 <= v <= 1 for v in value),
                        path + " 截图标注使用横、纵两个比例。",
                    )
                elif key in ("start", "end"):
                    _need(
                        type(value) == int and 1 <= value <= len(periods), path + " 时间索引从 1 开始。"
                    )
                elif key != "unit" or value != "":
                    _need(_real(value), path + " " + key + " 不能为空。")
            if kind == "gantt":
                _need(row["start"] <= row["end"], path + " 结束时间早于开始。")
        if kind in ("bars", "ranking", "gantt"):
            comp._distinct([v["label"] for v in items], where)
        if kind in ("bars", "ranking", "gap"):
            digits = node.get("decimals", 2 if kind == "gap" else 1)
            values = [
                v[key] for v in items for key in (("actual", "target") if kind == "gap" else ("value",))
            ]
            _need(
                all(round(v, digits) == v for v in values), where + " 请提高 decimals 以保留原始精度。"
            )
        if kind == "gantt":
            _need(len({"result" in v for v in items}) == 1, where + " 交付物请整列填写。")

    visit(spec["grid"], tag, 0)
    icons = [
        item["icon"]
        for panel in leaves(spec["grid"])
        if panel["kind"] == "cards"
        for item in panel["items"]
        if "icon" in item
    ]
    _need(
        len(icons) <= 2
        and all(
            icon
            in {p.stem for p in (Path(__file__).resolve().parents[1] / "assets/icons").glob("*.png")}
            for icon in icons
        ),
        tag + " 仅可使用两枚以内的预制图标。",
    )


def metrics(spec):
    cells = words = 0
    for p in leaves(spec["grid"]):
        if p["kind"] == "chart":
            chart = p["chart"]
            cells += sum(len(r.get("values", [])) for r in chart.get("series", [])) or 1
        elif p["kind"] in TABLES | PLOTS:
            n, w = comp.metrics({"panels": [p]})
            cells += n
            words += w
        else:
            for item in p["items"]:
                cells += sum(
                    k in item for k in ("value", "target", "actual", "src", "start", "end")
                ) + len(item.get("cells", []))
                words += sum(len(str(item.get(k, ""))) for k in ("label", "text", "note", "result"))
                words += sum(len(v["text"]) for v in item.get("points", []))
    return cells, words


def _partition(b, n, across=True, gap=GAP):
    length = ((b.w if across else b.h) - (n - 1) * gap) / n
    _need(length > 0, "分组过多，空间不足。")
    return [
        (
            Box(b.x + i * (length + gap), b.y, length, b.h)
            if across
            else Box(b.x, b.y + i * (length + gap), b.w, length)
        )
        for i in range(n)
    ]


def _column_gap(group):
    if len(group) == 2:
        first, second = (item.get("kind") for item in group)
        plots = PLOTS | {"chart", "ranking", "bars", "gap"}
        if first in plots and second in plots:
            return 26
        if "gallery" in (first, second):
            return 24
    return GAP


def _widths(group, w):
    total = sum(c.get("weight", 1) for c in group)
    available = w - _column_gap(group) * (len(group) - 1)
    return [available * c.get("weight", 1) / total for c in group]


def _heading(p):
    return 29 if p.get("title") and p["kind"] != "strategy" else 0


def fit_card_widths(items, available, fits):
    """Find the nearest feasible widths to equal columns, in integer points."""
    mean = available / len(items)
    widths = []
    for item in items:
        low, high = max(126, ceil(mean * .80)), int(mean * 1.25)
        if low > high or not fits(item, high):
            return None
        while low < high:
            middle = (low + high) // 2
            if fits(item, middle):
                high = middle
            else:
                low = middle + 1
        widths.append(low)
    if sum(widths) > available:
        return None
    # Share spare space among the narrowest columns first.
    remaining = len(widths)
    for i in sorted(range(remaining), key=widths.__getitem__, reverse=True):
        widths[i] = max(widths[i], available / remaining)
        available -= widths[i]
        remaining -= 1
    return widths


def _card_row(items, width, height=0):
    available = width - GAP * (len(items) - 1)
    col = available / len(items)
    _need(col > 125, '卡片过窄。')

    def rows(item, w):
        return sum(lines(p['label'] + '：' + p['text'], w - 37, 14) for p in item['points'])

    count = max(rows(item, col) for item in items)
    widths = [col] * len(items)
    if len(items) > 1 and count > 2 and height < 44 + count * 27:
        def fits(item, w):
            inset = 64 if item.get('icon') else 16
            # Reserve a full character for punctuation and short unbreakable runs.
            return lines(item['title'], w - inset, 14) == 1 and rows(item, w - 14) < count

        candidate = fit_card_widths(items, available, fits)
        if candidate:
            count -= 1
            widths = candidate
    return widths, 44 + count * 27


def _bar_groups(node, width):
    count = len(node['items'])
    if count > 13:
        return 2
    if node['kind'] in ('ranking','bars') and count >= 10 and width >= 430:
        if all('note' not in row and units(row['label']) <= 4 and row['value'] < 10000 for row in node['items']):
            return 2
    return 1


def _minimum(node, w, compact=False):
    _need(w >= 85, "栏目过窄，减少一栏或调整 weight。")
    if "kind" not in node:
        if "cols" in node:
            group = node["cols"]
            return max(_minimum(c, v, compact) for c, v in zip(group, _widths(group, w)))
        return sum(_minimum(c, w, compact) for c in node["rows"]) + GAP * (len(node["rows"]) - 1)
    k = node["kind"]
    items = node.get("items", [])
    n = len(items)
    heading = _heading(node)
    if heading:
        _need(
            lines(node["title"], w - units(node.get("unit", "")) * 12 - 14, 15) == 1, k + " 组题过长。"
        )
    if k == "chart":
        _need(w >= 220 and lines(node["chart"]["title"], w - 15, 14) == 1, "图题或图表超过栏宽。")
        return heading + 170
    if k in PLOTS:
        return (
            32
            + max(142, len(node["categories"]) * 22 if k == "bar" else 0)
            + (comp.PLOT_ROW_MIN if compact else 29) * (1 + len(node["rows"]) if node.get("rows") else 0)
        )
    if k in TABLES:
        if k == 'pairs':
            return 62 + len(node['rows']) * 28
        stub = max(88, max(units(t)*14+18 for t in [node['stub']]+[r['label'] for r in node['rows']]))
        size = 14 if len(node['categories']) <= 4 and len(node['rows']) <= 6 else 13
        _, heights = comp._matrix_columns(node,w-stub,size)
        return 32 + (38 if k == 'stages' else 34) + sum(heights)
    if k == "cards":
        return heading + _card_row(items, w, 0 if compact else float('inf'))[1]
    if k in ("numbers", "records"):
        width = (w - GAP * (n - 1)) / n
        _need(width > 45, '数字列过窄。')
        return heading + (66 if n < 4 else 61) + _number_note_height(items, width)
    if k == "honors":
        cell_width = (w - GAP * (n - 1)) / n
        return heading + max(_award_size(item, cell_width)[1] for item in items) + 6
    if k in ("bars", "ranking"):
        return heading + (19 if n > 13 else 25) * ceil(n / _bar_groups(node, w))
    if k == "gap":
        return heading + 24 + n * 28
    if k in ("insights", "case", "screenshot"):
        text_w = w * (0.43 if k == "screenshot" else 1) - 10
        gaps = (1 if compact else 3) * (n - 1)
        return heading + sum(24 + lines(r["text"], text_w, 14) * 21 for r in items) + gaps
    if k in ("architecture", "tracks", "milestones", "gantt"):
        return heading + (0 if k == "architecture" else 25) + n * (24 if k == "gantt" else 34)
    if k == "decision":
        return heading + 30 + n * 49
    if k == "board":
        return heading + 36 + max(len(it["cells"]) for it in items) * 24
    if k == "tree":
        return heading + 92 + max(len(r["cells"]) for r in items) * 28
    if k in ("chain", "maturity", "strategy", "compare"):
        col = (w - (n - 1) * GAP) / n
        _need(col > 89, "阶段过多，请分组。")
        return (
            heading
            + {
                "chain": 43,
                "maturity": 66,
                "strategy": 134,
                "compare": 133 if "src" in items[0] else 39,
            }[k]
            + max(lines(r["text"], col - 8, 14) for r in items) * 21
        )
    return heading + 110


def _allocate(node, b, parts):
    if "kind" in node:
        parts.append((node, b))
        return
    if "cols" in node:
        x = b.x
        for child, w in zip(node["cols"], _widths(node["cols"], b.w)):
            _allocate(child, Box(x, b.y, w, b.h), parts)
            x += w + _column_gap(node["cols"])
        return
    group = node["rows"]
    sizes = [_minimum(c, b.w) for c in group]
    if sum(sizes) + GAP * (len(group) - 1) > b.h:
        sizes = [_minimum(c, b.w, compact=True) for c in group]
    gap = GAP
    if len(group) == 2:
        gap = max(8, min(gap, b.h - sum(sizes)))
    slack = max(0, b.h - sum(sizes) - gap * (len(group) - 1))

    def slack_weight(item):
        if item.get("kind") == "honors":
            return 0
        if "weight" in item:
            return item["weight"]
        if "cols" in item:
            return max(slack_weight(child) for child in item["cols"])
        if item.get("kind") in PLOTS and len(item.get('values', [])) <= 4:
            return 0.25
        if item.get('kind') == 'cards':
            return 0.45
        if item.get("kind") in ("numbers", "records", "chain", "maturity"):
            return 0.16
        if item.get("kind") in ("case", "insights") and len(item["items"]) == 1:
            return 0.08
        return 1

    weights = [slack_weight(c) for c in group]
    if not any(weights):
        weights = [1] * len(group)
    y = b.y
    for child, h, ratio in zip(group, sizes, weights):
        h += slack * ratio / sum(weights)
        _allocate(child, Box(b.x, y, b.w, h), parts)
        y += h + gap


def _plan(spec, banner_height):
    margin = spec.get("_guide_margin", 479425) / U
    top = body_top(banner_height) / U
    canvas = Box(margin, top, PAGE_W / U - 2 * margin, D_BOTTOM / U - top - 23)
    _need(lines(spec["source"], canvas.w, 10.5) == 1, "来源超过一行，长网址放入附录。")
    root = spec['grid']
    minimum = _minimum(root, canvas.w, compact=True)
    reclaim = GAP - 8 if 'kind' not in root and len(root.get('rows', [])) == 2 else 0
    _need(minimum <= canvas.h + reclaim,
          f'组合需 {ceil(minimum-reclaim)} 磅，可用 {int(canvas.h)} 磅，超出 {ceil(minimum-canvas.h-reclaim)} 磅。')
    parts = []
    _allocate(root, canvas, parts)
    for panel, box in parts:
        render(None, panel, box, None, None, None)
    return parts, Box(margin, D_BOTTOM / U - 17, canvas.w, 17)


def _alternatives(root):
    """Try a handful of legal arrangements using the original leaf content."""
    if 'kind' in root:
        return
    children = root.get('cols', root.get('rows', []))
    if 'rows' in root:
        for index, block in enumerate(children):
            if 'cols' not in block:
                continue
            for variant in _alternatives(block):
                yield dict(root, rows=children[:index]+[variant]+children[index+1:])
    if 'cols' in root and len(children) >= 3 and children[0].get('kind') in ('numbers','records'):
        yield {'rows':[dict(children[0], weight=0.16), {'cols':children[1:]}]}
    if len(children) != 2:
        return
    left, right = children
    first, second = left.get('kind'), right.get('kind')
    if 'rows' in root and second in ('case','insights') and not right.get('title') and 2 <= len(right['items']) <= 4:
        yield {'rows':[left, {'cols':[dict(kind=second,items=[entry]) for entry in right['items']]}]}
    if first == 'chart' and second == 'insights' and len(right['items']) >= 3:
        # Keep the editable plot and place the final findings in a comparison row.
        above = [dict(left, weight=1), dict(right, weight=1, items=right['items'][:-2])]
        below = [dict(kind='insights', items=[entry]) for entry in right['items'][-2:]]
        yield {'rows':[{'cols':above, 'weight':1},{'cols':below, 'weight':1}]}
    if first == 'gallery' and second in ('cards','insights','case'):
        if second == 'cards' and not right.get('title') and len(left['items']) == 1:
            stack = {'rows':[dict(kind='cards', items=[item]) for item in right['items']]}
            for width in (52,48,44,40,36):
                yield {'cols':[dict(left,weight=width),dict(stack,weight=100-width)]}
        if second == 'cards':
            for width in (50,46,40,36,32):
                yield {'cols':[dict(left,weight=width),dict(right,weight=100-width)]}
            if 'cols' in root:
                yield {'rows':[dict(left,weight=1),dict(right,weight=1)]}
        if second in ('insights','case') and right.get('title'):
            points = right['items']
            if all(2 <= len(r['label']) <= 8 and not any(c.isspace() or c in '：:' for c in r['label']) for r in points):
                card = dict(title=right['title'],points=points)
                for width in (52,46,40,34):
                    yield {'cols':[dict(left,weight=width),dict(kind='cards',weight=100-width,items=[card])]}
        if second in ('case','insights') and not right.get('title'):
            yield {'rows':[left, {'cols':[dict(kind=second,items=[row]) for row in right['items']]}]}
    if first in TABLES and second in ('insights','case'):
        for width in (60,65,70,55,75,50,46,42,40):
            yield {'cols':[dict(left,weight=width),dict(right,weight=100-width)]}
        if not right.get('title') and len(right['items']) <= 4:
            notes = [dict(kind=second,items=[row]) for row in right['items']]
            yield {'rows':[left,{'cols':notes}]}
    if 'cols' in root and not any('weight' in c for c in children) and not all(
            c.get('kind') in PLOTS | {'chart'} for c in children):
        for width in (6,4,7,3):
            yield {'cols':[dict(left,weight=width),dict(right,weight=10-width)]}


def plan(spec, banner_height):
    root = spec['grid']
    pair = root.get('cols', root.get('rows', [])) if 'kind' not in root else []
    prefer_side = (len(pair) == 2 and pair[0].get('kind') == 'gallery' and
                   (pair[1].get('kind') in ('insights','case') or
                    (pair[1].get('kind') == 'cards' and len(pair[0]['items']) == 1 and 'rows' in root)))
    compact_plot = False
    if len(pair) == 2 and pair[0].get('kind') == 'chart' and pair[1].get('kind') == 'insights':
        chart = pair[0]['chart']
        points = sum(len(row.get('values',[])) for row in chart.get('series', []))
        compact_plot = 1 <= points <= 3 and len(pair[1]['items']) >= 3
    if not (prefer_side or compact_plot):
        try:
            return _plan(spec, banner_height)
        except ValueError as exc:
            initial = exc
    for candidate in _alternatives(root):
        try:
            result = _plan(dict(spec, grid=candidate), banner_height)
        except ValueError:
            continue
        spec['grid'] = candidate
        return result
    if prefer_side or compact_plot:
        return _plan(spec, banner_height)
    raise initial


def _text(slide, b, text, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT, role="正文"):
    count = lines(text, b.w, size)
    _need(
        b.w > 5 and b.h >= count * size * 1.25 - 1,
        f"{role}“{str(text)[:17]}”需 {count} 行，可容纳 {int((b.h+1)/(size*1.25))} 行。",
    )
    if slide is not None:
        shape = comp._label(slide, role, b, text, size, color, bold, align, body=role == "分点段落")
        if role == "分点段落":
            from pptx.enum.text import MSO_ANCHOR

            shape.text_frame.vertical_anchor = MSO_ANCHOR.TOP
            shape.text_frame.margin_top = Pt(3)


def _shape(slide, b, color, shape=MSO_SHAPE.RECTANGLE, role="分隔"):
    if slide is None:
        return
    obj = slide.shapes.add_shape(shape, *b.emu())
    obj.name = "组合·" + role
    obj.fill.solid()
    obj.fill.fore_color.rgb = comp._rgb(color)
    obj.line.fill.background()
    obj.shadow.inherit = False
    if shape in (MSO_SHAPE.CHEVRON, MSO_SHAPE.PENTAGON, MSO_SHAPE.TRAPEZOID):
        obj.adjustments[0] = 0.18
    return obj


def _rule(slide, b):
    _shape(slide, Box(b.x, b.y, b.w, 0.75), C["line"])


def _aligned_x(box, width, edge):
    if edge == "left":
        return box.x
    if edge == "right":
        return box.x + box.w - width
    return box.x + (box.w - width) / 2


def _photo(slide, src, b, edge=None, pad=None, fit="contain"):
    if slide is None:
        return
    pic = add_image(slide, {"src": src, "fit": fit, "alt": Path(src).stem}, *b.emu())
    if pad:
        # A negative source inset expands the frame without clipping the original.
        # Keep padding outside the centre gutter; never stretch text in a poster.
        x, _, width, _ = b.emu()
        inset = min(0, 1 - width / pic.width)
        if pad == 'left':
            pic.crop_left = inset
        else:
            pic.crop_right = inset
        pic.left = x
        pic.width = width
    if edge:
        pic.left = round(_aligned_x(b, pic.width / U, edge) * U)
    pic.name = "组合·实景"
    return Box(pic.left / U, pic.top / U, pic.width / U, pic.height / U)


def _heading_box(slide, p, b):
    if not _heading(p):
        return b
    unit = p.get("unit", "")
    uw = units(unit) * 12 + 14 if unit else 0
    _text(slide, Box(b.x, b.y, b.w - uw, 22), p["title"], 15, INK, True, role="组题")
    if unit:
        _text(slide, Box(b.x + b.w - uw, b.y, uw, 22), unit, 11, GRAY, align=RIGHT, role="单位")
    _shape(slide, Box(b.x, b.y + 24, b.w, 1.15), RED)
    return Box(b.x, b.y + 29, b.w, b.h - 29)


def _number_note_height(items, width):
    return 20 + 17 * (max(lines(item['note'], width, 12.5) for item in items) - 1)


def _numbers(slide, p, b):
    items = p["items"]
    boxes = _partition(b, len(items))
    note_h = _number_note_height(items, boxes[0].w)
    for i, (it, box) in enumerate(zip(items, boxes)):
        x, y, w, h = box.x, box.y, box.w, box.h
        if i:
            _shape(slide, Box(x - GAP / 2, y + 6, 0.8, h - 12), C["line"])
        _text(slide, Box(x, y, w, 21), it["label"], 14, INK, True, CENTER)
        value = str(it["value"])
        unit = it["unit"]
        sz = 36 if len(items) < 4 else 31
        _need(units(value) * sz + units(unit) * 15 + 8 <= w, "数字过宽，请转换单位或减少列数。")
        if slide is not None:
            shape = slide.shapes.add_textbox(*Box(x, y + 20, w, h - 20 - note_h).emu())
            shape.name = "组合·成绩数字"
            comp._write(shape.text_frame, value, sz, RED, True, CENTER)
            tf = shape.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            run = tf.paragraphs[0].add_run()
            run.text = " " + unit
            run.font.size = Pt(15)
            run.font.name = comp.FONT
            run.font.bold = True
            run.font.color.rgb = comp._rgb(RED)
        _text(
            slide,
            Box(x, y + h - note_h, w, note_h),
            it["note"],
            12.5,
            GOLD if p["kind"] == "records" else GRAY,
            True,
            CENTER,
        )


def _award_size(item, width):
    # The award text, not the available column, sets the distance between the ears.
    maximum = width - 54
    _need(maximum > 40, "奖项栏过窄，请减少并列奖项。")
    label = item["label"]
    note = item["note"]
    natural = max(max(map(units, label.splitlines())) * 17, max(map(units, note.splitlines())) * 12)
    text_w = min(maximum, natural + 12)
    name_h = lines(label, text_w, 17) * 23
    note_h = lines(note, text_w, 12) * 17
    return text_w, name_h + note_h + 4, name_h


def _honors(slide, p, b, edge=None):
    forms = etree.parse(str(Path(__file__).resolve().parents[1] / "assets/wreath.xml")).getroot()
    items = p["items"]
    for i, (item, cell) in enumerate(zip(items, _partition(b, len(items)))):
        width, height, name_h = _award_size(item, cell.w)
        _need(height <= cell.h, "奖项和颁奖信息超出可用高度。")
        y = cell.y + (cell.h - height) / 2
        ear_h = min(height + 4, 54, cell.h)
        ear_w = ear_h * 0.48
        align = edge
        if len(items) > 1:
            align = "left" if i == 0 else "right" if i == len(items) - 1 else None
        x = _aligned_x(cell, width + 2 * ear_w, align) + ear_w
        for form, left in zip(forms, (x - ear_w, x + width)):
            ear = Box(left, y + (height - ear_h) / 2, ear_w, ear_h)
            shape = _shape(slide, ear, "B48732", role="麦穗")
            if slide is not None:
                old = shape._element.spPr.prstGeom
                old.getparent().replace(old, deepcopy(form))
        _text(slide, Box(x, y, width, name_h), item["label"], 17, RED, True, CENTER, "奖项")
        info = Box(x, y + name_h + 4, width, height - name_h - 4)
        _text(slide, info, item["note"], 12, GOLD, True, CENTER, "授奖信息")


def _notes(slide, items, b):
    heights = [24 + lines(r["text"], b.w - 6, 14) * 21 for r in items]
    _need(sum(heights) <= b.h, "分点超出区域，请缩短说明或增加该行权重。")
    spare = (b.h - sum(heights)) / len(items)
    y = b.y
    for i, (r, h) in enumerate(zip(items, heights)):
        if i and spare >= 6:
            _rule(slide, Box(b.x, y - spare / 2, b.w, 1))
        h += spare
        _text(slide, Box(b.x, y + 2, b.w, 22), r["label"], 14.5, RED, True)
        _text(slide, Box(b.x, y + 24, b.w, h - 24), r["text"], 14, role="分点段落")
        y += h


def _cells(slide, values, b, accent=False):
    for val, cell in zip(values, _partition(b, len(values), gap=4)):
        _shape(slide, cell, PALE if accent else FILL)
        _text(slide, Box(cell.x + 5, cell.y, cell.w - 10, cell.h), val, 13, INK, accent, CENTER)


def _structure(slide, p, b):
    items = p["items"]
    k = p["kind"]
    x, y, w, h = b.x, b.y, b.w, b.h
    if k == "strategy":
        _shape(slide, Box(x, y, w, 40), RED, MSO_SHAPE.TRAPEZOID, "目标层")
        _text(slide, Box(x + 18, y, w - 36, 40), p["title"], 18, WHITE, True, CENTER)
        _shape(slide, Box(x, y + h - 34, w, 34), PALE)
        _text(slide, Box(x + 5, y + h - 34, w - 10, 34), p["base"], 14, INK, True, CENTER)
        b = Box(x, y + 48, w, h - 90)
    if k == "tree":
        _shape(slide, Box(x + w * 0.22, y, w * 0.56, 36), RED)
        _text(slide, Box(x + w * 0.22, y, w * 0.56, 36), p["root"], 16, WHITE, True, CENTER)
        b = Box(x, y + 56, w, h - 56)
        centers = [c.x + c.w / 2 for c in _partition(b, len(items))]
        _shape(slide, Box(x + w / 2, y + 36, 1.3, 10), GOLD)
        _shape(slide, Box(centers[0], y + 46, centers[-1] - centers[0] + 1, 1.3), GOLD)
        for center in centers:
            _shape(slide, Box(center, y + 46, 1.3, 10), GOLD)
    for i, (r, c) in enumerate(zip(items, _partition(b, len(items), gap=5 if k == "chain" else GAP))):
        x, y, w, h = c.x, c.y, c.w, c.h
        if k == "maturity":
            active = i + 1 == p.get("current")
            _shape(slide, Box(x, y, w, 55), RED if active else PALE, role="分级标题")
            _text(slide, Box(x, y + 3, w, 20), f"第{i+1}级", 13, WHITE if active else GOLD,
                  True, CENTER, "级别")
            _text(slide, Box(x + 4, y + 23, w - 8, 29), r["label"], 16,
                  WHITE if active else INK, True, CENTER, "能力名称")
            _text(slide, Box(x + 4, y + 60, w - 8, h - 60), r["text"], 14, role="分点段落")
            continue
        if k == "chain":
            _shape(
                slide,
                Box(x, y, w, 31),
                RED if i == 0 else "973724",
                MSO_SHAPE.CHEVRON if i else MSO_SHAPE.PENTAGON,
                "业务环节",
            )
        elif k == "tree":
            _shape(slide, Box(x, y, w, 31), PALE)
        else:
            _shape(slide, Box(x, y + 30, w, 1.1), C["gold"])
        _text(
            slide,
            Box(x, y, w, 30) if k == 'board' else Box(x + 7, y, w - 14, 30),
            r["label"],
            15,
            WHITE if k == "chain" else RED,
            True,
            CENTER,
        )
        if k in ("board", "tree"):
            for j, (val, row) in enumerate(
                zip(r["cells"], _partition(Box(x, y + 35, w, h - 35), len(r["cells"]), False, 1))
            ):
                if j:
                    _rule(slide, row)
                _text(
                    slide,
                    row if k == 'board' else Box(x + 4, row.y, w - 8, row.h),
                    val,
                    13.5,
                    INK,
                    False,
                    CENTER if k == "tree" else PP_ALIGN.LEFT,
                )
        else:
            _text(slide, Box(x + 4, y + 37, w - 8, h - 37), r["text"], 14, role="分点段落")


def _decision(slide, p, b):
    items = p["items"]
    _text(slide, Box(b.x, b.y, b.w, 24), p["root"], 15, RED, True, CENTER)
    for r, box in zip(items, _partition(Box(b.x, b.y + 28, b.w, b.h - 28), len(items), False, 5)):
        x, y, w, h = box.x, box.y, box.w, box.h
        center = x + w / 2
        branch = w * 0.28
        _shape(slide, Box(center - branch / 2, y, branch, h), PALE)
        _text(slide, Box(center - branch / 2 + 4, y, branch - 8, h), r["label"], 14, INK, True, CENTER)
        side = (w - branch) / 2
        for j, val in enumerate(r["cells"]):
            pos = x if j == 0 else center + branch / 2
            tone = GOLD if j == 0 else RED
            _text(
                slide,
                Box(pos if j == 0 else pos + 50, y, side - 50, h),
                val,
                13,
                INK,
                False,
                RIGHT if j == 0 else PP_ALIGN.LEFT,
            )
            _text(
                slide,
                Box(pos + side - 49 if j == 0 else pos, y, 49, h),
                "← 是" if j == 0 else "否 →",
                13,
                tone,
                True,
                CENTER,
            )
        if box.y > b.y + 28:
            _rule(slide, Box(x, y - 2, w, 1))


def _lanes(slide, p, b):
    items = p["items"]
    k = p["kind"]
    x, y, w, h = b.x, b.y, b.w, b.h
    periods = p.get("periods", [])
    gantt = k == "gantt"
    lead = max(90, max(units(r["label"]) for r in items) * 13 + 16)
    owner = max(70, max(units(r["owner"]) for r in items) * 12 + 10) if gantt else 0
    end = (
        max(100, max(units(r["result"]) for r in items) * 12 + 12)
        if gantt and "result" in items[0]
        else 0
    )
    start = x + lead + owner + 4
    inner = w - lead - owner - end - 4
    _need(inner > 80, "左侧字段过长，请精简任务名称和责任人。")
    if periods:
        step = inner / len(periods)
        _text(slide, Box(x, y, lead, 23), p.get("root", "任务" if gantt else "工作项"), 13, GRAY, True)
        for i, label in enumerate(periods):
            _text(slide, Box(start + i * step, y, step, 23), label, 12, GRAY, True, CENTER)
        if owner:
            _text(slide, Box(x + lead, y, owner, 23), "责任方", 12, GRAY, True, CENTER)
        if end:
            _text(slide, Box(x + w - end, y, end, 23), "交付物", 12, GRAY, True, CENTER)
        y += 25
        h -= 25
    for i, (r, row) in enumerate(zip(items, _partition(Box(x, y, w, h), len(items), False, 4))):
        y, h = row.y, row.h
        if gantt:
            _text(slide, Box(x, y, lead, h), r["label"], 13, INK, True)
            _text(slide, Box(x + lead, y, owner, h), r["owner"], 12, GRAY, False, CENTER)
            if end:
                _text(slide, Box(x + w - end, y, end, h), r["result"], 12, INK, False, CENTER)
            for j in range(len(periods)):
                _shape(slide, Box(start + j * step, y, step - 2, h), FILL)
            _shape(
                slide,
                Box(
                    start + (r["start"] - 1) * step,
                    y + h * 0.26,
                    (r["end"] - r["start"] + 1) * step - 2,
                    h * 0.48,
                ),
                RED if i % 2 == 0 else C["gold"],
                role="工期",
            )
        else:
            _shape(slide, Box(x, y, lead, h), RED if k != "architecture" or i == 0 else "863426")
            _text(slide, Box(x + 4, y, lead - 8, h), r["label"], 13, WHITE, True, CENTER)
            _cells(
                slide, r["cells"], Box(start, y, inner, h), k == "architecture" and i == len(items) - 1
            )


def _bars(slide, p, b):
    k = p["kind"]
    items = p["items"]
    gap = k == "gap"
    ranking = k == "ranking"
    if ranking:
        items = sorted(items, key=lambda v: -v["value"])
    maximum = max(
        [p.get("reference", 0), 1e-10]
        + [max(r["actual"], r["target"]) if gap else r["value"] for r in items]
    )
    groups = _bar_groups(p, b.w)
    count = ceil(len(items) / groups)
    size = 11.5 if count > 11 else 13
    digits = p.get("decimals", 2 if gap else 1)

    def formatted(v):
        value = f"{v:,.{digits}f}"
        return value if "decimals" in p else value.rstrip("0").rstrip(".")

    for group, c in enumerate(_partition(b, groups, gap=22)):
        x, y, w, h = c.x, c.y, c.w, c.h
        label_w = max(62, max(units(r["label"]) * size for r in items) + 10) + (26 if ranking else 0)
        value_w = max(
            58, max(units(formatted(r["actual"] if gap else r["value"])) * size for r in items) + 9
        )
        note_w = max([0] + [units(r["note"]) * size + 12 for r in items if "note" in r])
        trailing = 3 * value_w if gap else value_w + note_w
        plot = w - label_w - trailing - 8
        _need(plot >= 48, "数据条空间不够，请增加栏宽或缩短单位。")
        if gap:
            for i, txt in enumerate([p.get("baseline", "目标"), p.get("observed", "实际"), "差值"]):
                _text(
                    slide,
                    Box(x + w - trailing + i * value_w, y, value_w, 19),
                    txt,
                    12,
                    GRAY,
                    True,
                    RIGHT,
                )
            y += 23
            h -= 23
        row_h = h / count
        for i, r in enumerate(items[group * count : (group + 1) * count]):
            index = i + group * count
            ry = y + i * row_h
            if i:
                _rule(slide, Box(x, ry, w, 1))
            if ranking:
                rank = next(j for j, a in enumerate(items) if a["value"] == r["value"]) + 1
                _text(slide, Box(x, ry, 23, row_h), rank, size, RED if rank <= 3 else GRAY, True)
            offset = 26 if ranking else 0
            _text(slide, Box(x + offset, ry, label_w - offset, row_h), r["label"], size, INK, True)
            v = r["actual"] if gap else r["value"]
            color = RED if index == 0 or (ranking and rank <= 3) else C["gold"]
            bh = min(13, row_h * 0.39)
            center = ry + row_h / 2
            _shape(slide, Box(x + label_w, center - bh / 2, plot, bh), FILL)
            if v:
                _shape(
                    slide,
                    Box(x + label_w, center - bh / 2, plot * v / maximum, bh),
                    color,
                    role="数据条",
                )
            reference = r["target"] if gap else p.get("reference")
            if reference is not None:
                _shape(
                    slide,
                    Box(x + label_w + plot * reference / maximum - 1, center - bh * 0.78, 2, bh * 1.56),
                    INK,
                    role="参照线",
                )
            start = x + w - trailing
            if gap:
                difference = Decimal(str(v)) - Decimal(str(r["target"]))
                for j, num in enumerate([r["target"], v, difference]):
                    val = ("+" if j == 2 and num > 0 else "") + formatted(num)
                    _text(
                        slide,
                        Box(start + j * value_w, ry, value_w, row_h),
                        val,
                        size,
                        RED if j == 2 else INK,
                        j != 0,
                        RIGHT,
                    )
            else:
                _text(slide, Box(start, ry, value_w, row_h), formatted(v), size, INK, True, RIGHT)
                if r.get("note"):
                    _text(
                        slide,
                        Box(start + value_w, ry, note_w, row_h),
                        r["note"],
                        size,
                        GRAY,
                        False,
                        RIGHT,
                    )


def _gallery(slide, items, b, edge=None):
    ratios = []
    for item in items:
        with Image.open(item["src"]) as image:
            ratios.append(image.width / image.height)

    # Both the row and its middle picture (or gutter) must share a centre.
    # Equalise the two spans with native picture padding on the shorter side.
    count = len(items)
    mid = count // 2
    left = sum(ratios[:mid])
    right = sum(ratios[count - mid:])
    padding = [None] * count
    if mid and abs(left - right) > 1e-8:
        wider = range(mid) if left > right else range(count - mid, count)
        photos = [i for i in wider if items[i].get('fit') == 'cover']
        adjustable = sum(ratios[i] for i in photos)
        difference = abs(left - right)
        if adjustable > difference:
            for i in photos:
                ratios[i] *= 1 - difference / adjustable
        else:
            outer = 0 if left < right else count - 1
            ratios[outer] += difference
            padding[outer] = 'left' if left < right else 'right'
    span = sum(ratios)
    total_gap = GAP * (count - 1)
    available = b.w - total_gap
    caption_h = 19
    while True:
        height = min(available / span, b.h - caption_h - 3)
        _need(height > 0 and height * min(ratios) > 16, "图片过密，请减少同排图片或精简图注。")
        widths = [ratio * height for ratio in ratios]
        needed = max(lines(it["label"], w, 13) for it, w in zip(items, widths)) * 19
        if needed <= caption_h:
            break
        caption_h = needed

    x = _aligned_x(b, span * height + total_gap, edge)
    y = b.y + (b.h - height - caption_h - 3) / 2
    for item, width, pad in zip(items, widths, padding):
        fit = 'contain' if pad else item.get('fit', 'contain')
        _photo(slide, item["src"], Box(x, y, width, height), pad=pad, fit=fit)
        caption = Box(x, y + height + 3, width, caption_h)
        _text(slide, caption, item["label"], 13, INK, True, CENTER, "图注")
        x += width + GAP


def _pictures(slide, p, b, edge=None):
    items = p["items"]
    k = p["kind"]
    if k == "screenshot":
        photo = Box(b.x, b.y, b.w * 0.55, b.h)
        actual = _photo(slide, p["src"], photo, edge="left")
        notes = []
        for i, r in enumerate(items, 1):
            entry = dict(r)
            if "anchor" in r:
                entry["label"] = str(i) + "　" + r["label"]
                if actual:
                    fx, fy = r["anchor"]
                    x = actual.x + fx * (actual.w - 18)
                    y = actual.y + fy * (actual.h - 18)
                    badge = _shape(slide, Box(x, y, 18, 18), RED, MSO_SHAPE.OVAL, "截图标记")
                    tf = badge.text_frame
                    tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = 0
                    comp._write(tf, i, 11, WHITE, True, CENTER)
            notes.append(entry)
        _notes(slide, notes, Box(b.x + photo.w + GAP, b.y, b.w - photo.w - GAP, b.h))
        return
    if k == "gallery":
        _gallery(slide, items, b, edge)
        return
    # Keep the before/after pair under its own headings and mirror the outer inset.
    slots = _partition(b, 2)
    inset = 0
    if items[0].get("src"):
        widths = []
        for item, slot in zip(items, slots):
            height = slot.h - 30 - lines(item["text"], slot.w, 14) * 21
            with Image.open(item["src"]) as image:
                widths.append(min(slot.w, height * image.width / image.height))
        inset = (slots[0].w - max(widths)) / 2
    for r, slot, side in zip(items, slots, ("left", "right")):
        x, y, w, h = slot.x, slot.y, slot.w, slot.h
        _text(slide, Box(x, y, w, 22), r["label"], 15, RED, True)
        th = lines(r["text"], w, 14) * 21
        if r.get("src"):
            photo = Box(x + inset, y + 26, w - 2 * inset, h - 30 - th)
            _photo(slide, r["src"], photo, edge=side)
            y += h - th
        else:
            y += 26
        _text(slide, Box(x, y, w, th), r["text"], 14)


def render(slide, p, b, axis_ids, card_draw, chart_draw, edge=None):
    k = p["kind"]
    items = p.get("items", [])
    box = _heading_box(slide, p, b)
    if k == "chart":
        if slide is not None:
            chart_draw(slide, p["chart"], box.emu())
    elif k in PLOTS | TABLES:
        # Reuse the native chart and table engine with the exact allocated frame.
        spec = {"panels": [p], "source": "原表"}
        parts, _, _ = comp._layout(spec, 0, False, canvas=b)
        if slide is not None:
            comp.draw_panel(slide, p, parts[0], axis_ids, heading=False)
    elif k in ("numbers", "records"):
        _numbers(slide, p, box)
    elif k == "honors":
        _honors(slide, p, box, edge)
    elif k in ("insights", "case"):
        _notes(slide, items, box)
    elif k == "cards":
        widths, height = _card_row(items, box.w, box.h)
        _need(height <= box.h + .01, '卡片超高。')
        x = box.x
        for item, width in zip(items, widths):
            cell = Box(x, box.y, width, box.h)
            x += width + GAP
            _need(
                lines(item["title"], cell.w - (64 if item.get("icon") else 16), 14) == 1,
                "经典卡标题过长。",
            )
            if slide is not None:
                card_draw(slide, item, cell)
    elif k in ("strategy", "tree", "chain", "maturity", "board"):
        _structure(slide, p, box)
    elif k == "decision":
        _decision(slide, p, box)
    elif k in ("architecture", "tracks", "milestones", "gantt"):
        _lanes(slide, p, box)
    elif k in ("bars", "ranking", "gap"):
        _bars(slide, p, box)
    elif k in ("screenshot", "gallery", "compare"):
        _pictures(slide, p, box, edge)
    else:
        raise ValueError("未知组件 " + str(k))


def draw(slide, spec, bh, axis_ids, card_draw, chart_draw):
    parts, src = plan(spec, bh)
    for p, b in parts:
        before = len(slide.shapes)
        at_left = abs(b.x - src.x) < 1 / U
        at_right = abs(b.x + b.w - src.x - src.w) < 1 / U
        edge = None
        if at_left != at_right:
            edge = "left" if at_left else "right"
        render(slide, p, b, axis_ids, card_draw, chart_draw, edge)
        for shape in list(slide.shapes)[before:]:
            x, y, w, h = b.emu()
            _need(
                shape.left >= x - 2
                and shape.top >= y - 2
                and shape.left + shape.width <= x + w + 2
                and shape.top + shape.height <= y + h + 2,
                p["kind"] + " 组件越界。",
            )
    comp._label(slide, "自由组合出处", src, spec["source"], 10.5, GRAY)
