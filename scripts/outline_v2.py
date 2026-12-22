#!/usr/bin/env python3
"""Outline v2 normalization and validation shared by generator and tests."""
from copy import deepcopy
import composition
import facts
import grid
from collections import Counter
import math
import re
from pathlib import Path

NATIVE_CHART_TYPES = {
    "column", "clustered_column", "column_stacked", "stacked_column", "column_100",
    "bar", "clustered_bar", "bar_stacked", "stacked_bar", "bar_100",
    "line", "line_plain", "area", "area_stacked", "pie", "doughnut", "radar",
    "scatter", "bubble", "combo",
}
CUSTOM_CHART_TYPES = {
    "waterfall", "funnel", "gauge", "heatmap", "treemap", "pareto", "bullet",
}
# Public compatibility name: custom-rendered contracts are supported, not degraded.
STABLE_CHART_TYPES = NATIVE_CHART_TYPES | CUSTOM_CHART_TYPES
DEGRADED_CHART_TYPES = set()
ALIASES = {"donut": "doughnut", "stacked_area": "area_stacked", "xy": "scatter"}
SPECIAL_PURPOSES = {"cover", "toc", "ending", "section"}
CONTENT_PURPOSES = {
    "compose", "single", "dual", "ruled", "cards", "chart", "cards_chart", "flow", "image",
    "kpi", "matrix", "quadrant", "ranking", "timeline", "evidence",
}
DENSITY_TARGETS = {'L1': (0, 250), 'L2': (300, 450), 'L3': (550, 700)}
IMAGE_POSITIONS = {"left", "right", "full", "contain", "cover"}
IMAGE_FITS = {"contain", "cover"}
PAGE_STYLES = {'d1': 'cards', 'd2': 'ruled', 'd3': 'single', 'd4': 'dual'}
ICON_NAMES = frozenset({
    'cpu', 'server', 'database', 'network', 'messages-square',
    'chart-no-axes-combined', 'wallet', 'shield-check', 'gauge', 'headset',
    'workflow', 'users', 'landmark', 'factory', 'lightbulb', 'zap',
})


def _count_mismatch(headline, body):
    claim = re.search(r'(?:重叠|交集|共同入选|同时入选)(?:有|为|共)?([一二三四五六七八九]|\d+)\s*(?:个|省|家|区|地|座|项)', headline)
    if not claim:
        return None
    raw = claim[1]
    count = int(raw) if raw.isdigit() else '一二三四五六七八九'.index(raw)+1
    # Use a nearby explicit enumeration, never a guess from the number of commas.
    listing = re.search(r'(?:^|[：，。；\n])([\w]{1,10}(?:、[\w]{1,10})+?)(?:同时位列|同时入选|共同入选|同属|均在)', body)
    if listing:
        members = set(listing[1].split('、'))
        if len(members) != count:
            return f'名单复算：标题或横幅称重叠 {count}，正文列举 {len(members)} 项，请核对名单与统计范围。'
    return None


def review_wording(title, banner, body):
    """Flag specific passages for an editor. Never change a quotation or infer a fact."""
    warnings = []
    headline = title + ' ' + banner
    words = headline + ' ' + body
    mismatch = _count_mismatch(headline, body)
    if mismatch:
        warnings.append(mismatch)
    if '翻番' in headline:
        span = re.search(r'由([0-9.]+)([万亿千]?[件户元台个单人次]+)(?:增至|升至|增长至)([0-9.]+)\2',body)
        if span and all(n.replace('.', '', 1).isdigit() for n in (span[1],span[3])) and float(span[1]) > 0:
            ratio = float(span[3])/float(span[1])
            if abs(ratio-2) > .1:
                warnings.append(f'倍数复核：按正文起止值约为原来的 {ratio:.2f} 倍，请核实“翻番”及跨期统计口径。')
    if (re.search('领先|落后|高于|低于|差距|排名', headline) and
            re.search('口径(?:并不|不|有)|不同口径|不可直比|不可直接|时点不同', words)):
        warnings.append('可比性：页内提示口径或时点不同，请逐项核实标题中的排序。')
    if (re.search('获批|必然批准|自动通过', headline) and
            re.search('不予批准|是否批准|作出决定|审批决定', body)):
        warnings.append('审批结果：作出决定的期限不能直接写成获批承诺。')
    if re.search(r'已(?:落地|交付|签约|回款)', headline) and re.search('仅为计划|仍待签约|尚未交付', body):
        warnings.append('进度：按同一项目核实标题中的完成状态。')
    if re.search(r'签约.{0,16}(增至|扩大到|增长|增到).{0,12}(落地|成果)|(?:落地|成果).{0,8}由签约.{0,12}增至', headline):
        warnings.append('可比性：签约和成果落地处在不同环节，分列两项进度。')
    if re.search('构建立体生态|持续赋能|全面赋能|多维度协同|实现全面跃升', headline):
        warnings.append('标题请写出业务对象、实际变化或待决定的事项。')
    subject = title.rsplit('：', 1)[-1].strip()
    summary = re.sub(r'\s+', '', banner).rstrip('。')
    if summary and summary == re.sub(r'\s+', '', subject).rstrip('。'):
        warnings.append('S 横幅重复标题，请补入直接支持标题的比较、数据或适用条件。')

    words = '\n'.join((title, banner, body))
    if re.search(r'(本次|所给|现有)(素材|材料)(未提供|没有给出)|随附[《“]?.{1,60}\.(?:md|csv|xlsx|json)\b', words, re.I):
        warnings.append('正文疑有写稿过程或附件文件名。写出实际缺项、影响和核实方式，来源写发布单位与期间。')
    words = re.sub(r'《[^》\n]+》|“[^”\n]+”|「[^」\n]+」', '', words)
    phrasing = re.findall(r'说白了|先说结论|一句话概括|关键在于[：:]|[三四五数几]道?闸门|三项闸门|资源压到|收成可复用|加码[/／]退出', words)
    if phrasing:
        warnings.append('复核“' + '、'.join(dict.fromkeys(phrasing)) + '”。直接写业务动作、条件和责任，正式名称及引文保留。')
    sentences = [re.sub(r'^[^：\n]{2,8}：', '', line.strip()) for line in re.split(r'[。\n]', body)]
    repeats = [line for line, n in Counter(sentences).items() if n > 1 and len(line) >= 22]
    if repeats:
        warnings.append('多处重复“' + repeats[0][:22] + '…”，核对能否合并或改写成不同对象间的差异。')
    instruction = re.findall(
        r'(?:[一二三四五十\d]+分钟|一页|一张图|一句话)(?:讲清|说清|看懂|读懂|讲透)|'
        r'(?:会上|需要|重点|应当|还要|应)追问|有哪些可核实|有可核实进展|'
        r'本页(?:展示|旨在|主要|讲述)|下面(?:介绍|分析)|经营问法|核验建议|待补充|'
        r'不代(?:公司|企业|领导)|按题意|题目要求|牵头角色为拟任|按要求撰写', words)
    if instruction:
        quotes = '、'.join(dict.fromkeys(instruction))
        warnings.append(f'“{quotes}”像写稿指令。改写为实际业务结果、工作安排或需要决定的事项。')

    vague = re.findall(r'盈利弹性释放|造血能力增强|投资强度收敛|收入增长质量较高|经营韧性凸显|'
                       r'稳中向好|协同发力|全面赋能|持续深化|全面提升|形成闭环|打造.{0,6}新引擎|'
                       r'表现分化|节奏放缓|效益待证|流失仍在加剧', words)
    if vague:
        examples = '、'.join(dict.fromkeys(vague))
        warnings.append(f'复核“{examples}”。写明具体指标和对照期，删去无证据的评价或归因。')

    labels = re.findall(r'(?m)^\s*(解读|说明|结论|背景|局限|边界|看点|启示|进展|情况|意义|分析)[：:]', body)
    repeated = [label for label, count in Counter(labels).items() if count > 1]
    if repeated:
        warnings.append('多处用“' + '、'.join(repeated) + '”作概括语。改用各点的业务对象或比较时段。')

    claim = re.search(r'(?:缺少?|未披露|没有)(?:相关|业务|具体)?收入(?!明细|构成|拆分|分项|分布|结构|占比|增速|来源|分解|细分)',
                      title + '\n' + banner)
    if claim and re.search(r'收入(?:为|达|达到|约|共|合计)?\s*[\d,.]+\s*[亿万千百]*元', body):
        warnings.append('标题或横幅称缺收入数据，正文已有收入金额。核对是否仅缺部分产品、客户或续约明细。')
    return warnings


def _normalize_ruled(slide, page):
    sections = slide.get('sections')
    if not isinstance(sections, list) or not 2 <= len(sections) <= 3:
        raise ValueError(f'P{page} D2: 细红线版需要 2 或 3 个 sections。')
    if any(k in slide for k in ('content', 'cards', 'chart', 'charts', 'bodies', 'image', 'layout')):
        raise ValueError(f'P{page} D2: 栏题、可选副题和正文全部写在 sections 中。')
    for i, section in enumerate(sections, 1):
        where = f'P{page} D2 第{i}栏'
        if not isinstance(section, dict) or set(section) - {'title', 'subtitle', 'content', 'points'}:
            raise ValueError(f'{where}: 使用 title、可选 subtitle 和 points 或 content。')
        if 'subtitle' in section and not _nonempty(section['subtitle']):
            raise ValueError(f'{where}: 副题为空时省略 subtitle。')
        _normalize_card(section, where)


def _warn(warnings, slide_no, code, message):
    warnings.append({"slide": slide_no, "code": code, "message": message})


def _number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v)


def _finite_array(value):
    return isinstance(value, list) and all(_number(v) for v in value)


def _validate_categories_series(ch, ctype, slide_no, hard_errors, one_series=False,
                                non_negative=False):
    """Validate category-chart data and return the series list when structurally usable."""
    prefix = f"P{slide_no}:"
    categories = ch.get("categories")
    series = ch.get("series")
    if not isinstance(categories, list) or not categories:
        hard_errors.append(f"{prefix} chart.categories must be a non-empty array")
        categories = []
    elif any(value is None for value in categories):
        hard_errors.append(f"{prefix} chart.categories must not contain null values")
    if not isinstance(series, list) or not series:
        hard_errors.append(f"{prefix} chart.series must be a non-empty array")
        return []
    if one_series and len(series) != 1:
        hard_errors.append(f"{prefix} {ctype} requires exactly one series")
    for si, item in enumerate(series, 1):
        if not isinstance(item, dict):
            hard_errors.append(f"{prefix} series {si} must be an object")
            continue
        values = item.get("values")
        if not isinstance(values, list):
            hard_errors.append(f"{prefix} series {si}.values must be an array")
            continue
        if not values:
            hard_errors.append(f"{prefix} series {si}.values must not be empty")
        if len(values) != len(categories):
            hard_errors.append(
                f"{prefix} series {si} length {len(values)} != categories length {len(categories)}")
        if not _finite_array(values):
            hard_errors.append(f"{prefix} series {si} contains non-finite or non-numeric values")
        elif non_negative and any(value < 0 for value in values):
            hard_errors.append(f"{prefix} {ctype} series {si} values must be non-negative")
    return series


def _validate_xy_chart(ch, ctype, slide_no, hard_errors):
    prefix = f"P{slide_no}:"
    categories = ch.get("categories")
    series = ch.get("series")
    if not isinstance(series, list) or not series:
        hard_errors.append(f"{prefix} chart.series must be a non-empty array")
        return
    if categories is not None and not isinstance(categories, list):
        hard_errors.append(f"{prefix} chart.categories must be an array when supplied")
        categories = None
    for si, item in enumerate(series, 1):
        if not isinstance(item, dict):
            hard_errors.append(f"{prefix} series {si} must be an object")
            continue
        values = item.get("values")
        if not isinstance(values, list):
            hard_errors.append(f"{prefix} series {si}.values must be an array")
            continue
        if not values:
            hard_errors.append(f"{prefix} series {si}.values must not be empty")
        if not _finite_array(values):
            hard_errors.append(f"{prefix} series {si} contains non-finite or non-numeric values")
        xs = item.get("x_values") if "x_values" in item else categories
        if not isinstance(xs, list) or not xs:
            hard_errors.append(
                f"{prefix} {ctype} series {si} needs a non-empty numeric x_values array")
        elif len(xs) != len(values) or not _finite_array(xs):
            hard_errors.append(
                f"{prefix} {ctype} series {si} needs numeric x_values matching values")
        if ctype == "bubble":
            sizes = item.get("sizes")
            if not isinstance(sizes, list) or len(sizes) != len(values) or not _finite_array(sizes):
                hard_errors.append(
                    f"{prefix} bubble series {si} needs matching numeric x_values/values/sizes")
            elif any(size <= 0 for size in sizes):
                hard_errors.append(f"{prefix} bubble series {si} sizes must all be greater than zero")


def _validate_gauge(ch, slide_no, hard_errors):
    prefix = f"P{slide_no}:"
    if "value" in ch:
        missing = [key for key in ("min", "max", "target") if key not in ch]
        if missing:
            hard_errors.append(f"{prefix} gauge value form requires value/min/max/target")
            return
        fields = {key: ch.get(key) for key in ("value", "min", "max", "target")}
        if not all(_number(value) for value in fields.values()):
            hard_errors.append(f"{prefix} gauge value/min/max/target must be finite numbers")
            return
        if fields["min"] >= fields["max"]:
            hard_errors.append(f"{prefix} gauge min must be less than max")
        if not fields["min"] <= fields["value"] <= fields["max"]:
            hard_errors.append(f"{prefix} gauge value must be within min/max")
        if not fields["min"] <= fields["target"] <= fields["max"]:
            hard_errors.append(f"{prefix} gauge target must be within min/max")
        return

    series = ch.get("series")
    if not isinstance(series, list) or len(series) != 1:
        hard_errors.append(f"{prefix} gauge requires value/min/max/target or exactly one series")
        return
    item = series[0]
    if not isinstance(item, dict):
        hard_errors.append(f"{prefix} series 1 must be an object")
        return
    values = item.get("values")
    if not isinstance(values, list) or len(values) != 1 or not _finite_array(values):
        hard_errors.append(f"{prefix} gauge series must contain exactly one finite numeric value")
        return
    low, high = ch.get('min', 0), ch.get('max', 100)
    if not _number(low) or not _number(high) or low >= high:
        hard_errors.append(f'{prefix} gauge min must be less than max')
    elif any(not _number(v) or not low <= v <= high for v in (values[0], ch.get('target', low))):
        hard_errors.append(f'{prefix} gauge value and reference must be within min/max')


def _validate_heatmap(ch, slide_no, hard_errors):
    """Validate matrix input while retaining the category/series compatibility form."""
    prefix = f"P{slide_no}:"
    if not any(key in ch for key in ("x", "y", "matrix")):
        series = _validate_categories_series(ch, "heatmap", slide_no, hard_errors)
        categories = ch.get("categories")
        if (isinstance(categories, list) and categories and series and
                all(isinstance(item, dict) and isinstance(item.get("values"), list)
                    for item in series)):
            ch["x"] = list(categories)
            ch["y"] = [item.get("name", index + 1) for index, item in enumerate(series)]
            ch["matrix"] = [list(item["values"]) for item in series]
        return

    error_count = len(hard_errors)
    xs, ys, matrix = ch.get("x"), ch.get("y"), ch.get("matrix")
    if not isinstance(xs, list) or not xs:
        hard_errors.append(f"{prefix} heatmap.x must be a non-empty array")
        xs = []
    elif any(value is None for value in xs):
        hard_errors.append(f"{prefix} heatmap.x must not contain null values")
    if not isinstance(ys, list) or not ys:
        hard_errors.append(f"{prefix} heatmap.y must be a non-empty array")
        ys = []
    elif any(value is None for value in ys):
        hard_errors.append(f"{prefix} heatmap.y must not contain null values")
    if not isinstance(matrix, list) or not matrix:
        hard_errors.append(f"{prefix} heatmap.matrix must be a non-empty array")
        return
    if len(matrix) != len(ys):
        hard_errors.append(f"{prefix} heatmap matrix row count must match y length")
    for ri, row in enumerate(matrix, 1):
        if not isinstance(row, list):
            hard_errors.append(f"{prefix} heatmap matrix row {ri} must be an array")
        elif not row:
            hard_errors.append(f"{prefix} heatmap matrix row {ri} must not be empty")
        elif len(row) != len(xs):
            hard_errors.append(f"{prefix} heatmap matrix row {ri} length must match x length")
        elif not _finite_array(row):
            hard_errors.append(f"{prefix} heatmap matrix row {ri} must contain finite numbers")
    if len(hard_errors) == error_count:
        # Canonicalize the public x/y/matrix contract to the renderer's category/series form.
        ch["categories"] = list(xs)
        ch["series"] = [
            {"name": label, "values": list(row)} for label, row in zip(ys, matrix)
        ]


def _validate_bullet(ch, slide_no, hard_errors):
    prefix = f"P{slide_no}:"
    actual, target = ch.get("actual"), ch.get("target")
    if actual is None or target is None:
        series = ch.get("series")
        if isinstance(series, list) and series:
            normalized = []
            for si, item in enumerate(series, 1):
                if not isinstance(item, dict):
                    hard_errors.append(f"{prefix} bullet series {si} must be an object")
                    continue
                values = item.get("values")
                row_actual = item.get("actual", values[0] if isinstance(values, list) and values else None)
                row_target = item.get(
                    "target", values[1] if isinstance(values, list) and len(values) > 1 else target)
                if not _number(row_actual) or not _number(row_target):
                    hard_errors.append(
                        f"{prefix} bullet series {si} requires finite actual and target values")
                elif row_actual < 0 or row_target < 0:
                    hard_errors.append(
                        f"{prefix} bullet series {si} actual/target must be non-negative")
                else:
                    normalized.append({**item, "values": [row_actual], "target": row_target})
            if normalized and len(normalized) == len(series):
                ch["series"] = normalized
            return
        hard_errors.append(f"{prefix} bullet requires actual and target")
        return
    if not _number(actual) or not _number(target):
        hard_errors.append(f"{prefix} bullet actual/target must be finite numbers")
        return
    if actual < 0 or target < 0:
        hard_errors.append(f"{prefix} bullet actual/target must be non-negative")
    minimum, maximum = ch.get("min"), ch.get("max")
    if minimum is not None or maximum is not None:
        if not _number(minimum) or not _number(maximum) or minimum >= maximum:
            hard_errors.append(f"{prefix} bullet min/max must be finite numbers with min < max")
        elif not (minimum <= actual <= maximum and minimum <= target <= maximum):
            hard_errors.append(f"{prefix} bullet actual/target must be within min/max")
    ch["series"] = [{"name": ch.get("name", ""), "values": [actual], "target": target}]


def _validate_chart(ch, ctype, slide_no, hard_errors):
    if ctype in ("scatter", "bubble"):
        _validate_xy_chart(ch, ctype, slide_no, hard_errors)
        return
    if ctype == "gauge":
        _validate_gauge(ch, slide_no, hard_errors)
        return
    if ctype == "heatmap":
        _validate_heatmap(ch, slide_no, hard_errors)
        return
    if ctype == "bullet":
        _validate_bullet(ch, slide_no, hard_errors)
        return

    if 'series' not in ch and 'values' in ch and ctype in ('bar','column','line','pie','doughnut'):
        ch['series'] = [dict(name=ch.get('title') or ch.get('unit') or '数值', values=ch.pop('values'))]
    one_series = ctype in {"pie", "doughnut", "waterfall", "funnel", "treemap", "pareto"}
    non_negative = ctype in {"funnel", "treemap", "pareto"}
    series = _validate_categories_series(
        ch, ctype, slide_no, hard_errors, one_series=one_series, non_negative=non_negative)

    if ctype == "waterfall" and "total_indices" in ch:
        indices = ch.get("total_indices")
        category_count = len(ch.get("categories")) if isinstance(ch.get("categories"), list) else 0
        if not isinstance(indices, list):
            hard_errors.append(f"P{slide_no}: waterfall.total_indices must be an array")
        elif any(not isinstance(index, int) or isinstance(index, bool) or
                 index < 0 or index >= category_count for index in indices):
            hard_errors.append(f"P{slide_no}: waterfall.total_indices contains an invalid index")

    if ctype == 'combo' and (ch.get('secondary_axis') or ch.get('experimental_combo')) and len(series) < 2:
        hard_errors.append(f'P{slide_no}: 双轴组合图至少需要一个柱形系列和一个折线系列。')
    if ctype == "combo" and "line_series_idx" in ch:
        index = ch.get("line_series_idx")
        if not isinstance(index, int) or isinstance(index, bool):
            hard_errors.append(f"P{slide_no}: combo.line_series_idx must be an integer")
        elif index < 0 or index >= len(series):
            hard_errors.append(f"P{slide_no}: combo.line_series_idx is out of range")


def _normalize_image_contract(image, slide_no, warnings, recoverable_errors):
    raw_position = image.get("position", image.get("layout"))
    if raw_position is not None:
        position = str(raw_position).lower()
        if position not in IMAGE_POSITIONS:
            message = f"P{slide_no}: image.position {raw_position!r} is invalid; normalized to 'right'"
            recoverable_errors.append(message)
            _warn(warnings, slide_no, "image_position", message)
            image["position"] = "right"
        else:
            image["position"] = position
    raw_fit = image.get("fit")
    if raw_fit is not None:
        fit = str(raw_fit).lower()
        if fit not in IMAGE_FITS:
            message = f"P{slide_no}: image.fit {raw_fit!r} is invalid; normalized to 'contain'"
            recoverable_errors.append(message)
            _warn(warnings, slide_no, "image_fit", message)
            image["fit"] = "contain"
        else:
            image["fit"] = fit


def _nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def _normalize_pair(slide, page):
    """A two-chart page is a pair of classic cards with one plot each."""
    charts = slide.pop('charts')
    if (slide['purpose'] != 'chart' or not isinstance(charts, list) or len(charts) != 2
            or any(k in slide for k in ('chart', 'cards', 'content', 'image', 'bodies', 'sections'))):
        raise ValueError(f'P{page}: 双图用 purpose=chart 和两项 charts，解读分别写在图内。')
    slide['purpose'] = 'cards'
    slide['cards'] = []
    for index, item in enumerate(charts, 1):
        if not isinstance(item, dict) or any(k in item for k in ('chart', 'blocks', 'image', 'charts')):
            raise ValueError(f'P{page} 第{index}图: 请在图中直接填写 title、type、数据和 points。')
        card = {key: item[key] for key in ('title', 'points', 'content') if key in item}
        card['chart'] = {key: value for key, value in item.items() if key not in card}
        slide['cards'].append(card)


def _normalize_card(card, where):
    if not isinstance(card, dict) or not _nonempty(card.get('title')):
        raise ValueError(f'{where}: 缺少卡片标题 title。')
    icon = card.get('icon')
    if icon is not None:
        if icon not in ICON_NAMES:
            raise ValueError(f'{where}: icon 必须来自内置图标目录。')
        asset = Path(__file__).resolve().parent.parent / 'assets' / 'icons' / f'{icon}.png'
        if not asset.is_file() or asset.stat().st_size < 400:
            raise ValueError(f'{where}: 内置图标 {icon} 缺少有效图片资源。')
    if 'image_h' in card and (not _number(card['image_h']) or card['image_h'] < 0):
        raise ValueError(f'{where}: image_h 需为非负数。')
    if card.get('image_h'):
        card['image_h'] = round(card['image_h'])
    if 'points' in card:
        points = card.pop('points')
        if 'content' in card or not isinstance(points, list) or not points:
            raise ValueError(f'{where}: points 和 content 选填一个非空数组。')
        card['content'] = []
        for i, point in enumerate(points, 1):
            if not isinstance(point, dict) or not _nonempty(point.get('text')):
                raise ValueError(f'{where} 第{i}点: 需要 label 和 text。')
            grid.clean_point(point)
            label = point.get('label')
            if not isinstance(label, str) or not re.fullmatch(r'[^：:\s]{2,8}', label):
                raise ValueError(f'{where} 第{i}点: label 用 2–8 字概括，冒号自动添加。')
            card['content'].append({'lvl': 'h3', 'text': label + '：' + point['text'].strip()})
    blocks = card.get('content')
    if (not isinstance(blocks, list) or not blocks or 'blocks' in card
            or any(not isinstance(b, dict) or not _nonempty(b.get('text')) for b in blocks)):
        raise ValueError(f'{where}: 用 points 或 content 提供卡内分点。')


def _normalize_cards(slide, page, errors):
    cards = slide.get('cards')
    if not isinstance(cards, list) or not cards:
        raise ValueError(f'P{page}: cards 需要非空数组。')
    if slide['purpose'] == 'cards' and any(slide.get(k) for k in ('content', 'chart', 'bodies', 'sections')):
        raise ValueError(f'P{page}: cards 正文写入每张卡内，通栏图请使用 cards_chart。')
    for i, card in enumerate(cards, 1):
        _normalize_card(card, f'P{page} 第{i}卡')
        if (card.get('image_h') or slide['layout'] == '2x2-image') and not card.get('image'):
            raise ValueError(f'P{page} 第{i}卡: 预留图片区需要提供 image 素材。')
    icon_count = sum(bool(c.get('icon')) for c in cards)
    if icon_count > 2:
        raise ValueError(f'P{page}: 每页最多选择两张带图标的卡片。')
    if icon_count and slide['purpose'] != 'cards':
        raise ValueError(f'P{page}: 内置图标仅用于经典卡片页。')
    paired = any('chart' in c for c in cards)
    staged = any('premise' in c or 'result' in c for c in cards)
    if not (paired or staged):
        return
    if (slide['purpose'] != 'cards' or (paired and staged)
            or slide['layout'] not in ('', '1xn', f'1x{len(cards)}')
            or any('image' in c or 'image_h' in c for c in cards)):
        raise ValueError(f'P{page}: 阶段卡或双图各自占一行，请检查布局与图片。')
    if staged:
        if not 2 <= len(cards) <= 6 or any(not _nonempty(c.get(k)) for c in cards for k in ('premise', 'result')):
            raise ValueError(f'P{page}: 2–6 张阶段卡均需 premise、content 或 points、result。')
        slide['layout'] = f'1x{len(cards)}'
        return
    if len(cards) != 2:
        raise ValueError(f'P{page}: 每页双图需两张卡。')
    for i, card in enumerate(cards, 1):
        ch = card.get('chart')
        where = f'{page} 第{i}图'
        if not isinstance(ch, dict) or 'title' in ch:
            raise ValueError(f'P{where}: 请填图表数据，图名与单位写入卡片标题。')
        raw = str(ch.get('type') or 'column').lower().replace('-', '_')
        ch['type'] = ALIASES.get(raw, raw)
        if ch['type'] not in NATIVE_CHART_TYPES:
            raise ValueError(f'P{where}: 双图使用原生图型，请检查 type。')
        _validate_chart(ch, ch['type'], where, errors)


def clean_banner(text):
    # Preserve decimal points, versions and URLs. Keep separate lines separate.
    text = re.sub(r'[。．.]+(?=[ \t]*(?:\n|$))', '', text.strip())
    return re.sub(r'[。．]+[ \t]*', '，', text)


def _normalize_content(slide):
    """Resolve legacy fields once so preflight and rendering see the same data."""
    purpose = slide['purpose']
    if not slide.get('section_titles') and slide.get('subtitle'):
        slide['section_titles'] = [part.strip() for part in slide['subtitle'].splitlines() if part.strip()]
    if purpose in ('cards', 'cards_chart'):
        slide['layout'] = (slide.get('layout') or '').lower()
    if purpose == 'flow' and not slide.get('content'):
        slide['content'] = slide.get('details') or []
    if purpose == 'evidence' and not slide.get('evidence'):
        slide['evidence'] = slide.get('items') or []
    bodies = slide.get('bodies') or []
    if purpose == 'single' and bodies and not slide.get('content'):
        slide['content'] = [block for item in bodies for block in item.get('blocks') or []]
    if purpose == 'dual' and bodies and slide.get('sections') is None:
        slide['sections'] = []
        for item in bodies:
            blocks = list(item.get('blocks') or [])
            heading = next((b for b in blocks if b.get('lvl') == 'h1'), None)
            if heading:
                blocks.remove(heading)
            slide['sections'].append({'subtitle': heading.get('text', '') if heading else '',
                                      'content': blocks})


def normalize_validate_outline(outline, outline_path=None, strict=False, *, issues=None):
    """Return ``(normalized_outline, warnings)`` after production-safe validation.

    Invalid chart data is a hard failure in every mode. Compatibility and presentation
    issues remain warnings by default, but become controlled ``ValueError`` failures in
    strict mode. Unknown chart types retain the legacy warning-and-column downgrade.
    """
    if not isinstance(outline, dict):
        raise ValueError("outline must be a JSON object")
    result = deepcopy(outline)
    result.setdefault("meta", {})
    if not isinstance(result['meta'], dict):
        raise ValueError('outline.meta must be an object')
    if not isinstance(result['meta'].get('auto_upgrade_multi_h1', True), bool):
        raise ValueError('meta.auto_upgrade_multi_h1 必须为 true 或 false。')
    slides = result.get("slides")
    if not isinstance(slides, list):
        raise ValueError("outline.slides must be an array")
    if not slides:
        raise ValueError('outline.slides must contain at least one page')
    base_dir = Path(outline_path).resolve().parent if outline_path else Path.cwd()
    result["_outline_dir"] = str(base_dir)
    warnings, recoverable_errors, hard_errors = [], [], []

    result['_fact_usage'] = facts.bind(result, issues=issues)
    for i, slide in enumerate(result['slides'], 1):
        before = len(hard_errors), len(recoverable_errors)
        try:
            _normalize_page(slide, i, len(slides), base_dir, warnings, recoverable_errors, hard_errors)
        except (ValueError, KeyError, TypeError, AttributeError, IndexError) as exc:
            message = str(exc)
            hard_errors.append(message if message.startswith(f'P{i}') else f'P{i}: {message}')

        if issues is not None and (before[0] != len(hard_errors) or (strict and before[1] != len(recoverable_errors))):
            # Keep page numbers stable while examining other pages. Never render this draft.
            result['slides'][i - 1] = {'purpose':'cover', 'title':'预检占位'}

    for error in recoverable_errors:
        parts = error.split(":", 1)
        slide_no = int(parts[0][1:]) if parts[0].startswith("P") else 0
        # Image contract warnings were already emitted with their specific codes.
        if not error.startswith(f"P{slide_no}: image."):
            _warn(warnings, slide_no, "validation", error)

    if strict:
        hard_errors.extend(recoverable_errors)
    if issues is not None:
        issues.extend(hard_errors)
    elif hard_errors:
        raise ValueError("outline validation failed: " + "; ".join(hard_errors))
    return result, warnings


def _images_on_slide(slide):
    images = []
    image = slide.get("image")
    if isinstance(image, str):
        image = {"src": image}
        slide["image"] = image
    if isinstance(image, dict):
        images.append(image)
    for card in slide.get("cards") or []:
        image = card.get("image") if isinstance(card, dict) else None
        if isinstance(image, str):
            image = {"src": image}
            card["image"] = image
        if isinstance(image, dict):
            images.append(image)
    return images


def _expand_groups(slide):
    groups = slide.pop('groups')
    kind = str(slide.get('purpose', 'D1')).lower()
    if any(k in slide for k in ('cards','sections','content','parts','grid','panels','rows','columns')):
        raise ValueError('groups 与已有正文重复。')
    if kind in ('d1','cards','d2','ruled'):
        slide['cards' if kind in ('d1','cards') else 'sections'] = groups
        return
    if kind != 'matrix' or not isinstance(groups,list) or not groups:
        raise ValueError('groups 可配 D1、D2 或 matrix。')
    if any(set(g) != {'title','points'} or not g['points'] for g in groups):
        raise ValueError('对照表每组仅填写 title 与 points。')
    labels = [point['label'] for point in groups[0]['points']]
    for group in groups:
        if ([p['label'] for p in group['points']] != labels or
                any(set(p) != {'label','text'} for p in group['points'])):
            raise ValueError('对照表的各组须有相同顺序的 label 和 text。')
    rows = [dict(label=g['title'], values=[p['text'] for p in g['points']]) for g in groups]
    panel = dict(kind='matrix', title=slide.pop('table_title','分项对照'), categories=labels,
                 stub=slide.pop('stub','项目'), rows=rows)
    slide.update(purpose='compose', grid=panel)


def _normalize_page(slide, i, total, base_dir, warnings, recoverable_errors, hard_errors):
    if not isinstance(slide, dict):
        hard_errors.append(f"P{i}: slide must be an object")
        return
    if 'groups' in slide:
        _expand_groups(slide)
    nested = slide.get('grid')
    if isinstance(nested, dict) and 'parts' in nested and set(nested) <= {'parts', 'recipe'}:
        if 'parts' in slide or 'recipe' in slide:
            raise ValueError('组合定义重复，请保留一层 parts。')
        slide.update(slide.pop('grid'))
    if 'parts' in slide:
        grid.expand_parts(slide)
    if 'recipe' in slide:
        raise ValueError('recipe 需与 parts 一起提供。')
    if 'grid' in slide:
        slide.setdefault('purpose','compose')
    default_purpose = 'single'
    if 'cards' in slide:
        default_purpose = 'cards_chart' if 'chart' in slide else 'cards'
    elif 'charts' in slide or 'chart' in slide:
        default_purpose = 'chart'
    kind = str(slide.get('purpose') or default_purpose).lower()
    purpose = PAGE_STYLES.get(kind, kind)
    if 'panels' in slide and purpose!='compose':
        raise ValueError(f'P{i}: panels 仅用于 compose 组合页。')
    if 'grid' in slide:
        if purpose != 'compose':
            raise ValueError(f'P{i}: grid 应使用 compose。')
        grid.validate(slide, i, base_dir)
        for panel in grid.leaves(slide['grid']):
            if panel['kind'] == 'chart':
                chart = panel['chart']
                chart_type = str(chart.get('type', 'column')).lower().replace('-', '_')
                chart['type'] = ALIASES.get(chart_type, chart_type)
                if chart['type'] not in STABLE_CHART_TYPES:
                    raise ValueError(f'P{i} 不支持的组合图型 {chart_type}')
                _validate_chart(chart, chart['type'], i, hard_errors)
    elif purpose=='compose':
        composition.validate(slide,i)
    if kind in PAGE_STYLES:
        if kind in ('d3', 'd4') and any(k in slide for k in ('image', 'layout', 'cards', 'chart', 'charts')):
            raise ValueError(f'P{i} {kind.upper()}: 纯文字页不能同时指定图片、图表或其他布局。')
        if kind == 'd3':
            slide['_fixed_single'] = True
        if kind == 'd1' and 'chart' in slide:
            raise ValueError(f'P{i} D1: 上卡下图请指定 cards_chart。')
    if purpose == 'section' and i == total:
        purpose = 'ending'
    slide['purpose'] = purpose
    if 'charts' in slide:
        _normalize_pair(slide, i)
        purpose = slide['purpose']
    if 'comparison' in slide:
        composition.validate_comparison(slide, i)
    if 'cards' in slide and purpose not in ('cards', 'cards_chart'):
        raise ValueError(f'P{i}: cards 需配合 cards 或 cards_chart 页型。')
    if purpose in CONTENT_PURPOSES:
        if slide.get('subtitle') and not isinstance(slide['subtitle'], str):
            raise ValueError(f'P{i}: subtitle 需为文字，请用 section_titles 数组表示两级章节。')
        if slide.get('layout') and not isinstance(slide['layout'], str):
            raise ValueError(f'P{i}: layout 需填写版式代号。')
        if not isinstance(slide.get('banner', ''), str) or not isinstance(slide.get('title', ''), str):
            raise ValueError(f'P{i}: title 与 banner 须为文字。')
        if 'banner' in slide:
            slide['banner'] = clean_banner(slide['banner'])
        _normalize_content(slide)
        if 'content' in slide:
            content = slide['content']
            if not isinstance(content, list) or any(not isinstance(b, dict) or not _nonempty(b.get('text')) for b in content):
                raise ValueError(f'P{i}: content 需要文字块数组，每项需含 text。')
            if purpose == 'chart' and any('label' in b for b in content):
                for block in content:
                    grid.clean_point(block)
                if any(not _nonempty(b.get('label')) or not _nonempty(b.get('text')) for b in content):
                    raise ValueError(f'P{i}: 图表说明每点均需填写 label 与 text。')
        titles = slide.get('section_titles', [])
        if not isinstance(titles, list) or len(titles) > 2 or not all(_nonempty(t) for t in titles):
            hard_errors.append(f'P{i}: section_titles requires at most two strings')
    if purpose == 'toc':
        chapters = slide.get('chapters')
        highlight = slide.get('highlight_idx', 0)
        if not isinstance(chapters, list) or not 2 <= len(chapters) <= 5:
            hard_errors.append(f'P{i}: toc requires 2–5 chapters')
        elif not isinstance(highlight, int) or not 0 <= highlight < len(chapters):
            hard_errors.append(f'P{i}: highlight_idx outside chapters')
    if purpose not in CONTENT_PURPOSES | SPECIAL_PURPOSES:
        recoverable_errors.append(f"P{i}: unknown purpose {purpose!r}")
    if purpose not in ("cover", "toc", "ending") and not _nonempty(slide.get("title")):
        recoverable_errors.append(f"P{i}: {purpose} page requires title")
    # Legacy flow.nodes may be nested; canonicalize to top-level nodes.
    if purpose == "flow" and not slide.get("nodes"):
        nested = slide.get("flow") or {}
        if isinstance(nested, dict) and isinstance(nested.get("nodes"), list):
            slide["nodes"] = nested["nodes"]
            _warn(warnings, i, "flow_nodes_legacy", "flow.nodes normalized to nodes")
    if purpose == 'flow':
        for node in slide.get('nodes') or []:
            if isinstance(node, dict) and 'name' not in node and 'title' in node:
                node['name'] = node['title']
    if purpose == 'dual':
        sections = slide.get('sections')
        if not isinstance(sections, list) or len(sections) != 2:
            raise ValueError(f'P{i} D4: dual page requires exactly two sections')
        for j, section in enumerate(sections, 1):
            if not isinstance(section, dict) or not isinstance(section.get('subtitle', ''), str):
                raise ValueError(f'P{i} D4 第{j}栏: 栏题使用 subtitle。')
            blocks = section.get('content', [])
            if not isinstance(blocks, list) or any(not isinstance(b, dict) or not _nonempty(b.get('text')) for b in blocks):
                raise ValueError(f'P{i} D4 第{j}栏: content 需要含 text 的文字块数组。')
            if kind == 'd4' and (not blocks or set(section) - {'subtitle', 'content'}):
                raise ValueError(f'P{i} D4 第{j}栏: 使用可选 subtitle 和非空 content。')
    if purpose == 'ruled':
        _normalize_ruled(slide, i)
    if (kind == 'd3' and not slide.get('content')) or (purpose == 'single' and slide.get('sections')):
        raise ValueError(f'P{i} D3: 通栏正文请填写非空 content。')
    if purpose == 'dual' and slide.get('content'):
        raise ValueError(f'P{i} D4: 两栏各需提供 content。')
    if purpose in ('cards', 'cards_chart'):
        _normalize_cards(slide, i, hard_errors)
    if purpose == "flow" and not isinstance(slide.get("nodes"), list):
        recoverable_errors.append(f"P{i}: flow page requires nodes (or legacy flow.nodes)")
    if purpose == "flow" and isinstance(slide.get("nodes"), list):
        nodes = slide["nodes"]
        if not 2 <= len(nodes) <= 6:
            hard_errors.append(f"P{i}: compact flow pages require 2–6 stages")
        for j, node in enumerate(nodes, 1):
            if not isinstance(node, dict) or not _nonempty(node.get("name")):
                hard_errors.append(f"P{i} flow stage {j}: name must be non-empty text")
            elif not isinstance(node.get("note", ""), str):
                hard_errors.append(f"P{i} flow stage {j}: note must be text")
    if purpose in {"kpi", "ranking", "quadrant"} and not isinstance(slide.get("items", slide.get("kpis")), list):
        recoverable_errors.append(f"P{i}: {purpose} page requires items array")
    if purpose == "timeline" and not isinstance(slide.get("items", slide.get("milestones")), list):
        recoverable_errors.append(f"P{i}: timeline page requires items or milestones array")
    if purpose == "matrix" and (not isinstance(slide.get("columns"), list) or not isinstance(slide.get("rows"), list)):
        recoverable_errors.append(f"P{i}: matrix page requires columns and rows arrays")
    if purpose == "evidence" and (not slide.get("conclusion") or not isinstance(slide.get("evidence", slide.get("items")), list)):
        recoverable_errors.append(f"P{i}: evidence page requires conclusion and evidence array")

    for image in _images_on_slide(slide):
        _normalize_image_contract(image, i, warnings, recoverable_errors)
        src = image.get("src") if isinstance(image, dict) else None
        if src and not Path(src).is_absolute():
            image["src"] = str((base_dir / src).resolve())

    if isinstance(slide.get('image'), dict):
        default_position = 'contain' if purpose == 'image' else 'right'
        slide['image'].setdefault('position', default_position)
    ch = slide.get("chart")
    if purpose in ("chart", "cards_chart") and not isinstance(ch, dict):
        recoverable_errors.append(f"P{i}: {purpose} page requires chart object")
        return
    if not isinstance(ch, dict):
        return
    raw = str(ch.get("type") or "column").lower().replace("-", "_")
    ctype = ALIASES.get(raw, raw)
    if ctype not in STABLE_CHART_TYPES:
        _warn(warnings, i, "chart_unknown", f"unknown chart type {ctype}; downgraded to column")
        ch["requested_type"], ch["type"] = ctype, "column"
        ctype = "column"
    else:
        ch["type"] = ctype
    _validate_chart(ch, ctype, i, hard_errors)
