"""Resolve optional, sourced numeric facts once, before validating slide fields."""
from decimal import Decimal, ROUND_HALF_UP
import math
import re

ID = r'[A-Za-z][A-Za-z0-9_-]*'
REFERENCE = re.compile(r'\{\{(' + ID + r')(\.value)?\}\}')
KEY = ('subject', 'metric', 'period', 'status')


def _catalog(rows):
    if not isinstance(rows, list):
        raise ValueError('facts 应为数组。')
    facts, seen = {}, {}
    errors = []
    for number, row in enumerate(rows, 1):
        where = f'facts[{number}]'
        if not isinstance(row, dict) or not all(isinstance(row.get(k), str) and row[k].strip()
                                                for k in (*KEY, 'source', 'unit', 'id')):
            errors.append(f'{where} 须填写 id、subject、metric、period、status、source 和 unit。')
            continue
        name = row['id']
        if not re.fullmatch(ID, name) or name in facts:
            errors.append(f'{where} id 须以英文字母开头且唯一，可含数字和短横线、下划线。')
            continue
        value = row.get('value')
        if type(value) not in (int, float) or not math.isfinite(value):
            errors.append(f'{where} value 需要有限数值。')
            continue
        if any(not isinstance(row.get(k, ''), str) for k in ('qualifier', 'suffix', 'basis')):
            errors.append(f'{where} 数值前后的限定词须为文字。')
            continue
        key = tuple(row[k].strip() for k in KEY) + (row.get('basis','').strip(),)
        signature = (value, row['unit'], row.get('qualifier',''), row.get('suffix',''))
        if key in seen and seen[key][0] != signature:
            errors.append(f'{where} 与 {seen[key][1]} 同主体、指标、期间和状态，数值、单位或限定词冲突。')
        seen[key] = signature, name
        facts[name] = row
    if errors:
        raise ValueError('\n'.join(errors))
    return facts


def _derive(row, facts):
    if not isinstance(row, dict) or not isinstance(row.get('id'),str) or not re.fullmatch(ID,row['id']):
        raise ValueError('calculations 每项须有合法 id。')
    name = row['id']
    op = row.get('op')
    args = row.get('args')
    digits = row.get('decimals', 1)
    if name in facts or not isinstance(args, list) or len(args) < 2:
        raise ValueError(f'{name} 名称重复或缺少计算参数。')
    if type(digits) is not int or not 0 <= digits <= 6:
        raise ValueError(f'{name} decimals 须为 0–6。')
    if op in ('intersection', 'union'):
        if not all(isinstance(a, list) and all(isinstance(x, str) and x.strip() for x in a) for a in args):
            raise ValueError(f'{name} 须提供至少两份文字名单。')
        sets = [{x.strip() for x in a} for a in args]
        shared = set.intersection(*sets) if op == 'intersection' else set.union(*sets)
        unit = row.get('unit', '个')
        if not isinstance(unit, str) or not unit.strip():
            raise ValueError(f'{name} 请填写名单计量单位。')
        return dict(value=len(shared), unit=unit, source=row.get('source') or '大纲名单',
                    status='计算', members=sorted(shared))
    if op not in ('growth','ratio','share','diff','sum') or (op != 'sum' and len(args) != 2):
        raise ValueError(f'{name} 检查运算类型与参数个数。')
    if not all(isinstance(arg, str) and arg in facts for arg in args):
        raise ValueError(f'{name} 请引用已登记的事实 id。')
    rows = [facts[arg] for arg in args]
    if len({r.get('basis','') for r in rows}) != 1:
        raise ValueError(f'{name} 统计口径不同。')
    if len({r['unit'] for r in rows}) != 1:
        raise ValueError(f'{name} 原数单位不同。')
    if any(r.get('qualifier') or r.get('suffix') for r in rows):
        raise ValueError(f'{name} 含限定词，无法计算精确结果。')
    if len({r['status'] for r in rows}) > 1 and op in ('growth','sum'):
        raise ValueError(f'{name} 原数状态不同。')
    if op == 'growth' and any(rows[0].get(k) != rows[1].get(k) for k in ('subject','metric','basis')):
        raise ValueError(f'{name} 增速需同一主体、指标与统计口径。')
    values = [Decimal(str(r['value'])) for r in rows]
    a, b = values[:2]
    unit = rows[0]['unit']
    if op == 'sum':
        value = sum(values)
    elif op == 'diff':
        value = a - b
        if unit == '%':
            unit = '个百分点'
    else:
        if b <= 0:
            raise ValueError(f'{name} 分母须大于零。')
        value = a / b
        if op == 'growth':
            value -= 1
        if op != 'ratio':
            value *= 100
        unit = '倍' if op == 'ratio' else '%'
    if not value.is_finite() or abs(value) >= Decimal('1e20'):
        raise ValueError(f'{name} 结果过大，请先换算单位。')
    value = value.quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP)
    return dict(value=int(value) if value == int(value) else float(value), unit=unit,
                status='计算（' + '、'.join(dict.fromkeys(r['status'] for r in rows)) + '）',
                source='、'.join(dict.fromkeys(r['source'] for r in rows)))


def bind(outline, *, issues=None):
    """Only edit the private copy made by normalize_validate_outline."""
    facts = _catalog(outline.get('facts', []))
    calculations = outline.get('calculations', [])
    if not isinstance(calculations, list):
        raise ValueError('calculations 须为数组。')
    for row in calculations:
        if isinstance(row,dict) and 'source' in row and not isinstance(row['source'],str):
            raise ValueError('计算来源须为文字。')
        calculated = _derive(row, facts)
        facts[row['id']] = calculated
    errors = []
    usage = {name: [] for name in facts}

    def resolve(obj, page, field=''):
        if isinstance(obj, list):
            return [resolve(v, page, field) for v in obj]
        if isinstance(obj, dict):
            return {k: resolve(v, page, k) for k, v in obj.items()}
        if not isinstance(obj, str) or '{{' not in obj:
            return obj

        def substitute(match):
            name, numeric = match.groups()
            if name not in facts:
                errors.append(f'P{page} {field} 未登记事实 {name}。')
                return ''
            row = facts[name]
            if page not in usage[name]:
                usage[name].append(page)
            prefix = row.get('qualifier', '')
            suffix = row.get('suffix', '')
            if numeric:
                if field not in ('values', 'value', 'actual', 'target', 'x_values', 'sizes', 'matrix') or obj != match[0]:
                    errors.append(f'P{page} 请在数值字段单独使用 {match[0]}，正文用含单位的引用。')
                if prefix or suffix:
                    errors.append(f'P{page} {name} 有限定词，禁止转成精确数据点。')
                return row['value']
            lead = obj[:match.start()].rstrip()
            clause = re.split(r'[，。！？；\n]', lead)[-1]
            claims_actual = re.search(r'已(?:经)?(?:完成|达到|建成|开通|实现|落地|交付|签约|投产|上线).{0,14}$|已$', clause)
            planned = re.search('计划|目标|预测|建议|预计|拟', row['status'])
            if planned and claims_actual and not re.search('计划|目标|预计|预期|预测|建议|拟', claims_actual[0]):
                errors.append(f'P{page} {name} 为{row["status"]}，请核对完成状态。')
            if obj[match.end():].startswith(row['unit']):
                return f"{prefix}{row['value']}{suffix}"
            return f"{prefix}{row['value']}{suffix}{row['unit']}"

        match = REFERENCE.fullmatch(obj)
        if match:
            return substitute(match)
        text = REFERENCE.sub(lambda m: str(substitute(m)), obj)
        if '{{' in text:
            errors.append(f'P{page} {field} 事实引用格式错误。')
        return text

    outline['slides'] = [resolve(slide, i) for i, slide in enumerate(outline['slides'], 1)]
    if issues is not None:
        issues.extend(dict.fromkeys(errors))
    elif errors:
        raise ValueError('\n'.join(dict.fromkeys(errors)))
    return [{'id': name, 'source': facts[name]['source'], 'status': facts[name]['status'],
             'outline_pages': pages, 'value':facts[name]['value'], 'unit':facts[name]['unit'],
             'members': facts[name].get('members')} for name, pages in usage.items() if pages]


def _series(node):
    """Read comparable columns only, retaining the declared label of each row."""
    if isinstance(node, list):
        for item in node:
            yield from _series(item)
    if not isinstance(node, dict):
        return
    if node.get('kind') == 'matrix' or node.get('purpose') == 'matrix':
        rows = node.get('rows', [])
        for j, heading in enumerate(node.get('categories') or node.get('columns') or []):
            if all(isinstance(r,dict) and len(r.get('values',[])) > j for r in rows):
                yield heading, [(r.get('label'), r['values'][j]) for r in rows]
    for series in node.get('series') or []:
        if isinstance(series,dict) and len(series.get('values',[])) == len(node.get('categories',[])):
            yield series.get('name'), list(zip(node.get('categories',[]),series.get('values',[])))
    for field in ('panels','grid','cols','rows','chart','cards','charts'):
        if field in node:
            yield from _series(node[field])


def rank_review(pages):
    """Flag contradictions, never change a claim or assume two periods are comparable."""
    columns = {}
    for page in pages:
        for heading, pairs in _series(page):
            metric = re.sub(r'[（(]?[％%][）)]?$', '', str(heading or '')).strip()
            if len(metric) < 2 or len(pairs) < 2:
                continue
            parsed = {}
            for label, raw in pairs:
                if not isinstance(label,str) or not label.strip() or label.strip() in ('合计','总计','平均','全网'):
                    continue
                number = re.fullmatch(r'([+-]?[\d,]+(?:\.\d+)?)([%％]?)',str(raw).strip())
                if number and re.fullmatch(r'[+-]?\d+(?:\.\d+)?', number[1].replace(',','')):
                    parsed[label.strip()] = Decimal(number[1].replace(',',''))
            if len(parsed) >= 2:
                columns.setdefault(metric, []).append(parsed)

    def claims(node):
        if isinstance(node, list):
            for child in node:
                yield from claims(child)
        elif isinstance(node,dict):
            for k, child in node.items():
                if k in ('title','banner','text','note','conclusion') and isinstance(child,str):
                    yield child
                elif isinstance(child,(list,dict)):
                    yield from claims(child)

    output = []
    for page in pages:
        notes = []
        text = '\n'.join(claims(page))
        for metric, tables in columns.items():
            if metric not in text:
                continue
            values = {}
            for table in tables:
                if values.keys() & table.keys():
                    values.clear()
                    break
                values.update(table)
            if not values:
                continue
            for label, value in values.items():
                if label not in text:
                    continue
                pattern = re.escape(label) + r'(?:的)?' + re.escape(metric) + r'率?(?:为|约|达)?[\d.,％%]*(?:为|居)?(?:全[国网部]|各区)?(最低|最高|垫底)'
                for match in re.finditer(pattern, text):
                    extreme = (max if match[1]=='最高' else min)(values.values())
                    if value == extreme:
                        continue
                    winners = '、'.join(k for k,v in values.items() if v == extreme)
                    notes.append(f'极值复核：{metric}列中{winners}为{extreme}，{label}为{value}，请核对“{match[0]}”的范围与期间。')
        output.append(list(dict.fromkeys(notes)))
    return output
