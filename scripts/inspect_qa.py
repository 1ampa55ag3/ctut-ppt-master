#!/usr/bin/env python3
"""CTUT PPT package, semantic, geometry, and screenshot QA.

Static OOXML checks always run. A successful static-only inspection is reported as
``NOT_VISUALLY_VERIFIED``; only a run with rendered PNG screenshots can receive a
visual PASS verdict.
"""
import argparse
from concurrent.futures import ThreadPoolExecutor
import json
import os
import tempfile
import posixpath
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path, PurePosixPath
from proofing import PART, proofing_counts
from lxml import etree as LET
from outline_v2 import DENSITY_TARGETS, review_wording
import facts
from layout_guard import chart_axis_error, validate_branded_deck, protect_output
from xml.etree import ElementTree as ET

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}
BRAND_RED = {"E60012", "C00000"}
BRAND_FONTS = {"微软雅黑", "Microsoft YaHei", "+mn-ea", "+mn-lt"}
MAX_CHARS_PER_SLIDE = DENSITY_TARGETS['L3'][1]
MAX_BULLETS_PER_BOX = 10
MIN_CHART_HEIGHT_EMU = 1800000
QA_RULE_VERSION = "3.2.0"


def log(msg):
    print(msg, file=sys.stderr)


def unpack(pptx_path, unpack_dir):
    unpack_dir = Path(unpack_dir)
    if unpack_dir.exists():
        shutil.rmtree(unpack_dir)
    unpack_dir.mkdir(parents=True)
    with zipfile.ZipFile(pptx_path, "r") as zf:
        zf.extractall(unpack_dir)
    return unpack_dir


def repack(unpack_dir, out_path):
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for file in Path(unpack_dir).rglob("*"):
            if file.is_file():
                zf.write(file, file.relative_to(unpack_dir))


def _local(el):
    return el.tag.rsplit("}", 1)[-1]


def _text(el):
    """Text from runs, fields, breaks, and paragraph ends in document order."""
    chunks = []
    for node in el.iter():
        tag = _local(node)
        if tag == "t" and node.text:
            chunks.append(node.text)
        elif tag == "br":
            chunks.append("\n")
        elif tag == "p" and chunks and not chunks[-1].endswith("\n"):
            chunks.append("\n")
    return "".join(chunks).strip()


def _shape_records(root):
    records = []
    shape_paths = (".//p:sp", ".//p:graphicFrame", ".//p:pic", ".//p:cxnSp")
    for path in shape_paths:
        for shape in root.findall(path, NS):
            ph = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
            xfrm = shape.find("p:spPr/a:xfrm", NS)
            if xfrm is None:
                xfrm = shape.find("p:xfrm", NS)
            if xfrm is None:
                xfrm = shape.find(".//a:xfrm", NS)
            box = None
            if xfrm is not None:
                off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
                if off is not None and ext is not None:
                    try:
                        box = tuple(int(off.get(k, 0)) for k in ("x", "y")) + tuple(
                            int(ext.get(k, 0)) for k in ("cx", "cy"))
                    except ValueError:
                        box = None
            descriptor = shape.find('.//p:cNvPr', NS)
            name = descriptor.get('name', '') if descriptor is not None else ''
            records.append({"element": shape, "text": _text(shape), "name": name,
                            "ph_type": ph.get("type") if ph is not None else None,
                            "ph_idx": ph.get("idx") if ph is not None else None,
                            "box": box, "kind": _local(shape),
                            "is_chart": shape.find(".//c:chart", NS) is not None})
    return records


def _semantic_title(records):
    for record in records:
        if record['name'] == 'T 封面标题' and record['ph_type'] == 'body' and record['ph_idx'] == '10':
            return record if record['text'] else None
        if record["ph_type"] in ("title", "ctrTitle") and record["text"]:
            return record
    # Cover/section templates commonly use a free text heading. Select by page
    # semantics (top-most substantial text), never by longest-text fallback.
    candidates = [r for r in records if r["text"] and r["box"] and r["kind"] == "sp"]
    candidates.sort(key=lambda r: (r["box"][1], r["box"][0]))
    return candidates[0] if candidates else None


def collect_colors_runs(root):
    colors, runs = [], []
    for node in root.iter():
        tag = _local(node)
        if tag in ("rPr", "defRPr", "endParaRPr"):
            color = node.find("a:solidFill/a:srgbClr", NS)
            if color is not None and color.get("val"):
                colors.append(color.get("val").upper())
        if tag in ("r", "fld"):
            text = "".join(t.text or "" for t in node.findall("a:t", NS))
            if text:
                runs.append(text)
    return colors, runs


def count_bullets(root):
    return sum(1 for ppr in root.findall(".//a:pPr", NS)
               if ppr.find("a:buChar", NS) is not None or
               ppr.find("a:buAutoNum", NS) is not None)


def check_fonts(root):
    bad = set()
    for run in root.findall('.//a:r', NS):
        if not re.search(r'[㐀-鿿]', run.findtext('a:t', '', NS)):
            continue
        font = run.find('a:rPr/a:ea', NS)
        if font is None:
            font = run.find('a:rPr/a:latin', NS)
        if font is not None:
            face = font.get('typeface', '')
            if face and face not in BRAND_FONTS and not face.startswith('+'):
                bad.add(face)
    return bad


def _slide_size(unpacked_dir):
    path = Path(unpacked_dir) / "ppt" / "presentation.xml"
    if not path.exists():
        return 12192000, 6858000
    root = ET.parse(path).getroot()
    size = root.find("p:sldSz", NS)
    return (int(size.get("cx")), int(size.get("cy"))) if size is not None else (12192000, 6858000)


def _intersection_ratio(a, b):
    ax, ay, aw, ah = a; bx, by, bw, bh = b
    overlap = max(0, min(ax + aw, bx + bw) - max(ax, bx)) * max(0, min(ay + ah, by + bh) - max(ay, by))
    return overlap / max(1, min(aw * ah, bw * bh))


def _classic_cards(records, issues):
    frames = [r for r in records if r['name'].startswith('卡片边框')]
    headers = [r for r in records if r['name'].startswith('卡片标题')]
    bodies = [r for r in records if r['name'].startswith('卡片正文')]
    if not len(frames) == len(headers) == len(bodies):
        issues.append({'level': 'error', 'rule': 'card_structure',
                       'msg': f'边框 {len(frames)}、标题 {len(headers)}、正文 {len(bodies)} 个，数量不一致。'})
    for i, header in enumerate(headers, 1):
        fill = header['element'].find('p:spPr/a:solidFill/a:srgbClr', NS)
        if fill is None or fill.get('val', '').upper() != 'C00000' or not header['text']:
            issues.append({'level': 'error', 'rule': 'card_header', 'msg': f'第{i}卡缺少红条或标题。'})
    count = 0
    for i, body in enumerate(bodies, 1):
        paragraphs = body['element'].findall('p:txBody/a:p', NS)
        if (len(paragraphs) == 1 and len(body['text']) >= 55
                and not re.match(r'^([^：\s]{2,8}：).+', body['text'])
                and paragraphs[0].find('a:pPr/a:buChar', NS) is None):
            issues.append({'level': 'warn', 'rule': 'card_points',
                           'msg': f'第{i}卡为无分点长段。按原意分为概括语和说明，逐字引文保留。'})
        for paragraph in paragraphs:
            match = re.match(r'^([^：\s]{2,8}：).+', _text(paragraph))
            if not match:
                continue
            count += 1
            prefix = ''
            square = paragraph.find('a:pPr/a:buFont[@typeface="Wingdings"]', NS) is not None
            expected_color = '000000' if square else 'C00000'
            for run in paragraph.findall('a:r', NS):
                color = run.find('a:rPr/a:solidFill/a:srgbClr', NS)
                props = run.find('a:rPr', NS)
                if color is None or color.get('val', '').upper() != expected_color or props.get('b') not in ('1', 'true'):
                    break
                prefix += run.findtext('a:t', '', NS)
            if prefix != match.group(1):
                issues.append({'level': 'warn', 'rule': 'card_label', 'msg': f'第{i}卡检查概括语颜色和说明的字重。'})
                break
    return {'card_count': len(frames), 'card_labels': count,
            'card_headers': [r['box'] for r in headers if r['box']],
            'card_frames': [r['box'] for r in frames if r['box']],
            'card_boxes': [r['box'] for r in bodies if r['box']]}


def _slide_evidence(slide_file, issues):
    root = ET.parse(slide_file).getroot()
    tables = []
    for table in root.findall('.//a:tbl', NS):
        rows = [[_text(c) for c in r.findall('a:tc',NS)] for r in table.findall('a:tr',NS)]
        if len(rows) >= 3 and all(rows):
            tables.append(dict(kind='matrix',categories=rows[0][1:],
                               rows=[dict(label=r[0],values=r[1:]) for r in rows[1:]]))
    charts = []
    rels = slide_file.parent / '_rels' / (slide_file.name + '.rels')
    if rels.exists():
        targets = {r.get('Id'): Path(r.get('Target','')).name for r in ET.parse(rels).getroot()
                   if r.get('Type','').endswith('/chart')}
        for shape in _shape_records(root):
            if not shape['is_chart'] or not shape['box']:
                continue
            rid = shape['element'].find('.//c:chart',NS).get('{'+NS['r']+'}id')
            chart = slide_file.parents[1] / 'charts' / targets.get(rid,'')
            if not chart.is_file():
                continue
            try:
                series = ET.parse(chart).findall('.//c:ser', NS)
            except ET.ParseError:
                continue
            count = 0
            for item in series:
                labels = [n.text for n in item.findall('c:cat//c:pt/c:v',NS)]
                values = [n.text for n in item.findall('c:val//c:pt/c:v',NS)]
                count += len(values)
                if labels and len(labels) == len(values):
                    name = item.findtext('c:tx//c:v', '', NS)
                    charts.append(dict(categories=labels,series=[dict(name=name,values=values)]))
            w, h = shape['box'][2:]
            if 0 < count <= 3 and w*h > 0.17 * 12192000 * 6858000:
                issues.append(dict(level='warn',rule='chart_density',
                                   msg=f'{count} 个数据点占全页 {w*h/(12192000*6858000):.0%}，优先合并同口径对照。'))
    return dict(text=_text(root), panels=tables, charts=charts)


def check_slide(unpacked_dir, slide_file):
    root = ET.parse(Path(unpacked_dir) / "ppt" / "slides" / slide_file).getroot()
    records = _shape_records(root)
    title_record = _semantic_title(records)
    title = title_record["text"] if title_record else ""
    body_texts = [r["text"] for r in records if r is not title_record and r["text"]]
    body_text = ''.join(''.join(body_texts).split())
    issues = []
    if not title:
        issues.append({"level": "error", "rule": "title_required", "msg": "页面无语义标题文字"})
    if title_record and title_record['name'].startswith('T 页面标题'):
        banner = next((r['text'] for r in records if r['name'].startswith('横幅总结句')), '')
        body = '\n'.join(r['text'] for r in records if not r['ph_type'] and not r['name'].startswith('横幅总结句'))
        for message in review_wording(title, banner, body):
            issues.append({'level': 'warn', 'rule': 'copy_review', 'msg': message})

    colors, _ = collect_colors_runs(root)
    used_colors = set(colors)
    used_colors.update(c.get("val", "").upper() for c in root.findall(".//a:solidFill/a:srgbClr", NS) if c.get("val"))
    has_graphic = any(r["kind"] in ("pic", "graphicFrame") for r in records)
    if used_colors and not used_colors & BRAND_RED and not has_graphic:
        issues.append({"level": "warn", "rule": "brand_color", "msg": f"未使用电信品牌红, 当前颜色: {sorted(used_colors)}"})
    if len(body_text) > MAX_CHARS_PER_SLIDE:
        issues.append({"level": "warn", "rule": "char_count", "msg": f"正文字数 {len(body_text)} 超过建议 {MAX_CHARS_PER_SLIDE}"})
    bullets = count_bullets(root)
    # Independent columns and cards have separate lists and separate budgets.
    longest_list = max((count_bullets(r['element']) for r in records if r['kind'] == 'sp'), default=0)
    if longest_list > MAX_BULLETS_PER_BOX:
        issues.append({"level": "warn", "rule": "bullet_count", "msg": f"单框要点 {longest_list} 条超过建议 {MAX_BULLETS_PER_BOX}"})
    bad_fonts = check_fonts(root)
    if bad_fonts:
        issues.append({"level": "warn", "rule": "font", "msg": f"非雅黑字体: {sorted(bad_fonts)}"})

    page_w, page_h = _slide_size(unpacked_dir)
    visible = [r for r in records if r["box"] and (r["text"] or r["is_chart"] or r["kind"] == "pic")]
    photos = [r for r in visible if r['name'] == '组合·实景']
    if len(photos) == 1 and photos[0]['box'][2] < page_w * .29 and len(body_text) > 50:
        issues.append(dict(level='warn', rule='small_image', msg='单图宽度不足页宽的 29%，建议将原图与解读左右并排。'))
    for record in visible:
        x, y, w, h = record["box"]
        if x < 0 or y < 0 or x + w > page_w or y + h > page_h:
            issues.append({"level": "error", "rule": "out_of_bounds", "msg": f"{record['kind']} 超出页面边界"})
        if record['kind'] == 'pic' and title_record and title_record['name'].startswith('T 页面标题'):
            crop = record['element'].find('p:blipFill/a:srcRect', NS)
            if crop is not None:
                insets = [crop.get(k, '0') for k in ('l', 'r', 't', 'b')]
                amounts = [float(v[:-1])*1000 if v.endswith('%') else float(v) for v in insets]
                sides = [max(0, v) for v in amounts]
                if record['name'] == '组合·实景' and min(amounts) < -1000:
                    issues.append({'level':'warn', 'rule':'image_padding',
                                   'msg':'图片原始比例不等，较窄侧已留白保全原图。核对可见外沿，优先选择比例相近的照片或将海报与解读并列。'})
                lost = max(sum(sides[:2]), sum(sides[2:])) / 100000
                if lost > 0 and (record['name'] == '组合·实景' or lost >= .1):
                    issues.append({'level': 'warn', 'rule': 'image_crop',
                                   'msg': f'{record["name"]} 单轴裁切 {lost:.1%}，核对文字和主体，海报用完整显示。'})
        if record["is_chart"] and h < MIN_CHART_HEIGHT_EMU:
            issues.append({"level": "error", "rule": "chart_min_height", "msg": f"图表高度 {h}<{MIN_CHART_HEIGHT_EMU} EMU"})
    for i, left in enumerate(visible):
        for right in visible[i + 1:]:
            # Deliberate card/title backgrounds have no text and are excluded.
            # The optional prebuilt icon intentionally sits inside its own red card header.
            if (left.get('name', '').startswith('预制图标') and right.get('name', '').startswith('卡片标题')
                    or right.get('name', '').startswith('预制图标') and left.get('name', '').startswith('卡片标题')):
                continue
            if {left['name'],right['name']} == {'组合·实景','组合·截图标记'}:
                continue
            if _intersection_ratio(left["box"], right["box"]) > 0.35:
                issues.append({"level": "warn", "rule": "overlap", "msg": "两个内容对象发生大面积重叠"})
                break

    summary = {"title": title[:40], "char_count": len(body_text), "bullets": bullets,
               "colors": sorted(used_colors)[:5], "used_brand_red": bool(used_colors & BRAND_RED),
               "shape_count": len(records), "chart_count": sum(r["is_chart"] for r in records)}
    summary.update(_classic_cards(records, issues))
    summary['page_size'] = [page_w, page_h]
    summary['has_body'] = bool(title_record and title_record['name'].startswith('T 页面标题'))
    banner_box = next((r['box'] for r in records if r['name'].startswith('横幅总结句')), None)
    summary['body_top'] = banner_box[1] + banner_box[3] + 216000 if banner_box else 1080000
    summary['columns'] = [r['box'] for r in records if r['name'].startswith(('分栏正文', '正文内容')) and r['box']]
    summary['discussion'] = [list(r['box']) for r in records if r['name'].startswith('图表解读') and r['box']]
    summary['evidence_box'] = next((r['box'] for r in records if r['name'] == '图下对照表'), None)
    summary['source_box'] = next((r['box'] for r in records if r['name'] in ('组合·出处','组合·自由组合出处')), None)
    summary['has_source'] = any(r['name'] in ('组合·出处','组合·自由组合出处') for r in visible)
    summary['table_count'] = sum(r['element'].find('.//a:tbl', NS) is not None for r in records)
    summary['text_columns'] = sum(r['name'].startswith('正文内容') for r in records)
    return issues, summary


def _rels_source_part(rel_path):
    rel = PurePosixPath(rel_path)
    if rel == PurePosixPath("_rels/.rels"):
        return ""
    return str(rel.parent.parent / rel.name[:-5])


def validate_package(unpacked_dir):
    base = Path(unpacked_dir)
    issues, missing_targets, workbook_refs = [], [], []
    for rel_file in base.rglob("*.rels"):
        rel_name = rel_file.relative_to(base).as_posix()
        source = _rels_source_part(rel_name)
        try:
            rel_root = ET.parse(rel_file).getroot()
        except ET.ParseError as exc:
            issues.append({"level": "error", "rule": "relationship_xml", "msg": f"{rel_name}: {exc}"})
            continue
        for rel in rel_root.findall("pr:Relationship", NS):
            if rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target", "")
            resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source), target)).lstrip("/")
            if not (base / resolved).exists():
                missing_targets.append(resolved)
                issues.append({"level": "error", "rule": "relationship_target", "msg": f"缺失关系目标: {resolved}"})
            if "package" in rel.get("Type", "") and source.startswith("ppt/charts/"):
                workbook_refs.append(resolved)
    ct_path = base / "[Content_Types].xml"
    content_types_ok = ct_path.exists()
    if content_types_ok:
        try:
            ct_root = ET.parse(ct_path).getroot()
            defaults = {e.get("Extension") for e in ct_root.findall("ct:Default", NS)}
            overrides = {e.get("PartName", "").lstrip("/") for e in ct_root.findall("ct:Override", NS)}
            for required in ("ppt/presentation.xml",):
                if required not in overrides:
                    content_types_ok = False
                    issues.append({"level": "error", "rule": "content_types", "msg": f"缺少内容类型声明: {required}"})
            for file in base.rglob("*"):
                if file.is_file() and file.name != "[Content_Types].xml" and not file.name.endswith(".rels"):
                    rel = file.relative_to(base).as_posix()
                    if rel not in overrides and file.suffix.lstrip(".") not in defaults:
                        content_types_ok = False
                        issues.append({"level": "error", "rule": "content_types", "msg": f"part 无内容类型: {rel}"})
        except ET.ParseError as exc:
            content_types_ok = False
            issues.append({"level": "error", "rule": "content_types", "msg": str(exc)})
    else:
        issues.append({"level": "error", "rule": "content_types", "msg": "缺少 [Content_Types].xml"})
    charts = list((base / "ppt" / "charts").glob("chart*.xml")) if (base / "ppt" / "charts").exists() else []
    for chart in charts:
        try:
            root = ET.parse(chart)
        except ET.ParseError as exc:
            issues.append({'level': 'error', 'rule': 'chart_xml', 'msg': f'{chart.name}: {exc}'})
            continue
        axis_error = chart_axis_error(root)
        if axis_error:
            issues.append({'level': 'error', 'rule': 'chart_axes', 'msg': f'{chart.name} {axis_error}'})
        if root.find('.//c:radarChart/c:ser/c:smooth', NS) is not None:
            issues.append({'level': 'error', 'rule': 'radar_series',
                           'msg': f'{chart.name} 雷达图含不支持的平滑曲线属性。'})
        if root.find('.//c:doughnutChart//c:dLblPos', NS) is not None:
            issues.append({'level': 'error', 'rule': 'doughnut_label_position',
                           'msg': f'{chart.name} 圆环图含显式标签位置，PowerPoint 可能要求修复。请使用自动定位。'})
    checks = {"zip_openable": True, "presentation_xml": (base / "ppt" / "presentation.xml").exists(),
              "relationships_valid": not missing_targets, "missing_relationship_targets": missing_targets,
              "content_types_valid": content_types_ok, "chart_parts": len(charts),
              "chart_workbook_refs": len(workbook_refs),
              "chart_workbook_refs_valid": all((base / ref).exists() for ref in workbook_refs),
              "image_parts": len(list((base / "ppt" / "media").iterdir())) if (base / "ppt" / "media").exists() else 0}
    return checks, issues


def get_referenced_media(unpacked_dir):
    refs = set()
    for rels in Path(unpacked_dir).rglob("*.rels"):
        for match in re.findall(r'Target="[^"]*media/([^"]+)"', rels.read_text(encoding="utf-8")):
            refs.add(match)
    return refs


def slim_media(unpacked_dir):
    media = Path(unpacked_dir) / "ppt" / "media"
    if not media.exists():
        return []
    refs, removed = get_referenced_media(unpacked_dir), []
    for file in media.iterdir():
        if file.name not in refs:
            file.unlink(); removed.append(file.name)
    return removed


def find_soffice():
    for candidate in ("/Applications/LibreOffice.app/Contents/MacOS/soffice", "/usr/bin/soffice", "/usr/local/bin/soffice"):
        if Path(candidate).exists():
            return candidate
    return shutil.which("soffice") or shutil.which("libreoffice")


def _pdfium_images(pdf, stage, page, dpi):
    """Render on one thread. PDFium does not support concurrent library calls."""
    import pypdfium2 as pdfium
    with pdfium.PdfDocument(pdf) as document:
        count = len(document)
        indices = range(count) if page is None else [page - 1]
        for index in indices:
            if not 0 <= index < count:
                raise ValueError(f'页码 {index + 1} 超出预览范围。')
            sheet = document[index]
            try:
                bitmap = sheet.render(scale=dpi / 72)
                try:
                    image = bitmap.to_pil()
                    filename = f'page-{index + 1:0{len(str(count))}d}.png'
                    image.save(stage / filename, compress_level=1, dpi=(dpi, dpi))
                finally:
                    bitmap.close()
            finally:
                sheet.close()


def _poppler_images(pdf, prefix, page, dpi, page_count):
    """Render disjoint page ranges. The open-ended final range exposes extra pages to QA."""
    def render(bounds):
        first, last = bounds
        pages = ['-f', str(first)]
        if last is not None:
            pages += ['-l', str(last)]
        subprocess.run(['pdftoppm', '-png', '-r', str(dpi), *pages, str(pdf), str(prefix)],
                       capture_output=True, timeout=min(120, 15 + page_count), check=True)

    if page is not None:
        render((page, page))
        return
    workers = min(4, os.cpu_count() or 1, max(1, page_count // 3))
    if workers == 1:
        render((1, None))
        return
    starts = [i * page_count // workers + 1 for i in range(workers)]
    stops = [i - 1 for i in starts[1:]] + [None]
    with ThreadPoolExecutor(max_workers=workers) as pool:
        list(pool.map(render, zip(starts, stops)))


def slides_to_images(pptx_path, out_dir, soffice_path, page=None, dpi=100, page_count=0):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    # Only accept files produced during this run, even on repeated QA of a shorter deck.
    with tempfile.TemporaryDirectory(dir=out_dir) as tmp:
        stage = Path(tmp).resolve()
        pdf = stage / (Path(pptx_path).stem + '.pdf')
        try:
            profile = stage / 'profile'
            user = profile / 'user'
            user.mkdir(parents=True)
            (user / 'registrymodifications.xcu').write_text(
                '<oor:items xmlns:oor="http://openoffice.org/2001/registry"/>', encoding='utf-8')
            subprocess.run([soffice_path, '-env:UserInstallation=' + profile.as_uri(),
                            '--headless', '--norestore', '--nodefault', '--nologo', '--nofirststartwizard',
                            '--convert-to', 'pdf', '--outdir', str(stage), str(pptx_path)],
                           capture_output=True, timeout=min(120, 25 + page_count), check=True)
            if not pdf.is_file():
                raise OSError('LibreOffice 未产出 PDF。')
            try:
                _pdfium_images(pdf, stage, page, dpi)
            except (ImportError, OSError, RuntimeError, ValueError) as exc:
                if not shutil.which('pdftoppm'):
                    raise OSError(f'无法转图，请检查 PDFium 或 Poppler。{exc}') from exc
                for partial in stage.glob('page-*.png'):
                    partial.unlink()
                _poppler_images(pdf, stage / 'page', page, dpi, page_count)
        except (OSError, subprocess.SubprocessError) as exc:
            log(f'截图失败: {exc}')
            return []
        files = sorted(stage.glob('page-*.png'), key=lambda f: int(f.stem.split('-')[-1]))
        pdf.replace(out_dir / pdf.name)
        return [str(path.replace(out_dir / path.name)) for path in files]


def _card_fill(image, summary):
    """Measure the last visible line inside each body, excluding borders and title strips."""
    from PIL import ImageChops
    w, h = summary['page_size']
    sx, sy = image.width / w, image.height / h
    fills = []
    for x, y, width, height in summary['card_boxes']:
        bounds = (round(x * sx) + 4, round(y * sy) + 4,
                  round((x + width) * sx) - 4, round((y + height) * sy) - 4)
        if bounds[2] <= bounds[0] or bounds[3] <= bounds[1]:
            fills.append(0.0)
            continue
        body = image.crop(bounds).convert('L')
        ink = ImageChops.invert(body).point(lambda v: 255 if v > 95 else 0)
        bbox = ink.getbbox()
        fills.append(round(bbox[3] / body.height, 3) if bbox else 0.0)
    return fills


def _check_rendered_bounds(pdf, slides):
    """Match visible PDF glyphs to their physical card, including bottom result bands."""
    if not shutil.which('pdftotext'):
        return [{'level': 'info', 'rule': 'bounds_unverified', 'msg': '缺少 pdftotext，需人工核对每张卡的末行。'}]
    try:
        rendered = subprocess.run(['pdftotext', '-bbox', str(pdf), '-'], check=True,
                                  capture_output=True, timeout=min(60, 10 + len(slides) // 2))
        pages = ET.fromstring(rendered.stdout).findall('.//{*}page')
    except (OSError, subprocess.SubprocessError, ET.ParseError) as exc:
        return [{'level': 'warn', 'rule': 'bounds_unverified', 'msg': f'PDF 文字边界读取失败，{exc}'}]
    issues = []
    if len(pages) != len(slides):
        return [{'level': 'error', 'rule': 'bounds_unverified', 'msg': 'PDF 与幻灯片页数不一致。'}]
    for index, (page, slide) in enumerate(zip(pages, slides), 1):
        summary = slide['summary']
        w, h = summary['page_size']
        sx, sy = float(page.get('width')) / w, float(page.get('height')) / h
        words = [(float(t.get('xMin')), float(t.get('xMax')), float(t.get('yMin')),
                  float(t.get('yMax')), t.text) for t in page.findall('.//{*}word') if t.text]
        if summary['card_frames'] and not words:
            issues.append({'level': 'warn', 'rule': 'bounds_unverified', 'msg': f'P{index} 缺少可读取的 PDF 文字层。'})
        for i, (x, y, width, height) in enumerate(summary['card_frames'], 1):
            bottom = (y + height) * sy
            outside = [word for left, right, top, end, word in words
                       if x * sx < (left + right) / 2 < (x + width) * sx
                       and y * sy < top < bottom + 3 and end > bottom + 2]
            if outside:
                issues.append({'level': 'error', 'rule': 'card_overflow',
                               'msg': f'P{index} 第{i}卡末行越过底边，检查“{"".join(outside)[:18]}”。'})
            if i > len(summary['card_boxes']) or i > len(summary['card_headers']):
                continue
            header = summary['card_headers'][i - 1]
            text_y = (header[1] + header[3]) * sy
            rows = {}
            for left, right, top, end, word in words:
                if not (x * sx < (left + right) / 2 < (x + width) * sx and text_y <= top < bottom):
                    continue
                baseline = round(end / 3)
                rows.setdefault(baseline, []).append((left, word))
            for row in rows.values():
                text = ''.join(word for _, word in sorted(row)).strip()
                if re.fullmatch(r'[㐀-鿿]?[。，；、：！？]', text):
                    issues.append({'level': 'warn', 'rule': 'card_orphan',
                                   'msg': f'P{index} 第{i}卡有孤字行“{text}”，请精简或重排这句话。'})
    return issues


def _ink_profile(image, top, bottom, left, right):
    # Ignore panel borders, isolated pixels and thin horizontal rules.
    roi = image.crop((left, top, right, bottom))
    data = roi.tobytes()
    width = roi.width
    ink = [sum(v < 216 for v in data[i:i + width]) for i in range(0, len(data), width)]
    active = [max(5, width // 80) <= n <= width * .97 for n in ink]
    rows = [y for y, dark in enumerate(active) if dark and
            ((y and active[y - 1]) or (y + 1 < len(active) and active[y + 1]))]
    size = max(1, bottom - top)
    last = rows[-1] + 1 if rows else 0
    gap = max((b - a - 1 for a, b in zip([-1] + rows, rows + [size])), default=0)
    return {'bottom_gap': round((size - last) / size, 4), 'largest_gap': round(gap / size, 4),
            'active_rows': round(len(rows) / size, 4)}


def _body_usage(image, summary, page, issues):
    from PIL import Image
    width, height = summary['page_size']
    gray = image.convert('L').resize((640, 360), getattr(Image, 'Resampling', Image).BILINEAR)
    top = round(summary.get('body_top', 1080000) * 360 / height)
    bottom = round((height - 360000) * 360 / height)
    source = summary.get('source_box')
    if source:
        bottom = min(bottom, round(source[1] * 360 / height))
    usage = _ink_profile(gray, top, bottom, 23, 617)
    if usage['largest_gap'] >= .24 and usage['largest_gap'] > usage['bottom_gap']:
        issues.append({'level': 'warn', 'rule': 'body_gap',
                       'msg': f"P{page} 正文连续空带占可用高度 {usage['largest_gap']:.0%}。"})
    regions = {'正文': usage}
    columns = summary.get('columns', [])
    if len(columns) > 1:
        for number, (x, y, w, h) in enumerate(columns, 1):
            regions[f'第{number}栏'] = _ink_profile(
                gray, round(y * 360 / height), round((y+h) * 360 / height),
                round(x * 640 / width), round((x+w) * 640 / width))
    if summary.get('discussion'):
        table = summary.get('evidence_box')
        main_end = round(table[1] * 360 / height) if table else bottom
        regions['左图'] = _ink_profile(gray, top, main_end, 23, 318)
        regions['右栏'] = _ink_profile(gray, top, main_end, 322, 617)
        right = regions['右栏']
        if right['active_rows'] < .28 or right['largest_gap'] >= .22:
            issues.append({'level': 'warn', 'rule': 'discussion_density',
                           'msg': f"P{page} 右栏有效文字行带覆盖 {right['active_rows']:.0%}，最大空带 {right['largest_gap']:.0%}，请核对论据与段距。"})
    sparse = [f"{name} {values['bottom_gap']:.0%}" for name, values in regions.items()
              if values['bottom_gap'] >= .15]
    if sparse:
        issues.append({'level': 'warn', 'rule': 'bottom_gap',
                       'gap': max(v['bottom_gap'] for v in regions.values()),
                       'msg': f"P{page} 底部未用高度占比为{'、'.join(sparse)}。请补入同口径证据或合页。"})
    return regions


def visual_qa(images, expected_slides=None, slides=None):
    issues, metrics = [], []
    pngs = [path for path in images if str(path).lower().endswith(".png")]
    if not pngs:
        return [{"level": "info", "rule": "visual_not_verified", "msg": "无 PNG 截图，未完成视觉验证"}], metrics
    if expected_slides is not None and len(pngs) != expected_slides:
        issues.append({"level": "error", "rule": "visual_page_count", "msg": f"截图 {len(pngs)} 张，PPT {expected_slides} 页"})
    try:
        from PIL import Image
        for index, image_path in enumerate(pngs, 1):
            image = Image.open(image_path).convert("RGB")
            sample = image.resize((160, 90))
            pixels = sample.get_flattened_data() if hasattr(sample, 'get_flattened_data') else list(sample.getdata())
            blank = sum(1 for r, g, b in pixels if r > 247 and g > 247 and b > 247) / len(pixels)
            metrics.append({"slide": index, "blank_rate": round(blank, 4)})
            if slides and index <= len(slides):
                fills = _card_fill(image, slides[index - 1]['summary'])
                metrics[-1]['card_fill'] = fills
                if slides[index-1]['summary'].get('has_body'):
                    regions = _body_usage(image, slides[index - 1]['summary'], index, issues)
                    metrics[-1]['regions'] = regions
                    metrics[-1]['body_gap'] = regions['正文']['largest_gap']
                for i, fill in enumerate(fills, 1):
                    if fill < .68 or fill > .99:
                        reason = '下方留白偏多' if fill < .68 else '末行贴边或被截断'
                        issues.append({'level': 'warn', 'rule': 'card_fill', 'fill': fill,
                                       'msg': f'P{index} 第{i}卡正文末行到达 {fill:.0%}，{reason}。'})
            if blank > 0.985:
                issues.append({"level": "error", "rule": "blank_rate", "msg": f"P{index} 空白率 {blank:.1%}，疑似空白页"})
            elif blank > 0.92 and index != 1 and (not slides or index > len(slides) or slides[index-1]["summary"].get("has_body", True)):
                issues.append({"level": "warn", "rule": "blank_rate", "msg": f"P{index} 空白率 {blank:.1%}，建议复核"})
    except Exception as exc:
        issues.append({"level": "error", "rule": "visual_analysis", "msg": f"截图像素分析失败: {exc}"})
    if not any(i["level"] == "error" for i in issues):
        issues.append({"level": "info", "rule": "visual_verified", "msg": f"已分析 {len(pngs)} 张截图"})
    return issues, metrics


def group_actions(issues):
    """Keep individual measurements, but request only one editing pass per page."""
    pages = {}
    for issue in issues:
        if issue['level'] == 'info' and issue['rule'] != 'bounds_unverified':
            continue
        page = issue.get('page')
        if not page:
            number = re.match(r'P(\d+)\b', issue['msg'])
            page = int(number[1]) if number else 0
        rule = issue['rule']
        priority = 2
        if issue['level'] == 'error':
            priority = 0
        elif any(token in issue['msg'] for token in ('极值复核：','名单复算：','倍数复核：','审批结果：','可比性：','进度：按同一项目')):
            priority = 1
        elif (rule in {'image_crop', 'overlap', 'card_points', 'body_gap', 'discussion_density', 'card_usage', 'density'}
              or issue.get('gap', 0) >= .24 or issue.get('fill', 1) < .55 or issue.get('fill', 0) > .99):
            priority = 1
        item = pages.setdefault(page, {'page': page, 'priority': 2, 'rules': [], 'messages': []})
        item['priority'] = min(priority, item['priority'])
        if rule not in item['rules']:
            item['rules'].append(rule)
        message = re.sub(r'^P\d+\s+', '', issue['msg'])
        if message not in item['messages']:
            item['messages'].append(message)
    return sorted(pages.values(), key=lambda row: (row['priority'], row['page']))


def inspect(pptx_path, report_path=None, fix=False, slide_img_dir=None, template=None):
    pptx_path = Path(pptx_path)
    if fix:
        protect_output(pptx_path)
    if slide_img_dir:
        protect_output(Path(slide_img_dir) / pptx_path.with_suffix('.pdf').name, pptx_path)
    if report_path:
        protect_output(Path(report_path), pptx_path)
    unpack_dir = Path(tempfile.mkdtemp(prefix='ctut_qa_'))
    unpack(pptx_path, unpack_dir)
    try:
        pres = unpack_dir / 'ppt' / 'presentation.xml'
        rels = pres.parent / '_rels' / 'presentation.xml.rels'
        targets = {r.get('Id'): Path(r.get('Target')).name for r in ET.parse(rels).getroot()
                   if r.get('Type', '').endswith('/slide')}
        ids = ET.parse(pres).findall('p:sldIdLst/p:sldId', NS)
        slide_files = [pres.parent / 'slides' / targets[s.get('{' + NS['r'] + '}id')] for s in ids
                       if s.get('{' + NS['r'] + '}id') in targets]
        all_issues, slides_report = [], []
        package_checks, package_issues = validate_package(unpack_dir)
        total = missing = 0
        for part in (unpack_dir / 'ppt').rglob('*.xml'):
            if PART.fullmatch(part.relative_to(unpack_dir).as_posix()):
                count, gaps = proofing_counts(LET.parse(part).getroot())
                total += count
                missing += gaps
        package_checks['proofing'] = {'properties': total, 'missing': missing}
        if missing:
            package_issues.append({'level': 'warn', 'rule': 'proofing',
                                   'msg': f'{missing} 处文本或编辑继承位置缺少免校对设置。'})
        all_issues.extend({"slide": "package", **issue} for issue in package_issues)
        if not any(item['level'] == 'error' for item in package_issues):
            try:
                violations = validate_branded_deck(pptx_path, template)
            except (ValueError, KeyError, OSError, AttributeError, TypeError) as exc:
                violations = [f'无法校验模板和文字位置，请检查源文件或版式关联。{exc}']
            for message in violations:
                all_issues.append({'slide': 'package', 'level': 'error', 'rule': 'template_lock', 'msg': message})
        if not slide_files or len(set(slide_files)) != len(ids):
            all_issues.append({'slide': 'package', 'level': 'error', 'rule': 'slide_order', 'msg': '幻灯片顺序表缺页。'})
        evidence = []
        for slide_file in slide_files:
            if not slide_file.is_file():
                continue
            issues, summary = check_slide(unpack_dir, slide_file.name)
            evidence.append(_slide_evidence(slide_file, issues))
            all_issues.extend({"slide": slide_file.name, "page": len(slides_report) + 1, **issue} for issue in issues)
            slides_report.append({"slide": slide_file.name, "summary": summary, "issues": issues})
        for i, messages in enumerate(facts.rank_review(evidence)):
            for msg in messages:
                warning = dict(level='warn', rule='rank', msg=msg)
                slides_report[i]['issues'].append(warning)
                all_issues.append(dict(slide=slides_report[i]['slide'],page=i+1,**warning))
        if (sum(bool(s['summary']['text_columns']) for s in slides_report) >= 3
                and not any(s['summary']['card_count'] for s in slides_report)):
            all_issues.append({'slide': 'package', 'level': 'warn', 'rule': 'card_usage',
                               'msg': '全篇多页纯文字，未见经典卡片，请检查并列或递进分组。'})
        slimmed = slim_media(unpack_dir) if fix else []
        if fix and slimmed:
            repack(unpack_dir, pptx_path)

        images, visual_metrics = [], []
        visually_verified = False
        soffice = find_soffice()
        if slide_img_dir and soffice:
            images = slides_to_images(pptx_path, slide_img_dir, soffice, page_count=len(slide_files))
            visual_issues, visual_metrics = visual_qa(images, len(slide_files), slides_report)
            if images and any(s['summary']['card_count'] for s in slides_report):
                pdf = Path(slide_img_dir) / pptx_path.with_suffix('.pdf').name
                visual_issues.extend(_check_rendered_bounds(pdf, slides_report))
            visually_verified = bool(images) and not any(i["level"] == "error" for i in visual_issues)
        else:
            visual_issues = [{"level": "info", "rule": "visual_not_verified",
                              "msg": "未提供截图模式或 soffice 不可用，未完成视觉验证"}]
        all_issues.extend({"slide": "visual", **issue} for issue in visual_issues)
        errors = sum(i["level"] == "error" for i in all_issues)
        warnings = sum(i["level"] == "warn" for i in all_issues)
        infos = sum(i["level"] == "info" for i in all_issues)
        if errors:
            verdict = "FAIL"
        elif not visually_verified:
            verdict = "NOT_VISUALLY_VERIFIED"
        else:
            verdict = "PASS_WITH_WARNINGS" if warnings else "PASS"
        report = {"qa_rule_version": QA_RULE_VERSION, "source": str(pptx_path),
                  "slide_count": len(slide_files), "stats": {"errors": errors, "warnings": warnings, "infos": infos},
                  "package_checks": package_checks, "slimmed_media": slimmed, "images": images,
                  "visual_verification": {"performed": bool(images), "passed": visually_verified, "metrics": visual_metrics},
                  "slides": slides_report, "all_issues": all_issues, "verdict": verdict}
        report['actions'] = group_actions(all_issues)
        if report_path:
            Path(report_path).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        log(f"质检结果: {verdict} | {len(slide_files)}页 | 错误 {errors} / 警告 {warnings} / 提示 {infos}")
        return report
    finally:
        shutil.rmtree(unpack_dir, ignore_errors=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="CTUT-PPT-Master 质检引擎")
    parser.add_argument("pptx")
    parser.add_argument("--report", default=None)
    parser.add_argument("--fix", action="store_true")
    parser.add_argument("--slide-img-dir", default=None)
    parser.add_argument('--template', choices=['A','B'], help='以指定母版严格校验，含 T/Z/S/D 区域')
    args = parser.parse_args()
    result = inspect(args.pptx, args.report, args.fix, args.slide_img_dir, args.template)
    raise SystemExit(1 if result["verdict"] == "FAIL" else 0)
