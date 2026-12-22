#!/usr/bin/env python3
"""Clone branded sample slides, then draw editable content from a validated outline."""

VERSION = "3.2.0"
import os
import facts
import composition
import grid
from proofing import protect_editing
import argparse
from dataclasses import dataclass, replace
import json
import math
import re
import shutil
import sys
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory, mkdtemp
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

from outline_v2 import (CONTENT_PURPOSES, DENSITY_TARGETS, SPECIAL_PURPOSES,
                        normalize_validate_outline, review_wording)
from image_v2 import post_process_images, side_image_height
from template_names import BUILTINS, TEMPLATES, is_short_name, resolve_template, template_key
from theme_tokens import CHART_COLORS, CTUT_COLORS, HEAT_COLORS, TELECOM_RED
from layout_guard import (PAGE_W, PAGE_H, TOC_SLOTS, toc_rows, body_top, ruled_geometry, validate_branded_deck,
                          chart_axis_error, guide_margin,
                          check_inputs, check_assets, protect_output)

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
NS_A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
NS_P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
NS_R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

# 注册命名空间前缀, 使 ElementTree 写出时用 p:/a:/r: 而非 ns0:/ns1:
# (未注册会导致 PowerPoint 无法识别 slide XML)
for _pf, _uri in [
    ("p", NS["p"]), ("a", NS["a"]), ("r", NS["r"]),
    ("a16", "http://schemas.microsoft.com/office/drawing/2014/main"),
    ("p14", "http://schemas.microsoft.com/office/powerpoint/2010/main"),
    ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
]:
    ET.register_namespace(_pf, _uri)

# lvl → 段落样式来源标记. heading=居中大标题, h1/h2/h3=三级要点, body=正文
SUPPORTED_LVLS = ("heading", "h1", "h2", "h3", "body")

# ───────────────────────── 模板配置(多模板支持) ─────────────────────────
def _infer_template_id_from_map(template_map):
    """从 template_map 推断 template_id(兼容无 template_id 字段的旧 map)."""
    tid = template_map.get("template_id")
    if tid:
        return tid
    src = (template_map.get("source") or "").upper()
    key = template_key(src)
    if key:
        return key
    if "WRKJ" in src:
        return "WRKJ-N"
    if "CTUT" in src:
        return "CTUT"
    return "CTUT"


# Exported single source of truth for outline density and capacity rules.
# Keep CLI help, validation messages, and focused tests aligned with this mapping.
DENSITY_RULE_VERSION = "2.7"
DENSITY_RULES = {
    "compose": {"min_cells": 6, "min_narrative_chars": 60, "min_l3_cells": 6, "min_solo_points": 8},
    "single": {"min_core_chars": 100},
    "ruled": {"min_total_chars": 180, "min_section_chars": 55},
    "dual": {"min_total_chars": 130, "min_section_chars": 60, "min_sections": 2},
    "cards": {
        "layouts": {
            "dense": {"min_avg_chars": 50, "min_each_chars": 35},
            "2x2": {"min_avg_chars": 65, "min_each_chars": 50},
            "2": {"min_avg_chars": 120, "min_each_chars": 90},
            "default": {"min_avg_chars": 60, "min_each_chars": 55},
        },
        "capacities": {"1x2": 2, "1x3": 3, "1x4": 4, "1x5": 5, "1x6": 6, "2x2": 4,
                       "2x2-image": 4, "2x3": 6, "2x4": 8,
                       "1big2": 3, "1big3": 4},
        "default_max": 4,
    },
    "chart": {"min_explanation_chars": 80, "min_data_points": 3},
    "cards_chart": {"min_card_avg_chars": 8, "min_card_each_chars": 6,
                    "min_data_points": 3, "min_chart_height_emu": 1800000},
    "flow": {"min_explanation_chars": 160},
    "kpi": {"min_items": 2, "max_items": 6},
    "matrix": {"min_rows": 2, "max_rows": 6, "min_columns": 2, "max_columns": 5},
    "quadrant": {"min_items": 1, "max_items": 12},
    "ranking": {"min_items": 3, "max_items": 10},
    "timeline": {"min_items": 3, "max_items": 7},
    "evidence": {"min_evidence": 2, "max_evidence": 5},
}


# CTUT 多级符号默认样式快照(从 CTUT style-sample 页 slide6 提取).
# 供无 style-sample 页的模板(如 WRKJ-N)复用 — 电信红 C00000 / Wingdings p / 模板短横杠 / 1.5倍行距.
DEFAULT_STYLE_POOL = {
    "heading": {
        "pPr_xml": '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>',
        "rPr_xml": '<a:rPr kumimoji="1" lang="zh-CN" altLang="en-US" b="1" dirty="0"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:cs typeface="+mn-ea"/><a:sym typeface="+mn-lt"/></a:rPr>',
        "source": "default/heading"},
    "body": {
        "pPr_xml": '<a:pPr algn="just"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr>',
        "rPr_xml": '<a:rPr kumimoji="1" lang="zh-CN" altLang="en-US" sz="1400" dirty="0"><a:cs typeface="+mn-ea"/><a:sym typeface="+mn-lt"/></a:rPr>',
        "source": "default/body"},
    "h1": {
        "pPr_xml": '<a:pPr marL="285750" indent="-285750" algn="just"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="p"/></a:pPr>',
        "rPr_xml": '<a:rPr kumimoji="1" lang="zh-CN" altLang="en-US" sz="1400" b="1" dirty="0"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:cs typeface="+mn-ea"/><a:sym typeface="+mn-lt"/></a:rPr>',
        "source": "default/h1"},
    "h2": {
        "pPr_xml": '<a:pPr marL="285750" indent="-285750" algn="just"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="p"/></a:pPr>',
        "rPr_xml": '<a:rPr kumimoji="1" lang="zh-CN" altLang="en-US" sz="1400" dirty="0"><a:cs typeface="+mn-ea"/><a:sym typeface="+mn-lt"/></a:rPr>',
        "source": "default/h2"},
    "h3": {
        "pPr_xml": '<a:pPr marL="285750" indent="-285750" algn="just"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:buFont typeface="系统字体常规体"/><a:buChar char="—"/></a:pPr>',
        "rPr_xml": '<a:rPr kumimoji="1" lang="zh-CN" altLang="en-US" sz="1400" dirty="0"><a:cs typeface="+mn-ea"/><a:sym typeface="+mn-lt"/></a:rPr>',
        "source": "default/h3"},
}

TEMPLATE_CONFIGS = {
    "CTUT": {
        "has_section_title_box": True,   # 内容页有 body#10/11 小框节标题
        "cover_footer_idx": 11,          # 封面落款 body#11
        "toc_style": "ctut",             # 目录: 红底白字 / 灰底深字
    },
    "WRKJ-N": {
        "has_section_title_box": False,  # 内容页无小框(章节信息写进 title)
        "cover_footer_idx": 12,          # 封面落款 body#12
        "toc_style": "wrkj",             # 目录: 高亮红填充白字 / 非高亮线框黑字
    },
}


def log(msg):
    print(msg, file=sys.stderr)


# ───────────────────────── XML 工具 ─────────────────────────

def strip_xmlns(xml_str):
    """去掉元素自带的 xmlns:a 声明, 以便嵌入到已声明命名空间的父元素中."""
    if not xml_str:
        return ""
    return re.sub(r'\s+xmlns:[a-z]+="[^"]*"', "", xml_str)


def make_paragraph(pPr_xml, rPr_xml, text):
    """拼装一个 <a:p> 段落: 克隆模板的 pPr/rPr, 只替换文字.
    text 中的换行 \\n 转为 <a:br/>.
    """
    ppr = strip_xmlns(pPr_xml) if pPr_xml else ""
    rpr = strip_xmlns(rPr_xml) if rPr_xml else ""
    # 处理换行: 按 \n 拆分, 段间插 <a:br/>
    parts = text.split("\n")
    runs = []
    for i, part in enumerate(parts):
        if i > 0:
            runs.append(f"<a:br {NS_A}/>")
        if part:
            runs.append(f"<a:r {NS_A}>{rpr}<a:t>{xml_escape(part)}</a:t></a:r>")
    if not runs:
        # 空文字也要有一个空 run, 保留 rPr 样式
        runs.append(f"<a:r {NS_A}>{rpr}<a:t></a:t></a:r>")
    body = ppr + "".join(runs)
    xml = f"<a:p {NS_A}>{body}</a:p>"
    return ET.fromstring(xml)


def semantic_wrap_cn(text, max_chars=11, max_lines=2):
    """按中文语义给短标题插入换行，避免 PowerPoint 按宽度硬断词。

    仅用于卡片红色标题条：
    - max_chars 按当前卡宽估算一行可容纳字数；
    - 优先在标点/连接词/动宾边界附近断行；
    - 两行放不下时由预检报告，保留完整文字。
    """
    text = str(text or '').strip()
    if len(text) <= max_chars or '\n' in text or max_lines < 2:
        return text
    # 理想断点在中间附近；候选包含中文标点、并列/递进连接词与常见公文动词前。
    ideal = len(text) / 2
    marks = "，、；：:｜|/／-—"
    keywords = ["推动", "推进", "构建", "打造", "强化", "提升", "夯实", "深化", "优化", "完善", "聚焦", "围绕", "实现", "形成", "支撑", "赋能", "保障", "促进", "坚持", "加快", "持续", "全面", "协同", "融合"]
    candidates = []
    for i, ch in enumerate(text):
        if 1 < i < len(text) - 1 and ch in marks:
            # 标点断在标点后，并去掉行首标点风险
            candidates.append(i + 1)
    for kw in keywords:
        start = 0
        while True:
            i = text.find(kw, start)
            if i < 0:
                break
            if 2 <= i <= len(text) - 2:
                candidates.append(i)
            start = i + len(kw)
    # 没有语义候选时，退到最接近中间但不超过 max_chars 的位置。
    if not candidates:
        candidates = list(range(max(2, min(max_chars, len(text) - 2) - 2),
                                min(len(text) - 1, max_chars + 3)))
    def score(pos):
        overflow_penalty = 100 if max(pos, len(text) - pos) > max_chars else 0
        return overflow_penalty + abs(pos - ideal)
    pos = min(candidates, key=score)
    left, right = text[:pos], text[pos:]
    return left + "\n" + right


def replace_txbody_paras(sp_el, new_paras):
    """用新段落列表替换一个 shape 的 txBody 中所有 <a:p>."""
    txBody = sp_el.find("p:txBody", NS)
    if txBody is None:
        return False
    for p_el in list(txBody.findall("a:p", NS)):
        txBody.remove(p_el)
    for new_p in new_paras:
        txBody.append(new_p)
    return True


def _next_shape_id(root):
    """Include the shape tree, groups, pictures, and charts as well as text shapes."""
    ids = (int(node.get('id')) for node in root.findall('.//p:cNvPr', NS) if node.get('id', '').isdigit())
    return max(ids, default=0) + 1


def get_sptree(root):
    """取 slide 的 spTree. 显式 None 判断, 避免 ElementTree 元素布尔求值 DeprecationWarning."""
    spTree = root.find("p:cSld/p:spTree", NS)
    if spTree is None:
        spTree = root.find(".//p:spTree", NS)
    return spTree


# ───────────────────────── 解包/打包/复制页 ─────────────────────────

def unpack_template(template_path, unpack_dir):
    unpack_dir = Path(unpack_dir)
    if unpack_dir.exists():
        shutil.rmtree(unpack_dir)
    unpack_dir.mkdir(parents=True)
    with zipfile.ZipFile(template_path, "r") as zf:
        zf.extractall(unpack_dir)
    return unpack_dir


def pack_directory(unpack_dir, out_path, compression=zipfile.ZIP_DEFLATED):
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression) as zf:
        for f in Path(unpack_dir).rglob("*"):
            if f.is_file():
                zf.write(f, f.relative_to(unpack_dir))


def get_next_slide_number(slides_dir):
    existing = [int(m.group(1)) for f in Path(slides_dir).glob("slide*.xml")
                if (m := re.match(r"slide(\d+)\.xml", f.name))]
    return max(existing) + 1 if existing else 1


def get_next_slide_id(pres_path):
    pres = Path(pres_path).read_text(encoding="utf-8")
    ids = [int(m) for m in re.findall(r'<p:sldId[^>]*id="(\d+)"', pres)]
    return max(ids) + 1 if ids else 256


def get_next_rid(rels_path):
    rels = Path(rels_path).read_text(encoding="utf-8")
    rids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels)]
    return max(rids) + 1 if rids else 1


def duplicate_slide(unpacked_dir, source_slide, register_in_sldidlst=True):
    """复制一个样板页, 自动注册到 [Content_Types]/presentation.rels/sldIdLst.
    返回新 slide 文件名 (如 slide7.xml).
    """
    slides_dir = unpacked_dir / "ppt" / "slides"
    rels_dir = slides_dir / "_rels"
    next_num = get_next_slide_number(slides_dir)
    dest = f"slide{next_num}.xml"
    dest_slide = slides_dir / dest
    dest_rels = rels_dir / f"{dest}.rels"

    shutil.copyfile(slides_dir / source_slide, dest_slide)
    src_rels = rels_dir / f"{source_slide}.rels"
    theme_declaration = ''
    if src_rels.exists():
        from lxml import etree
        relationships = etree.parse(str(src_rels))
        for rel in list(relationships.getroot()):
            kind = rel.get('Type', '').rsplit('/', 1)[-1]
            if kind == 'notesSlide':
                relationships.getroot().remove(rel)
            elif kind == 'themeOverride':
                # PowerPoint requires a separate theme override part for each slide.
                ref = rel.get('Target', '')
                relative_to = Path(unpacked_dir) if ref.startswith('/') else slides_dir
                source = (relative_to / ref.lstrip('/')).resolve()
                theme_dir = (slides_dir.parent / 'theme').resolve()
                if source.parent != theme_dir or theme_declaration or rel.get('TargetMode') == 'External':
                    raise ValueError(f'{source_slide} 页级主题引用异常。')
                number = next_num
                target = theme_dir / f'themeOverride{number}.xml'
                while target.exists():
                    number += 1
                    target = theme_dir / f'themeOverride{number}.xml'
                shutil.copyfile(source, target)
                sidecar = theme_dir / '_rels' / (source.name + '.rels')
                if sidecar.exists():
                    shutil.copyfile(sidecar, sidecar.with_name(target.name + '.rels'))
                rel.set('Target', '../theme/' + target.name)
                theme_declaration = (f'<Override PartName="/ppt/theme/{target.name}" '
                                     'ContentType="application/vnd.openxmlformats-officedocument.themeOverride+xml"/>')
        relationships.write(str(dest_rels), encoding='UTF-8', xml_declaration=True, standalone=True)
    else:
        dest_rels.write_text(
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
            encoding="utf-8")

    # [Content_Types].xml 增加 Override
    ct_path = unpacked_dir / "[Content_Types].xml"
    ct = ct_path.read_text(encoding="utf-8")
    override = (f'<Override PartName="/ppt/slides/{dest}" '
                f'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
    if f"/ppt/slides/{dest}" not in ct:
        ct = ct.replace("</Types>", f"  {override}{theme_declaration}\n</Types>")
        ct_path.write_text(ct, encoding="utf-8")

    # presentation.xml.rels 增加关系
    pres_rels_path = unpacked_dir / "ppt" / "_rels" / "presentation.xml.rels"
    rid_num = get_next_rid(pres_rels_path)
    rid = f"rId{rid_num}"
    pr = pres_rels_path.read_text(encoding="utf-8")
    new_rel = (f'<Relationship Id="{rid}" '
               f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
               f'Target="slides/{dest}"/>')
    if f"slides/{dest}" not in pr:
        pr = pr.replace("</Relationships>", f"  {new_rel}\n</Relationships>")
        pres_rels_path.write_text(pr, encoding="utf-8")

    # presentation.xml 的 sldIdLst 增加条目
    sid = None
    if register_in_sldidlst:
        pres_path = unpacked_dir / "ppt" / "presentation.xml"
        sid = get_next_slide_id(pres_path)
        pc = pres_path.read_text(encoding="utf-8")
        sldid = f'<p:sldId id="{sid}" r:id="{rid}"/>'
        if "<p:sldIdLst>" in pc:
            # 追加到 sldIdLst 末尾(保持页面顺序)
            pc = pc.replace("</p:sldIdLst>", f"{sldid}</p:sldIdLst>", 1)
        else:
            # 空 sldIdLst 可能是 <p:sldIdLst/>
            pc = pc.replace("<p:sldIdLst/>", f"<p:sldIdLst>{sldid}</p:sldIdLst>", 1)
        pres_path.write_text(pc, encoding="utf-8")
    return dest, rid, sid


# ───────────────────────── 样式池 ─────────────────────────

def build_style_pool(template_map):
    """从 template-map.json 的 style-sample 页提取 lvl→{pPr_xml, rPr_xml}.

    优先级(关键修复): 优先取【有实质文本 + 有 pPr/rPr】的段落, 跳过空占位符.
    否则 body 会取到空占位符(如'标题4'的 endParaRPr, pPr 空), 丢失两端对齐/1.5倍行距/14号
    等真实正文样式. style-sample 页(文本框5=body, 文本框6=h1/h2/h3, 文本框3=heading)优先.
    """
    pool = {}
    # 无 style-sample 页的模板(如 WRKJ-N): 直接用默认多级符号样式,
    # 避免从 toc/cover 等页的装饰矩形段落"污染"样式池(如目录序号框的 24号黑字 heading)
    has_style_sample = any(s.get("purpose") == "style-sample"
                           for s in template_map.get("sample_slides", []))
    if not has_style_sample:
        return dict(DEFAULT_STYLE_POOL)
    # 候选: 收集所有 (lvl, pPr, rPr, text, source), 按"有文本+有pPr"排序后入池
    candidates = []
    for s in template_map.get("sample_slides", []):
        is_style_sample = (s.get("purpose") == "style-sample")
        for sh in s.get("shapes", []):
            for p in sh.get("paragraphs", []):
                lvl = p.get("lvl_hint")
                if not lvl:
                    continue
                text = p.get("text", "") or ""
                pPr = p.get("pPr_xml", "") or ""
                rPr = p.get("rPr_xml", "") or ""
                # 评分: 有文本+10, 有pPr+5, style-sample页+3, 非endParaRPr+2
                score = 0
                if text.strip():
                    score += 10
                if pPr.strip():
                    score += 5
                if is_style_sample:
                    score += 3
                if "endParaRPr" not in rPr:
                    score += 2
                candidates.append((score, lvl, pPr, rPr, f"{s['file']}/{sh.get('name','')}"))
    # 按评分降序, 同 lvl 取最高分者入池
    candidates.sort(key=lambda c: -c[0])
    for score, lvl, pPr, rPr, src in candidates:
        if lvl not in pool:
            pool[lvl] = {"pPr_xml": pPr, "rPr_xml": rPr, "source": src}
    # fallback: 池中缺失的 lvl 用 DEFAULT_STYLE_POOL 补(如 WRKJ-N 无 style-sample 页,
    # 正文仍沿用 CTUT 多级符号样式: 电信红 h1 + Wingdings p + 模板短横杠 h3 + 1.5倍行距)
    for lvl in SUPPORTED_LVLS:
        if lvl not in pool:
            pool[lvl] = DEFAULT_STYLE_POOL[lvl]
            log(f"   样式池 fallback: {lvl} ← DEFAULT_STYLE_POOL")
    return pool


def build_sample_map(template_map):
    """purpose → 样板页文件名. 优先级: 该 purpose 的第一个样板页."""
    smap = {}
    for s in template_map.get("sample_slides", []):
        p = s.get("purpose")
        if p and p not in smap and p != "style-sample":
            smap[p] = s["file"]
    # style-sample 页单独记, 用于样式池(不作为内容样板)
    for s in template_map.get("sample_slides", []):
        if s.get("purpose") == "style-sample":
            smap["style-sample"] = s["file"]
            break
    # Built-in maps label the physical samples differently. All content types
    # share the same base page. Only CTUT has a second chapter placeholder.
    if _infer_template_id_from_map(template_map) == 'WRKJ-N':
        smap.setdefault('ending', smap.get('section'))
        smap['section'] = smap.get('cover')
    else:
        smap.setdefault('toc', smap.get('cover'))
        smap['cover'] = smap.get('section') or smap.get('cover')
        smap.setdefault('ending', smap.get('other') or smap.get('section'))
    for purpose in sorted(CONTENT_PURPOSES):
        smap.setdefault(purpose, smap.get('single'))
    return smap


# ───────────────────────── 填充 ─────────────────────────

def find_title_placeholder(root):
    """找 type=title 的占位符 shape."""
    for sp in root.findall(".//p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None and ph.get("type") in ("title", "ctrTitle"):
            return sp
    return None


def find_body_placeholders(root):
    """返回 body 占位符列表(按 idx 排序), 每个 (sp_el, idx)."""
    out = []
    for sp in root.findall(".//p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None and ph.get("type") in ("body", "obj", "txt"):
            idx = ph.get("idx")
            out.append((sp, int(idx) if idx else None))
    out.sort(key=lambda x: (x[1] is None, x[1]))
    return out


def find_textboxes(root):
    """返回自由文本框列表(非占位符, 有 txBody), 按 y 坐标从上到下."""
    out = []
    for sp in root.findall(".//p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None:
            tx = sp.find("p:txBody", NS)
            if tx is not None:
                y = 0
                xfrm = sp.find("p:spPr/a:xfrm", NS)
                if xfrm is not None:
                    off = xfrm.find("a:off", NS)
                    if off is not None:
                        y = int(off.get("y", 0))
                out.append((sp, y))
    out.sort(key=lambda x: x[1])
    return [sp for sp, _ in out]


def fill_placeholder_keep_style(sp_el, text):
    """向占位符填入文字, 克隆占位符原有段落的 pPr/rPr(保留版式样式), 只换文字.

    让 layout 的 lstStyle 生效, 而非用 style_pool 覆盖. 用于:
      - title 占位符 → 页面主标题(继承版式 24号加粗左对齐)
      - body#10/11 小框 → 节标题(继承版式 14号居中/加粗, 即模板的"双节标题"小框)
    若占位符段落无 pPr/rPr(空占位符), 留空 → run 继承 layout lstStyle 的 defRPr.
    """
    tx = sp_el.find("p:txBody", NS)
    if tx is None:
        return False
    pPr_xml = rPr_xml = ""
    first_p = tx.find("a:p", NS)
    if first_p is not None:
        pPr = first_p.find("a:pPr", NS)
        rPr = first_p.find("a:r/a:rPr", NS)
        if pPr is not None:
            pPr_xml = ET.tostring(pPr, encoding="unicode")
        if rPr is not None:
            rPr_xml = ET.tostring(rPr, encoding="unicode")
    para = make_paragraph(pPr_xml, rPr_xml, text)
    replace_txbody_paras(sp_el, [para])
    return True


def _section_label(text):
    """Remove numbering only. Preserve qualifiers and business terminology."""
    raw = str(text or "").strip().replace("\n", " ")
    raw = re.sub(r'^(?:[（(][一二三四五六七八九十0-9]+[）)]|[一二三四五六七八九十0-9]+[、.．])\s*', '', raw)
    return raw.strip() or str(text).strip()


def _page_title(title, section_titles, has_boxes):
    labels = []
    for label in section_titles:
        full = _section_label(label)
        if full in title or (has_boxes and len(full) <= 6):
            continue
        labels.append(label)
    if not labels:
        return title
    separator = ' · ' if '：' in title else '：'
    return ' · '.join(labels) + separator + title


def fill_section_title_box(sp_el, text, max_chars=6):
    """Keep native Z identities and explicitly reset the master body-list indent."""
    label = _section_label(text)
    if len(label) > max_chars:
        raise ValueError(f'章节签超过 {max_chars} 字，请使用完整短名并保留标题限定语。')
    if not fill_placeholder_keep_style(sp_el, label):
        return False
    return True


def _pin_section_paragraph(sp, dual):
    paragraph = sp.find('p:txBody/a:p', NS)
    existing = paragraph.find('a:pPr', NS)
    if existing is not None:
        paragraph.remove(existing)
    align = 'just' if dual else 'ctr'
    paragraph.insert(0, ET.fromstring(
        f'<a:pPr {NS_A} lvl="0" marL="0" marR="0" indent="0" algn="{align}">'
        '<a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'
        '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>'
        '<a:buNone/></a:pPr>'))


def fill_cover_footer(sp_el, text):
    """封面落款自适应：长单位名称缩小字号并开启自适应，避免溢出模板小框。"""
    tx = sp_el.find("p:txBody", NS)
    if tx is None:
        return False
    bodyPr = tx.find("a:bodyPr", NS)
    if bodyPr is not None:
        bodyPr.set("anchor", "ctr")
        bodyPr.set("lIns", "0")
        bodyPr.set("rIns", "0")
        bodyPr.set("tIns", "0")
        bodyPr.set("bIns", "0")
        for child in list(bodyPr):
            if child.tag in (f"{{{NS['a']}}}noAutofit", f"{{{NS['a']}}}normAutofit"):
                bodyPr.remove(child)
        if bodyPr.find("a:spAutoFit", NS) is None:
            bodyPr.append(ET.fromstring(f'<a:spAutoFit {NS_A}/>'))
    # 组织名称过长时使用 13-14 号，确保两行落款不溢出。
    max_line_len = max((len(x) for x in str(text or "").split("\n")), default=0)
    sz = 1300 if max_line_len > 16 else 1500
    ppr = '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="110000"/></a:lnSpc></a:pPr>'
    rpr = (f'<a:rPr lang="zh-CN" sz="{sz}">'
           f'<a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr>')
    replace_txbody_paras(sp_el, [make_paragraph(ppr, rpr, text)])
    return True


def fill_subtitle_split(ph_by_idx, ph_list, subtitle):
    """填两级节标题小框. subtitle 含\n时拆分: 一级→body#10, 二级→body#11;
    无\n时整体→body#10. 返回填入的小框列表(日志用)."""
    if not subtitle:
        return []
    parts = subtitle.split("\n")
    filled = []
    for i, part in enumerate(parts):
        part = part.strip()
        if not part:
            continue
        idx = 10 if i == 0 else 11
        sp = ph_by_idx.get(idx)
        if sp is None and ph_list:
            sp = ph_list[i] if len(ph_list) > i else ph_list[0]
        if sp is not None:
            fill_placeholder_keep_style(sp, part)
            filled.append(f"body#{idx}={part[:18]!r}")
    return filled


def fill_title(root, title_text, style_pool):
    """填页面标题.
    - 有 title 占位符(single/dual 等内容页): 克隆占位符段落样式只换文字,
      让版式 lstStyle 生效 → 模板设计的【页面标题】样式(左对齐24号加粗黑),
      绝不用 heading 覆盖(否则变成红色居中大标题).
    - 无 title 占位符(cover/section 等): 优先填 body#10 占位符(slide1 封面/封底的主标题位),
      用 heading 大标题样式(居中红加粗); 无 body 占位符则兜底填第一个自由文本框.
    """
    sp = find_title_placeholder(root)
    if sp is None:
        # cover/section: 优先 body#10 占位符, 其次第一个文本框
        body_phs = find_body_placeholders(root)
        sp = None
        for ph_sp, idx in body_phs:
            if idx == 10:
                sp = ph_sp
                break
        if sp is None and body_phs:
            sp = body_phs[0][0]
        if sp is None:
            tbs = find_textboxes(root)
            sp = tbs[0] if tbs else None
        if sp is None:
            return False
        tmpl = style_pool.get("heading") or style_pool.get("h1") or {}
        para = make_paragraph(tmpl.get("pPr_xml", ""), tmpl.get("rPr_xml", ""), title_text)
        replace_txbody_paras(sp, [para])
        return True
    # 有 title 占位符: 克隆占位符段落样式只换文字(保留模板版式页面标题样式)
    return fill_placeholder_keep_style(sp, title_text)


def fill_body_shape(sp_el, blocks, style_pool):
    """向一个 body 占位符/文本框填入多层级要点.
    每个 block 从样式池取对应 lvl 的 pPr/rPr, 克隆段落.
    """
    paras = []
    for blk in blocks:
        lvl = blk.get("lvl", "body")
        text = blk.get("text", "")
        tmpl = style_pool.get(lvl)
        if tmpl:
            para = make_paragraph(tmpl["pPr_xml"], tmpl["rPr_xml"], text)
        else:
            # 池中无该 lvl: 退化为纯文字(继承版式), h1/h2/h3 用 body 样式
            fb = style_pool.get("body")
            if fb:
                para = make_paragraph(fb["pPr_xml"], fb["rPr_xml"], text)
            else:
                para = make_paragraph("", "", text)
        bullet = para.find('a:pPr/a:buChar', NS)
        if bullet is not None and bullet.get('char') == 'p':
            props = para.find('a:pPr', NS)
            props.attrib.update(marL='285750', indent='-285750', lvl='0')
            props.find('a:buFont', NS).attrib.update(typeface='Wingdings', panose='05000000000000000000',
                                                    pitchFamily='2', charset='2')
        paras.append(para)
    if paras:
        replace_txbody_paras(sp_el, paras)


def add_content_textbox(root, x, y, cx, cy, name="正文内容"):
    """在 spTree 末尾插入一个自由文本框(用于正文区), 返回 sp 元素.

    模板的 body 占位符是左上角 4.9cm 装饰小框, 不是正文区.
    正文应放在 title 下方的大空白区 → 新建一个自由文本框, 顶对齐 + 自适应.
    """
    new_id = _next_shape_id(root)
    xml = (
        f'<p:sp {NS_P} {NS_A}>'
        f'<p:nvSpPr><p:cNvPr id="{new_id}" name="{name}"/>'
        f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="t">'
        f'<a:noAutofit/></a:bodyPr><a:lstStyle/></p:txBody>'
        f'</p:sp>'
    )
    sp_el = ET.fromstring(xml)
    spTree = get_sptree(root)
    spTree.append(sp_el)
    return sp_el


def _add_title_placeholder(root, text):
    """在空页 spTree 新建一个 title 占位符 shape 并填入文字.

    用于封底空页(CTUT slide5 无自身 shape, 仅继承 layout5):
    新建的 <p:ph type="title"/> 占位符不写 spPr/rPr → 完整继承 layout 的
    title 占位符位置/大小/字号(CTUT layout5 60号居中), 填字后显示封底文字.
    段落留空 pPr/rPr → run 继承 layout lstStyle 的 defRPr(由 fill_placeholder_keep_style 处理).
    """
    new_id = _next_shape_id(root)
    xml = (
        f'<p:sp {NS_P} {NS_A}>'
        f'<p:nvSpPr><p:cNvPr id="{new_id}" name="T 结束语"/>'
        f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr/>'
        f'<p:txBody><a:bodyPr/><a:lstStyle/>'
        f'<a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p>'
        f'</p:txBody></p:sp>'
    )
    sp_el = ET.fromstring(xml)
    get_sptree(root).append(sp_el)
    fill_placeholder_keep_style(sp_el, text)
    return sp_el


# ───────────────────────── 横幅总结句 (banner) ─────────────────────────

BANNER_SZ = 1800          # 横幅字号 18号
BANNER_COLOR = "C00000"   # 横幅颜色 电信深红


def add_banner(root, x, y, cx, text):
    """在 title 下方插入横幅总结句文本框: 居中, 红色加粗 18号, 无边框无填充.

    用于 single/dual/cards 内容页, 总结本页核心结论(1-2行), 与下方正文/卡片保持间距.
    返回 banner 占用的高度(cy), 供正文区下移参考.
    """
    if not text or not text.strip():
        return 0
    lines = _banner_lines(text)
    cy_init = _banner_height(text) - 216000
    new_id = _next_shape_id(root)
    xml = (
        f'<p:sp {NS_P} {NS_A}>'
        f'<p:nvSpPr><p:cNvPr id="{new_id}" name="横幅总结句 [S]"/>'
        f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{cx}" cy="{cy_init}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr" lIns="0" tIns="0" rIns="0" bIns="0">'
        f'<a:noAutofit/></a:bodyPr><a:lstStyle/></p:txBody></p:sp>'
    )
    sp_el = ET.fromstring(xml)
    ppr = '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="125000"/></a:lnSpc></a:pPr>'
    paras = []
    for i, line in enumerate(lines):
        color = BANNER_COLOR if i == 0 else CTUT_COLORS['ink']
        rpr = (f'<a:rPr lang="zh-CN" sz="{BANNER_SZ}" b="1">'
               f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
               '<a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr>')
        paras.append(make_paragraph(ppr, rpr, line))
    replace_txbody_paras(sp_el, paras)
    get_sptree(root).append(sp_el)
    return cy_init + 216000


# ───────────────────────── 目录页 (toc) ─────────────────────────

# 目录页色块/矩形的固定几何(来自 CTUT slide2). y 由章节数动态计算.
TOC_NUM_X, TOC_RECT_X = TOC_SLOTS['A2'][0:4:2]
TOC_HIGHLIGHT_FILL = "C00000"  # 高亮填充: 电信深红
TOC_HIGHLIGHT_TEXT = "FFFFFF"  # 高亮文字: 白
TOC_NORMAL_FILL = "D9D9D9"     # 非高亮填充: 浅灰底
TOC_NORMAL_TEXT = "404040"     # 非高亮文字: 深灰
CN_NUMERALS = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十"]
# 目录页段落居中 pPr(文字在色块/矩形中居中)
TOC_CENTER_PPR = '<a:pPr algn="ctr"/>'


def _set_shape_fill(sp_el, color_hex):
    """设置/清除 shape 的填充色. color_hex=None → noFill(透明)."""
    spPr = sp_el.find("p:spPr", NS)
    if spPr is None:
        return
    # 移除现有填充
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"):
        for el in spPr.findall(tag, NS):
            spPr.remove(el)
    if color_hex:
        fill = ET.fromstring(
            f'<a:solidFill {NS_A}><a:srgbClr val="{color_hex}"/></a:solidFill>')
        # 插到 prstGeom/custGeom 后, ln 前
        ref = spPr.find("a:ln", NS)
        if ref is not None:
            spPr.insert(list(spPr).index(ref), fill)
        else:
            spPr.append(fill)
    else:
        spPr.append(ET.fromstring(f'<a:noFill {NS_A}/>'))


def _set_run_color(sp_el, color_hex):
    """把 shape 内所有 run 的文字色改为 color_hex."""
    for r in sp_el.findall(".//a:r", NS):
        rPr = r.find("a:rPr", NS)
        if rPr is None:
            rPr = ET.fromstring(f'<a:rPr {NS_A}/>')
            r.insert(0, rPr)
        # 清旧色, 设新色
        for sf in rPr.findall("a:solidFill", NS):
            rPr.remove(sf)
        if color_hex:
            rPr.append(ET.fromstring(
                f'<a:solidFill {NS_A}><a:srgbClr val="{color_hex}"/></a:solidFill>'))


def _set_shape_border(sp_el, color_hex, w=9525):
    """设置/清除 shape 边框线. color_hex=None → 无边框(noFill ln); 否则实线色边框."""
    spPr = sp_el.find("p:spPr", NS)
    if spPr is None:
        return
    for el in spPr.findall("a:ln", NS):
        spPr.remove(el)
    if not color_hex:
        ln = ET.fromstring(f'<a:ln {NS_A} w="{w}"><a:noFill/></a:ln>')
    else:
        ln = ET.fromstring(
            f'<a:ln {NS_A} w="{w}"><a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
            f'<a:prstDash val="solid"/></a:ln>')
    # ln 须位于 prstGeom/custGeom 之后、fill(noFill/solidFill) 之后
    fill_ref = spPr.find("a:noFill", NS)
    if fill_ref is None:
        fill_ref = spPr.find("a:solidFill", NS)
    if fill_ref is not None:
        spPr.insert(list(spPr).index(fill_ref) + 1, ln)
    else:
        geom = spPr.find("a:prstGeom", NS)
        if geom is None:
            geom = spPr.find("a:custGeom", NS)
        if geom is not None:
            spPr.insert(list(spPr).index(geom) + 1, ln)
        else:
            spPr.append(ln)


def _set_run_bold(sp_el, bold=True):
    """给 shape 内所有 run 的 rPr 设置加粗."""
    for r in sp_el.findall(".//a:r", NS):
        rPr = r.find("a:rPr", NS)
        if rPr is None:
            rPr = ET.fromstring(f'<a:rPr {NS_A}/>')
            r.insert(0, rPr)
        rPr.set("b", "1" if bold else "0")


# WRKJ-N 目录页几何(来自 WRKJ-N slide2: 4 行, 每行=序号方框 705² + 章节横框 5172×705)
WRKJ_TOC_NUM_X, WRKJ_TOC_RECT_X = TOC_SLOTS['B2'][0:4:2]


def fill_toc_wrkj(root, chapters, highlight_idx):
    """WRKJ-N 目录页: 每行=序号方框 + 章节横框.
    高亮行: 两框红填充 C00000 + 白字加粗; 非高亮行: noFill + 黑线框 + 黑字.
    支持 2-5 章节, 等间距重算 y. 序号填中文数字.
    """
    sps = root.findall(".//p:sp", NS)
    num_shapes, rect_shapes = [], []
    for sp in sps:
        xfrm = sp.find("p:spPr/a:xfrm", NS)
        if xfrm is None:
            continue
        off = xfrm.find("a:off", NS)
        if off is None:
            continue
        x = int(off.get("x", 0))
        if abs(x - WRKJ_TOC_NUM_X) < 200000:
            num_shapes.append(sp)
        elif abs(x - WRKJ_TOC_RECT_X) < 200000:
            rect_shapes.append(sp)

    def ykey(sp):
        off = sp.find("p:spPr/a:xfrm/a:off", NS)
        return int(off.get("y", 0)) if off is not None else 0
    num_shapes.sort(key=ykey)
    rect_shapes.sort(key=ykey)

    n = len(chapters)
    if not 2 <= n <= 5:
        raise ValueError('toc requires 2–5 chapters')
    ys = toc_rows('B2', n)

    def ensure_count(shapes, src_shape):
        while len(shapes) < n:
            clone = ET.fromstring(ET.tostring(src_shape))
            next_id = _next_shape_id(root)
            clone.find('p:nvSpPr/p:cNvPr', NS).set('id', str(next_id))
            shapes.append(clone)
            get_sptree(root).append(clone)
        # 章节数少于样板预设行数时, 从 spTree 删除多余的行(否则残留 shape 与新行重叠)
        if len(shapes) > n:
            sptree = get_sptree(root)
            for sp in shapes[n:]:
                sptree.remove(sp)
        return shapes[:n]
    if num_shapes:
        num_shapes = ensure_count(num_shapes, num_shapes[-1])
    if rect_shapes:
        rect_shapes = ensure_count(rect_shapes, rect_shapes[-1])

    for i in range(n):
        is_hi = (i == highlight_idx)
        num_text = CN_NUMERALS[i] if i < len(CN_NUMERALS) else str(i + 1)
        title = chapters[i] if isinstance(chapters[i], str) else chapters[i].get("title", "")
        for sp, txt in ((num_shapes[i] if i < len(num_shapes) else None, num_text),
                        (rect_shapes[i] if i < len(rect_shapes) else None, title)):
            if sp is None:
                continue
            off = sp.find("p:spPr/a:xfrm/a:off", NS)
            if off is not None:
                off.set("y", str(ys[i]))
            if is_hi:
                _set_shape_fill(sp, "C00000")
                _set_shape_border(sp, None)
                replace_txbody_paras(sp, [make_paragraph(TOC_CENTER_PPR, "", txt)])
                _set_run_color(sp, "FFFFFF")
                _set_run_bold(sp, True)
            else:
                _set_shape_fill(sp, None)
                _set_shape_border(sp, "000000")
                replace_txbody_paras(sp, [make_paragraph(TOC_CENTER_PPR, "", txt)])
                _set_run_color(sp, "000000")
                _set_run_bold(sp, False)


def fill_toc(root, chapters, highlight_idx, style_pool, template_id="CTUT"):
    """填充目录页. 按当前模板分派:
      CTUT:   红底白字 / 灰底深字(序号色块+章节矩形)
      WRKJ-N: 高亮红填充+白加粗 / 非高亮黑线框+黑字(序号方框+章节横框, 4行)
    """
    if template_id == "WRKJ-N":
        fill_toc_wrkj(root, chapters, highlight_idx)
        return
    # ── CTUT: 复制 slide2 样板页(6 shape: 3 序号色块 custGeom + 3 章节矩形 rect).
    # 支持 3-5 章节, 等间距重算 y. 当前章色块+矩形填电信红 C00000 + 白字; 其他 noFill + 灰字.
    # 序号填中文数字(一/二/三/四/五), 章节标题填入矩形.
    sps = root.findall(".//p:sp", NS)
    # 过滤出序号色块(custGeom, x≈TOC_NUM_X) 和章节矩形(rect, x≈TOC_RECT_X)
    num_shapes, rect_shapes = [], []
    for sp in sps:
        xfrm = sp.find("p:spPr/a:xfrm", NS)
        if xfrm is None:
            continue
        off = xfrm.find("a:off", NS)
        if off is None:
            continue
        x = int(off.get("x", 0))
        if abs(x - TOC_NUM_X) < 200000:
            num_shapes.append(sp)
        elif abs(x - TOC_RECT_X) < 200000:
            rect_shapes.append(sp)
    # 按 y 排序
    def ykey(sp):
        off = sp.find("p:spPr/a:xfrm/a:off", NS)
        return int(off.get("y", 0)) if off is not None else 0
    num_shapes.sort(key=ykey)
    rect_shapes.sort(key=ykey)

    n = len(chapters)
    ys = toc_rows('A2', n)

    # 调整/填充每行: 复用已有 shape, 不够则克隆最后一行
    def ensure_count(shapes, src_shape):
        while len(shapes) < n:
            clone = ET.fromstring(ET.tostring(src_shape))
            next_id = _next_shape_id(root)
            clone.find('p:nvSpPr/p:cNvPr', NS).set('id', str(next_id))
            shapes.append(clone)
            spTree = get_sptree(root)
            spTree.append(clone)
        # 章节数少于样板预设行数时, 从 spTree 删除多余的行(否则残留 shape 与新行重叠)
        if len(shapes) > n:
            spTree = get_sptree(root)
            for sp in shapes[n:]:
                spTree.remove(sp)
        return shapes[:n]

    if num_shapes:
        num_shapes = ensure_count(num_shapes, num_shapes[-1])
    if rect_shapes:
        rect_shapes = ensure_count(rect_shapes, rect_shapes[-1])
    # 兼容老语法: 上面 ensure_count 内用到 spTree, 此处无需额外处理

    # 重排 y + 填内容. 顺序关键: 先 replace 重建段落, 再 _set_run_color 设色,
    # 否则 replace 会把 _set_run_color 设的 rPr 覆盖丢失.
    # 高亮章: 红底(C00000)+白字; 非高亮: 灰底(D9D9D9)+深灰字. 文字居中.
    for i in range(n):
        is_hi = (i == highlight_idx)
        fill_color = TOC_HIGHLIGHT_FILL if is_hi else TOC_NORMAL_FILL
        text_color = TOC_HIGHLIGHT_TEXT if is_hi else TOC_NORMAL_TEXT
        # 序号色块
        if i < len(num_shapes):
            sp = num_shapes[i]
            off = sp.find("p:spPr/a:xfrm/a:off", NS)
            if off is not None:
                off.set("y", str(ys[i]))
            _set_shape_fill(sp, fill_color)
            num_text = CN_NUMERALS[i] if i < len(CN_NUMERALS) else str(i + 1)
            replace_txbody_paras(sp, [make_paragraph(TOC_CENTER_PPR, "", num_text)])
            _set_run_color(sp, text_color)
        # 章节矩形
        if i < len(rect_shapes):
            sp = rect_shapes[i]
            off = sp.find("p:spPr/a:xfrm/a:off", NS)
            if off is not None:
                off.set("y", str(ys[i]))
            _set_shape_fill(sp, fill_color)
            title = chapters[i] if isinstance(chapters[i], str) else chapters[i].get("title", "")
            replace_txbody_paras(sp, [make_paragraph(TOC_CENTER_PPR, "", title)])
            _set_run_color(sp, text_color)


# ───────────────────────── 卡片页 (cards) ─────────────────────────

CARD_TITLE_FILL = "C00000"   # 卡片标题条填充: 电信深红
CARD_TITLE_TEXT = "FFFFFF"   # 卡片标题文字: 白
CARD_BORDER_CLR = "000000"   # 卡片黑色边框
CARD_TITLE_SZ = 1400
CARD_BODY_SZ = 1400          # 正文字号 14号


CARD_PAD = 91440
CARD_GUTTER = 137160
PLOT_PAD = 76200


@dataclass(frozen=True)
class CardSlot:
    x: int
    y: int
    width: int
    height: int
    title: str
    heading: int
    side_width: int = 0
    image: int = 0
    plot: int = 0
    premise: int = 0
    result: int = 0

    @property
    def text_top(self):
        return self.y + self.heading + self.premise + self.plot

    @property
    def text_width(self):
        return self.width - self.side_width

    @property
    def text_height(self):
        return self.y + self.height - self.text_top - self.image - self.result

    @property
    def chart_box(self):
        return (self.x + PLOT_PAD, self.y + self.heading + PLOT_PAD,
                self.width - 2 * PLOT_PAD, self.plot - 2 * PLOT_PAD)


def _card_lines(card, width):
    return _body_lines(card.get('content'), width - 2 * CARD_PAD)


def _card_slots(cards, layout, page_w, page_h, banner_h, margin_x=457200):
    """Calculate row alignment and the chart/text split once for all consumers."""
    positions, _ = card_layout_positions(layout, len(cards), page_w, page_h, body_top(banner_h), margin_x)
    if len(cards) > len(positions):
        raise ValueError(f'{layout or "1xN"} 卡片数量超过布局容量')
    slots = []
    for card, (x, y, width, height) in zip(cards, positions):
        title, heading = _card_heading(card.get('title', ''), width)
        slots.append(CardSlot(x, y, width, height, title, heading, image=_card_image_height(card, layout, height)))
    if not slots:
        return []
    # Align all title strips in each row, including cards with wrapped headings.
    slots = [replace(s, heading=max(t.heading for t in slots if t.y == s.y)) for s in slots]
    if (2 <= len(slots) <= 4 and len({s.y for s in slots}) == 1
            and all(not any(key in card for key in ('image','chart','icon','premise','result')) for card in cards)):
        capacity = (slots[0].text_height - 91440) // BODY_LINE
        if any(_card_lines(c, s.width) > capacity for c, s in zip(cards, slots)):
            def fits(card, points):
                width = points * 12700
                return (_card_heading(card['title'], width)[1] <= slots[0].heading
                        and _card_lines(card, width) <= capacity)

            widths = grid.fit_card_widths(cards, sum(s.width for s in slots) / 12700, fits)
            if widths:
                x = margin_x
                for i, (card, slot, points) in enumerate(zip(cards, slots, widths)):
                    width = round(points * 12700) if i < len(slots)-1 else page_w - margin_x - x
                    slots[i] = replace(slot, x=x, width=width, title=_card_heading(card['title'], width)[0])
                    x += width + CARD_GUTTER
    if layout == '2x2-image':
        # Reserve enough space for the longest paragraph, then give the rest to the picture.
        for index, (card, slot) in enumerate(zip(cards, slots)):
            if card.get('image_h'):
                continue
            capacity = (slot.height - slot.heading - 91440) // BODY_LINE
            for percent in range(36, 60):
                text_w = slot.width * percent // 100
                if _card_lines(card, text_w) <= capacity:
                    slots[index] = replace(slot, side_width=slot.width - text_w, image=0)
                    break
    if 'chart' in cards[0]:
        lines = max(_card_lines(card, s.width) for card, s in zip(cards, slots))
        available = slots[0].text_height
        # Space below each chart is driven by the longer of the two explanations.
        plot_h = min(available - lines * BODY_LINE - 2 * PLOT_PAD, int(available * .70))
        return [replace(s, plot=plot_h) for s in slots]
    if 'premise' in cards[0]:
        def band_height(field):
            rows = max(_line_count(card[field], s.width - 2 * CARD_PAD, 14)
                       for card, s in zip(cards, slots))
            return rows * BODY_LINE + 110000
        premise, result = band_height('premise'), band_height('result')
        return [replace(s, premise=premise, result=result) for s in slots]
    return slots


def _card_paragraphs(textbox, blocks, style_pool):
    fill_body_shape(textbox, blocks, style_pool)
    for p in textbox.findall('p:txBody/a:p', NS):
        for run in p.findall('a:r/a:rPr', NS):
            run.set('sz', str(CARD_BODY_SZ))
            for tag in ('ea', 'latin'):
                existing = run.find('a:' + tag, NS)
                if existing is not None:
                    run.remove(existing)
                before = next((i for i, child in enumerate(run) if child.tag.rsplit('}', 1)[-1]
                               in ('latin', 'ea', 'cs', 'sym')), len(run))
                run.insert(before, ET.Element(f"{{{NS['a']}}}{tag}", {'typeface': '微软雅黑'}))


def add_card(spTree, new_id, slot, content_blocks, style_pool, original_index):
    """Classic rectangular frame, red title strip and editable body."""
    x, y, cx, card_cy = slot.x, slot.y, slot.width, slot.height
    title_wrapped, title_h = slot.title, slot.heading
    border_w = 9525         # 边框线 0.75pt
    # 1. 黑色边框矩形(包围整卡)
    border_id = new_id
    border_name = (f"卡片边框-原始索引-{original_index}" if original_index is not None
                   else f"卡片边框{border_id}")
    border_xml = (
        f'<p:sp {NS_P} {NS_A}>'
        f'<p:nvSpPr><p:cNvPr id="{border_id}" name="{border_name}"/>'
        f'<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{cx}" cy="{card_cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:noFill/>'
        f'<a:ln w="{border_w}"><a:solidFill><a:srgbClr val="{CARD_BORDER_CLR}"/></a:solidFill></a:ln></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="t"/>'
        f'<a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    )
    border_sp = ET.fromstring(border_xml)
    spTree.append(border_sp)
    # 2. 红色标题条(y 与边框顶同高, append 在边框后 → z-order 在上层, 盖住上边框)
    title_id = new_id + 1
    title_xml = (
        f'<p:sp {NS_P} {NS_A}>'
        f'<p:nvSpPr><p:cNvPr id="{title_id}" name="卡片标题{title_id}"/>'
        f'<p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
        f'<a:ext cx="{cx}" cy="{title_h}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{CARD_TITLE_FILL}"/></a:solidFill></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="ctr" lIns="91440" tIns="0" rIns="91440" bIns="0"/>'
        f'<a:lstStyle/></p:txBody></p:sp>'
    )
    title_sp = ET.fromstring(title_xml)
    spTree.append(title_sp)
    title_ppr = '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="110000"/></a:lnSpc></a:pPr>'
    title_rpr = (f'<a:rPr lang="zh-CN" sz="{CARD_TITLE_SZ}" b="1">'
                 f'<a:solidFill><a:srgbClr val="{CARD_TITLE_TEXT}"/></a:solidFill>'
                 f'<a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr>')
    replace_txbody_paras(title_sp, [make_paragraph(title_ppr, title_rpr, title_wrapped)])
    # 3. 正文文本框(透明, 与黑边框等宽, 标题条下方, 高度随内容自适应)
    txt_id = new_id + 2
    txt_y, txt_cy = slot.text_top, slot.text_height
    txt_xml = (
        f'<p:sp {NS_P} {NS_A}>'
        f'<p:nvSpPr><p:cNvPr id="{txt_id}" name="卡片正文{txt_id}"/>'
        f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{txt_y}"/>'
        f'<a:ext cx="{slot.text_width}" cy="{txt_cy}"/></a:xfrm>'
        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="t" lIns="{CARD_PAD}" tIns="45720" rIns="{CARD_PAD}" bIns="45720">'
        f'<a:noAutofit/></a:bodyPr>'
        f'<a:lstStyle/></p:txBody></p:sp>'
    )
    txt_sp = ET.fromstring(txt_xml)
    spTree.append(txt_sp)
    # 填正文(多层级要点, 克隆样式池 — 还原电信红/Wingdings编号符号)
    _card_paragraphs(txt_sp, content_blocks, style_pool)
    return 3


def card_layout_positions(layout, n, page_w, page_h, top_y0, margin_x=457200, gap=CARD_GUTTER):
    """按布局代号计算每张卡片的位置[(x,y,cx,cy), ...]. 返回 (positions, log_desc).
    支持布局库:
      ''/'1xN'  默认1行N列横向(2-4卡)
      '1x4'/'1x5'/'1x6'  单行4–6卡
      '2x2'     2行2列(4卡)
      '2x3'     2行3列(6卡)
      '2x4'     2行4列(8卡, 小标题框)
      '1big3'   1大卡(左占2列2行)+3小卡(右纵列), 共4卡
      '1big2'   1大卡(左)+2小卡(右纵列), 共3卡
    返回全部可用槽位，调用方负责校验数量。
    """
    bottom_margin = 360000
    avail_h = page_h - top_y0 - bottom_margin
    area_w = page_w - 2 * margin_x
    positions = []
    desc = ""

    def grid(rows, cols):
        """规则网格 rows×cols, 返回 positions 列表."""
        row_gap = 182880
        col_cx = (area_w - gap * (cols - 1)) // cols
        card_cy = (avail_h - row_gap * (rows - 1)) // rows
        ps = []
        for r in range(rows):
            for c in range(cols):
                x = margin_x + c * (col_cx + gap)
                y = top_y0 + r * (card_cy + row_gap)
                width = page_w - margin_x - x if c == cols - 1 else col_cx
                ps.append((x, y, width, card_cy))
        return ps, f"{rows}行{cols}列 (单卡 {col_cx/360000:.2f}x{card_cy/360000:.2f}cm)"

    if layout in ("2x4",):
        return grid(2, 4)
    if layout in ("2x3",):
        return grid(2, 3)
    if layout in ("2x2", "2x2-image"):
        return grid(2, 2)
    if layout in ('1x5', '1x6'):
        gap = 91440
        return grid(1, int(layout[-1]))
    if layout in ("1big3", "1big2"):
        small_n = 3 if layout == "1big3" else 2
        # 左大卡占 60% 宽, 右小卡纵列占 40% 宽
        big_cx = int(area_w * 0.6) - gap // 2
        small_cx = area_w - big_cx - gap
        small_gap = 182880
        small_cy = (avail_h - small_gap * (small_n - 1)) // small_n
        positions.append((margin_x, top_y0, big_cx, avail_h))  # 大卡占满高度
        for i in range(small_n):
            x = margin_x + big_cx + gap
            y = top_y0 + i * (small_cy + small_gap)
            positions.append((x, y, small_cx, small_cy))
        return positions, f"1大{small_n}小 (大卡{big_cx/360000:.2f}x{avail_h/360000:.2f}cm 小卡{small_cx/360000:.2f}x{small_cy/360000:.2f}cm)"
    return grid(1, max(2, min(4, n)))


def _stage_band(root, slot, card, field, number):
    result = field == 'result'
    name = '阶段成果' if result else '阶段前提'
    height = slot.result if result else slot.premise
    top = slot.y + slot.height - height if result else slot.y + slot.heading
    x, width = slot.x + CARD_PAD, slot.width - 2 * CARD_PAD
    box = add_content_textbox(root, x, top + 45720, width, height - 91440, name + str(number))
    body = box.find('p:txBody/a:bodyPr', NS)
    body.attrib.update(lIns='0', rIns='0', tIns='0', bIns='0', anchor='ctr')
    color = TELECOM_RED if result else '000000'
    props = (f'<a:rPr lang="zh-CN" sz="1400" b="1"><a:solidFill><a:srgbClr val="{color}"/>'
             '</a:solidFill><a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr>')
    replace_txbody_paras(box, [make_paragraph(DEFAULT_STYLE_POOL['body']['pPr_xml'], props, card[field])])
    rule_y = top if result else top + height
    line = add_content_textbox(root, x, rule_y, width, 6350, f'分隔线{name}{number}')
    line.remove(line.find('p:txBody', NS))
    props = line.find('p:spPr', NS)
    props.remove(props.find('a:noFill', NS))
    props.append(ET.fromstring(f'<a:solidFill {NS_A}><a:srgbClr val="{CTUT_COLORS["line"]}"/></a:solidFill>'))


def fill_cards(root, cards, subtitle, style_pool, page_w=12192000, page_h=6858000, banner_h=0, layout="", margin_x=457200):
    """填充卡片页: title 主标题 + body#10/11 小框节标题 + N 张卡片.
    每张卡片 = 黑色边框包围 + 红色标题条压顶(居中加粗14号白字) + 正文文本框.
    layout 指定布局库代号(见 card_layout_positions); subtitle 含\\n时拆两级.
    """
    if subtitle:
        body_phs = find_body_placeholders(root)
        ph_by_idx_l = {idx: sp for sp, idx in body_phs if idx is not None}
        ph_list_l = [sp for sp, _ in body_phs]
        filled = fill_subtitle_split(ph_by_idx_l, ph_list_l, subtitle)
        if filled:
            log(f"   小框节标题: {filled}")
    slots = _card_slots(cards, layout, page_w, page_h, banner_h, margin_x)
    tree = get_sptree(root)
    next_id = _next_shape_id(root)
    for i, (card, slot) in enumerate(zip(cards, slots)):
        next_id += add_card(tree, next_id, slot, card.get('content', []), style_pool, i)
    for i, (card, slot) in enumerate(zip(cards, slots), 1):
        if slot.premise:
            _stage_band(root, slot, card, 'premise', i)
            _stage_band(root, slot, card, 'result', i)


CHART_GAP = 360000
CARD_PLOT_GAP = 330200
BODY_LINE = round(14 * 12700 * 1.32 * 1.5)
FLOW_GAP = 36000
FLOW_HEADING = 520000


def _flow_detail_y(banner_h, note_lines=2):
    return body_top(banner_h) + FLOW_HEADING + 140000 + 280000 * note_lines


def _flow_grid(nodes, inner):
    width = (inner - (len(nodes) - 1) * FLOW_GAP) // max(1, len(nodes))
    lines = max((_line_count(n.get('note') or n.get('detail', ''), width - 91440, 14)
                 for n in nodes if n.get('note') or n.get('detail')), default=0)
    return width, lines


def fill_flow(root, nodes, spec, page_w=12192000, page_h=6858000, banner_h=0, style_pool=None):
    margin = spec.get('_guide_margin', 548640)
    inner = page_w - 2 * margin
    width, lines = _flow_grid(nodes, inner)
    top = body_top(banner_h)
    for i, node in enumerate(nodes):
        x = margin + i * (width + FLOW_GAP)
        box = add_content_textbox(root, x, top, width, FLOW_HEADING, f'流程节点{i+1}')
        props = box.find('p:spPr', NS)
        geom = props.find('a:prstGeom', NS)
        geom.set('prst', 'chevron' if i else 'homePlate')
        ET.SubElement(geom[0], f"{{{NS['a']}}}gd", name='adj', fmla='val 26000')
        props.remove(props.find('a:noFill', NS))
        props.append(ET.fromstring(f'<a:solidFill {NS_A}><a:srgbClr val="{TELECOM_RED}"/></a:solidFill>'))
        props.append(ET.fromstring(f'<a:ln {NS_A}><a:noFill/></a:ln>'))
        _flow_text(box, node['name'], 1600, 'FFFFFF', 1)
        note = node.get('note') or node.get('detail')
        if note:
            body = add_content_textbox(root, x, top + FLOW_HEADING + 38000,
                                       width, lines * 280000, f'流程说明{i+1}')
            _flow_text(body, note, 1400, CTUT_COLORS['ink'], 0)
    blocks = spec.get('content') or spec.get('details')
    if blocks:
        y = _flow_detail_y(banner_h, lines)
        columns = _flow_columns(blocks, inner, page_h - y - 360000)
        for i, (group, x, width) in enumerate(columns):
            box = add_content_textbox(root, margin + x, y, width, page_h - y - 360000, f'流程补充说明{i+1}')
            fill_body_shape(box, group, style_pool or DEFAULT_STYLE_POOL)
            spare = page_h - y - 360000 - 91440 - _body_lines(group, width - 182880) * BODY_LINE
            _space_paragraphs(box, range(1, len(group)), spare, 1000)


def _flow_columns(blocks, width, height):
    headings = [i for i, b in enumerate(blocks) if b.get('lvl') == 'h1']
    if len(headings) == 2 and headings[0] == 0:
        column = (width - CHART_GAP) // 2
        groups = (blocks[:headings[1]], blocks[headings[1]:])
        if all(_body_lines(group, column - 182880) * BODY_LINE + 91440 <= height for group in groups):
            return [(group, i * (column + CHART_GAP), column) for i, group in enumerate(groups)]
    return [(blocks, 0, width)]


def _flow_text(shape, value, size, color, bold):
    props = shape.find('p:txBody/a:bodyPr', NS)
    props.attrib.update(anchor='ctr', lIns='0', rIns='0', tIns='0', bIns='0')
    ppr = '<a:pPr algn="ctr"><a:buNone/></a:pPr>'
    rpr = (f'<a:rPr lang="zh-CN" sz="{size}" b="{bold}"><a:solidFill>'
           f'<a:srgbClr val="{color}"/></a:solidFill><a:latin typeface="微软雅黑"/>'
           '<a:ea typeface="微软雅黑"/></a:rPr>')
    replace_txbody_paras(shape, [make_paragraph(ppr, rpr, value)])


def _body_columns(spec):
    if spec['purpose'] == 'single':
        return [spec.get('content') or []]
    columns = []
    for section in spec.get('sections') or []:
        blocks = list(section.get('content') or [])
        if section.get('subtitle'):
            blocks.insert(0, {'lvl': 'h1', 'text': section['subtitle']})
        columns.append(blocks)
    return columns


def _text_units(text):
    return sum(0.6 if char.isascii() else 1 for char in text)


def _line_count(text, width, size):
    # Approximate Latin / CJK advance widths. A hard break always starts a line.
    units = max(1, width // (size * 12700))
    lines = 0
    for part in str(text).split('\n'):
        length = _text_units(part)
        lines += max(1, math.ceil(length / units))
    return lines


def _banner_lines(text):
    """Prefer parallel clauses. Leave overlong unbreakable text to preflight."""
    lines = text.strip().split('\n')
    if len(lines) != 1 or _text_units(lines[0]) <= 45:
        return lines
    sentence = lines[0]
    if _text_units(sentence) > 90:
        return lines
    candidates = []
    for i in range(1, len(sentence)):
        left, right = sentence[:i], sentence[i:]
        w1, w2 = _text_units(left), _text_units(right)
        if min(w1, w2) < 12 or max(w1, w2) > 45 or right[0] in '，。？！：、；）”%％':
            continue
        if left[-1] in '（“' or re.search(r'[A-Za-z0-9.]+$', left) and re.match(r'[A-Za-z0-9.万亿年月元]', right):
            continue
        penalty = 0 if left[-1] in '，；。' else 8 if left[-1] in '：、 ' else 20
        candidates.append((penalty + abs(w1 - w2), i))
    if not candidates:
        return lines
    cut = min(candidates)[1]
    return [sentence[:cut], sentence[cut:]]


def _banner_height(text):
    if not text or not text.strip():
        return 0
    rows = sum(max(1, math.ceil(_text_units(line) / 45)) for line in _banner_lines(text))
    return rows * 457200 + 216000


def _body_lines(blocks, width, bullets=True):
    lines = 0
    for block in blocks or []:
        indent = 0
        if bullets and block.get('lvl') in ('h1', 'h2', 'h3'):
            indent = 285750
        lines += _line_count(block.get('text', ''), width - indent, 14)
    return lines


def _card_heading(title, width):
    limit = max(3, int((width - 182880) / (CARD_TITLE_SZ * 127)))
    if _text_units(title) <= limit and "\n" not in title:
        return title, 456840
    wrapped = semantic_wrap_cn(title, max_chars=limit)
    return wrapped, 720000 if '\n' in wrapped else 456840


def _card_image_height(card, layout, height):
    if card.get('image_h'):
        return card['image_h']
    return int(height * 0.4) if 'image' in layout or card.get('image') else 0


def _card_page_height(spec, page_w, page_h, banner_h):
    if spec['purpose'] != 'cards_chart':
        return page_h
    # Adapt the top region to the tallest card, keeping a full-width chart below.
    cards = spec.get('cards') or []
    layout = spec.get('layout') or ''
    top = body_top(banner_h)
    maximum = page_h - CARD_PLOT_GAP - DENSITY_RULES['cards_chart']['min_chart_height_emu']
    if layout.startswith(('2x', '1big')):
        return maximum
    positions, _ = card_layout_positions(layout, len(cards), page_w, maximum, top, spec.get('_guide_margin', 457200))
    required = 0
    for card, (_, _, width, height) in zip(cards, positions):
        _, heading = _card_heading(card.get('title', ''), width)
        lines = _card_lines(card, width)
        image_h = _card_image_height(card, layout, height)
        required = max(required, heading + image_h + lines * BODY_LINE + 91440)
    return min(maximum, top + required + 360000)


def _comparison_space(spec):
    height = composition.comparison_height(spec.get('comparison'))
    return height + 12 * 12700 if height else 0


def _chart_geometry(spec, page_w, page_h, banner_h):
    top = max(1152000, 900000 + banner_h)
    if spec['purpose'] == 'cards_chart':
        top = _card_page_height(spec, page_w, page_h, banner_h) - 360000 + CARD_PLOT_GAP
    bottom = page_h - 360000
    available_h = bottom - top - _comparison_space(spec)
    inner = page_w - 2 * spec.get('_guide_margin', 548640)
    chart = spec.get('chart') or {}
    compact = (spec['purpose'] == 'chart' and 0 < _chart_data_points(chart) <= 4
               and chart.get('type') in ('column', 'clustered_column', 'bar', 'clustered_bar', 'line'))
    if not spec.get('content'):
        return top, inner, min(available_h, 2800000) if compact else available_h
    width = (inner - CHART_GAP) // 2
    needed = sum(_comment_heights(spec['content'], width))
    # Allow normal paragraph spacing, without stretching sparse explanations down a page.
    gaps = len(spec['content']) - 1
    floor = 2600000 if compact else 3450000
    spacing = 300000 if compact else 500000
    height = min(available_h, max(floor, needed + gaps * spacing))
    return top, width, height


def _comment_parts(block):
    text = block['text'].strip()
    if block.get('label'):
        return block['label'], text
    prefix, separator, detail = text.partition('：')
    if separator and detail.strip() and 2 <= len(prefix) <= 12:
        return prefix, detail.strip()
    return '', text


def _comment_heights(blocks, width):
    heights = []
    for block in blocks:
        title, text = _comment_parts(block)
        heading = _line_count(title, width, 15) * 310000 if title else 0
        heights.append(heading + _line_count(text, width - (90000 if title else 285750), 14) * 308000)
    return heights


def _chart_comments(slide, blocks, x, y, width, height):
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
    from pptx.util import Pt
    heights = _comment_heights(blocks, width)
    if len(heights) == 1:
        heights[0] = height
    gap = (height - sum(heights)) // max(1, len(blocks) - 1)
    for i, (block, required) in enumerate(zip(blocks, heights)):
        box = slide.shapes.add_textbox(x, y, width, required)
        box.name = f'图表解读{i+1}'
        frame = box.text_frame
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor = MSO_ANCHOR.TOP
        para = frame.paragraphs[0]
        title, text = _comment_parts(block)
        if title:
            para.text = title
            para.font.name = '微软雅黑'
            para.font.size = Pt(15)
            para.font.bold = True
            para.font.color.rgb = RGBColor.from_string(TELECOM_RED)
            para.line_spacing = Pt(22)
            para.space_after = Pt(2)
            para = frame.add_paragraph()
        para.text = text
        if not title and block.get('lvl') != 'h1':
            from pptx.oxml import parse_xml
            props = para._p.get_or_add_pPr()
            props.set('marL', '285750')
            props.set('indent', '-285750')
            props.append(parse_xml(f'<a:buFont {NS_A} typeface="Wingdings" pitchFamily="2" charset="2" panose="05000000000000000000"/>'))
            props.append(parse_xml(f'<a:buChar {NS_A} char="p"/>'))
        para.font.name = '微软雅黑'
        para.font.bold = block.get('lvl') in ('h1', 'h2')
        para.font.size = Pt(14)
        para.font.color.rgb = RGBColor.from_string(TELECOM_RED if block.get('lvl') == 'h1' else CTUT_COLORS['ink'])
        para.line_spacing = Pt(24)
        para.alignment = PP_ALIGN.JUSTIFY
        y += required + gap


def timeline_geometry(spec, page_w, page_h, banner_h, margin_x=548640):
    """Content-fitted open rows with larger dates and no tall rail or oversized cells."""
    top = max(1152000, 900000 + banner_h) + 60000
    bottom = page_h - 360000
    items = spec.get('items') or spec.get('milestones') or []
    title_w = round(2.52 * 914400)
    detail_w = page_w - 2 * margin_x - round(4.35 * 914400)
    rows, y = [], top
    for item in items:
        detail = str(item.get('detail', item.get('description', '')))
        title = str(item.get('title', ''))
        detail_lines = _line_count(detail, detail_w, 14)
        title_lines = _line_count(title, title_w, 15)
        height = max(610000, max(detail_lines * 245000, title_lines * 275000) + 140000)
        rows.append({'y': y, 'height': height, 'date': str(item.get('date', item.get('time', ''))),
                     'title': title, 'detail': detail, 'font_size': 14})
        y += height
    if rows and y < bottom:
        extra = min(205000, (bottom - y) // len(rows))
        for index, row in enumerate(rows):
            row['y'] += index * extra
            row['height'] += extra
    return rows


def _content_geometry(purpose, page_w, page_h, banner_h=0, image_position="", margin_x=548640):
    """Return body boxes, reserving the opposite half for left/right page images."""
    top_y = body_top(banner_h)
    bottom_margin = 360000
    box_h = page_h - top_y - bottom_margin
    inner_w = page_w - 2 * margin_x
    image_position = str(image_position or "").lower()
    if image_position in ('left', 'right'):
        inner_w = (inner_w - CHART_GAP) // 2
        if image_position == 'left':
            margin_x = (page_w + CHART_GAP) // 2
    if purpose == "dual":
        gap = 360000 if image_position else 600000
        col_w = (inner_w - gap) // 2
        return [
            (margin_x, top_y, col_w, box_h),
            (margin_x + col_w + gap, top_y, col_w, box_h),
        ]
    return [(margin_x, top_y, inner_w, box_h)]


def _align_image_paragraphs(shape, blocks, image, width, height, page_w, spec):
    picture_width = (page_w - 2 * spec.get('_guide_margin', 548640) - CHART_GAP) // 2
    height = side_image_height(image, picture_width, height)
    lines = _body_lines(blocks, width - 182880)
    headings = [i for i, b in enumerate(blocks) if i and b.get('lvl') == 'h1']
    starts = headings or list(range(1, len(blocks)))
    text_minimum = 91440 + lines * 315000
    extent = shape.find('p:spPr/a:xfrm/a:ext', NS)
    extent.set('cy', str(min(int(extent.get('cy')), max(height, text_minimum))))
    _space_paragraphs(shape, starts, height - text_minimum, 2400)


def _space_paragraphs(shape, starts, spare, maximum):
    if not starts or spare <= 0:
        return
    before = min(maximum, spare // (127 * len(starts)))
    paragraphs = shape.findall('p:txBody/a:p', NS)
    for i in starts:
        props = paragraphs[i].find('a:pPr', NS)
        if props is None:
            continue
        existing = props.find('a:spcBef', NS)
        if existing is not None:
            props.remove(existing)
        space = ET.fromstring(f'<a:spcBef {NS_A}><a:spcPts val="{before}"/></a:spcBef>')
        props.insert(1 if props.find('a:lnSpc', NS) is not None else 0, space)


def _fill_ruled(root, sections, style_pool, banner_h, margin):
    """Open columns share a red rule baseline and a common body origin."""
    subtitles = any(section.get('subtitle') for section in sections)
    slots = ruled_geometry(len(sections), subtitles, banner_h, margin)
    for i, (section, slot) in enumerate(zip(sections, slots), 1):
        for key, name, size, color in [('title', '分栏标题', 1600, TELECOM_RED),
                                       ('subtitle', '分栏副题', 1400, '000000')]:
            if not section.get(key):
                continue
            box = add_content_textbox(root, *slot[key], name=f'{name}{i} [D2]')
            box.find('p:txBody/a:bodyPr', NS).attrib.update(anchor='ctr', lIns='0', rIns='0', tIns='0', bIns='0')
            ppr = '<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:buNone/></a:pPr>'
            rpr = (f'<a:rPr lang="zh-CN" sz="{size}" b="1"><a:solidFill><a:srgbClr val="{color}"/>'
                   '</a:solidFill><a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr>')
            replace_txbody_paras(box, [make_paragraph(ppr, rpr, section[key])])
        line = add_content_textbox(root, *slot['rule'], name=f'栏内红线{i} [D2]')
        line.remove(line.find('p:txBody', NS))
        props = line.find('p:spPr', NS)
        props.remove(props.find('a:noFill', NS))
        props.append(ET.fromstring(f'<a:solidFill {NS_A}><a:srgbClr val="{TELECOM_RED}"/></a:solidFill>'))
        box = add_content_textbox(root, *slot['body'], name=f'分栏正文{i} [D2]')
        _card_paragraphs(box, section['content'], style_pool)


def fill_slide(unpacked_dir, slide_file, slide_spec, style_pool,
               page_w=12192000, page_h=6858000, template_id="CTUT"):
    """Render template-specific navigation and a shared content layout."""
    cfg = TEMPLATE_CONFIGS.get(template_id, TEMPLATE_CONFIGS['CTUT'])
    slide_path = unpacked_dir / "ppt" / "slides" / slide_file
    tree = ET.parse(slide_path)
    root = tree.getroot()

    purpose = slide_spec.get("purpose", "single")

    # toc 目录页: 无 title 占位符, 直接填目录结构
    if purpose == "toc":
        chapters = slide_spec.get("chapters", [])
        highlight_idx = slide_spec.get("highlight_idx", 0)
        fill_toc(root, chapters, highlight_idx, style_pool, template_id)
        tree.write(slide_path, encoding="UTF-8", xml_declaration=True)
        return

    if purpose in ('cover', 'section'):
        # Inherit the cover's type and fitting, including an empty optional footer.
        slots = {sp.find('p:nvSpPr/p:cNvPr', NS).get('name'): sp for sp, _ in find_body_placeholders(root)}
        if 'T 封面标题' in slots and 'F 封面落款' in slots:
            footer = slide_spec.get('footer', '')
            if not footer:
                footer = '\n'.join(block['text'] for item in slide_spec.get('bodies', [])
                                   if item.get('ph_idx') != 10 for block in item.get('blocks', []))
            for name, text in [('T 封面标题', slide_spec.get('title', '')), ('F 封面落款', footer)]:
                shape = slots[name]
                props = shape.find('p:txBody/a:bodyPr', NS)
                props.clear()
                replace_txbody_paras(shape, [make_paragraph('', '', text)])
            tree.write(slide_path, encoding='UTF-8', xml_declaration=True)
            return

    title = slide_spec.get('title', '')
    section_titles = slide_spec.get('section_titles', []) if purpose in CONTENT_PURPOSES else []
    title = _page_title(title, section_titles, cfg['has_section_title_box'])
    title_filled = False
    if title:
        title_filled = fill_title(root, title, style_pool)

    body_phs = find_body_placeholders(root)
    ph_by_idx = {idx: sp for sp, idx in body_phs if idx is not None}
    ph_list = [sp for sp, _ in body_phs]
    bodies = slide_spec.get("bodies", [])  # 旧格式

    if cfg['has_section_title_box'] and purpose in CONTENT_PURPOSES:
        for idx in (10, 11):
            if idx in ph_by_idx:
                _pin_section_paragraph(ph_by_idx[idx], 11 in ph_by_idx)
        for i, st in enumerate(section_titles[:2]):
            if not st:
                continue
            idx = 10 + i
            sp = ph_by_idx.get(idx)
            if sp is None or not fill_section_title_box(sp, st):
                raise ValueError(f'Z{i+1} 缺少对应占位符 body#{idx}。')

    # ── 维度B: banner(可选) + 正文布局(purpose) ──
    # 横幅总结句: title 下方居中红色加粗18号, 无边框无填充, 1-2行总结本页结论.
    banner_h = 0
    if purpose in CONTENT_PURPOSES:
        banner = slide_spec.get("banner", "")
        if banner:
            margin_x = slide_spec.get('_guide_margin', 548640)
            banner_h = add_banner(root, margin_x, 900000, page_w - 2 * margin_x, banner)

    # cards 卡片页: title + 节标题 + N 张卡片
    if purpose in ("cards", "cards_chart"):
        cards = slide_spec.get("cards", [])
        # cards_chart 固定为上卡片、下图表：压缩卡片区，图表后处理从卡片底部继续布局。
        cards_page_h = _card_page_height(slide_spec, page_w, page_h, banner_h)
        fill_cards(root, cards, "", style_pool,
                   page_w, cards_page_h, banner_h, layout=slide_spec.get("layout", ""),
                   margin_x=slide_spec.get('_guide_margin', 457200))
        tree.write(slide_path, encoding="UTF-8", xml_declaration=True)
        return

    # chart 图表页: 复用 single 样板, 填 title+subtitle+banner;
    # 正文区留空 — 图表+说明文字由 post_process_charts 用 python-pptx 在 pack 后插入
    if purpose == "chart":
        tree.write(slide_path, encoding="UTF-8", xml_declaration=True)
        return

    # flow 流程图页: 复用 single 样板, 流程节点由 fill_flow 用形状绘制
    if purpose == "flow":
        nodes = slide_spec.get("nodes") or slide_spec.get("flow", {}).get("nodes", [])
        fill_flow(root, nodes, slide_spec, page_w, page_h, banner_h, style_pool)
        tree.write(slide_path, encoding="UTF-8", xml_declaration=True)
        return

    if purpose == 'ruled':
        _fill_ruled(root, slide_spec['sections'], style_pool, banner_h, slide_spec.get('_guide_margin', 457200))
    elif purpose in ("single", "dual"):
        content_lists = _body_columns(slide_spec)
        # 正文要点 → title/banner 下方新建大文本框
        page_image = slide_spec.get("image")
        image_position = (page_image.get("position", "") if isinstance(page_image, dict) else "")
        positions = _content_geometry(purpose, page_w, page_h - _comparison_space(slide_spec), banner_h, image_position,
                                      slide_spec.get('_guide_margin', 548640))
        for i, content in enumerate(content_lists):
            if not content or i >= len(positions):
                continue
            x, y, cx, cy = positions[i]
            sp = add_content_textbox(root, x, y, cx, cy, name=f"正文内容{i+1} [D{3 if purpose == 'single' else 4}]")
            fill_body_shape(sp, content, style_pool)
            if image_position in ('left', 'right'):
                _align_image_paragraphs(sp, content, page_image, cx, cy, page_w, slide_spec)
            elif purpose == 'single':
                starts = [j for j, b in enumerate(content) if j and b.get('lvl') == 'h1']
                spare = cy - 91440 - _body_lines(content, cx - 182880) * BODY_LINE
                _space_paragraphs(sp, starts, spare, 900)
    elif purpose in SPECIAL_PURPOSES:
        # cover(封面) / section(章节过渡) / ending(最终封底).
        if purpose == "ending":
            # 封底(两模板通用): 模板不预置文字, 生成时填入封底文本框.
            # 文字优先取大纲 title(已由上方 fill_title 填入 title 占位符);
            # 大纲未给 title → 默认"恳请批评指正!". 样式继承封底版式
            # (如 WRKJ-N layout3 竖排标题 60号居中 / CTUT layout5 竖排标题).
            ending = title or ("谢谢" if template_id == "CTUT" else "恳请批评指正!")
            if not title_filled:
                # 大纲未给 title 或 fill_title 失败(空页无 title 占位符) → 找封底文本框填入(保留版式样式)
                sp = find_title_placeholder(root)
                if sp is None:
                    for ph_sp, idx in body_phs:
                        if idx == 10:
                            sp = ph_sp
                            break
                if sp is None and body_phs:
                    sp = body_phs[0][0]
                if sp is None:
                    tbs = find_textboxes(root)
                    sp = tbs[0] if tbs else None
                if sp is not None:
                    fill_placeholder_keep_style(sp, ending)
                else:
                    # 空页(CTUT slide5 无自身 shape, 仅继承 layout5):
                    # 新建 title 占位符 → 继承封底版式 title 样式(layout5 60号居中), 填入封底文字.
                    sp = _add_title_placeholder(root, ending)
            tree.write(slide_path, encoding="UTF-8", xml_declaration=True)
            return
        # 封面(slide1): body#10 已被 fill_title 填主标题, bodies 填 body#11/12(落款) 及之后
        textboxes = find_textboxes(root)
        # 落款: 优先 footer 字段, 其次 bodies 里 ph_idx==11 或非10的
        footer = slide_spec.get("footer", "")
        if footer:
            foot_idx = cfg["cover_footer_idx"]
            sp_foot = ph_by_idx.get(foot_idx)
            if sp_foot is None and len(ph_list) > 1:
                sp_foot = ph_list[1]
            if sp_foot is None and textboxes:
                sp_foot = textboxes[-1]
            if sp_foot is not None:
                fill_cover_footer(sp_foot, footer)
        for i, body_spec in enumerate(bodies):
            blocks = body_spec.get("blocks", [])
            if not blocks:
                continue
            target_sp = None
            ph_idx = body_spec.get("ph_idx")
            # cover/section 跳过 body#10(已被 title 占用)
            if ph_idx == 10:
                continue
            if ph_idx is not None:
                target_sp = ph_by_idx.get(ph_idx)
            if target_sp is None:
                # 找第一个未被 title 用的 body 占位符(非#10)
                for sp, idx in body_phs:
                    if idx != 10:
                        target_sp = sp
                        break
            if target_sp is None and textboxes:
                target_sp = textboxes[i] if i < len(textboxes) else textboxes[-1]
            if target_sp is None:
                log(f"  ⚠️ 第{i+1}个 body 块无对应占位符, 跳过")
                continue
            fill_body_shape(target_sp, blocks, style_pool)

    tree.write(slide_path, encoding="UTF-8", xml_declaration=True)


# ───────────────────────── 样板页清理 ─────────────────────────

def convert_template_to_presentation(unpacked_dir):
    """potx → pptx 转换: 把 [Content_Types].xml 里 presentation.xml 的
    ContentType 从 template.main+xml 改为 presentation.main+xml.
    potx 默认是模板类型, 不改则 PowerPoint/Keynote 识别为模板, 双击打不开.
    """
    ct_path = unpacked_dir / "[Content_Types].xml"
    ct = ct_path.read_text(encoding="utf-8")
    ct = ct.replace(
        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
    ct_path.write_text(ct, encoding="utf-8")


def strip_notes_master(unpacked_dir):
    """移除 notesMaster 体系 + 模板残留半残 part, 修复 PowerPoint 打开时报"内容已修复".

    根因(经 LibreOffice 重存对比确认): 删除样板页后没有任何 slide 引用 notesSlide,
    但 notesMaster1 仍被 presentation.xml.rels 保留 → "声明了 notesMaster 却无 notesSlide"
    的半残状态. PowerPoint 对此严格报修复; LibreOffice 重存会自动清理它.
    本函数直接借鉴该清理: 删除 notesMaster + 它独占引用的 theme2 + 模板残留 tableStyles.
    slideMasters/layout 体系不受影响(由 slide rels 引用, 不经 notesMaster).

    删除项:
    - ppt/notesMasters/notesMaster1.xml (+ _rels) — 半残 notesMaster
    - ppt/theme/theme2.xml — 仅被 notesMaster 引用, 随之删除
    - ppt/notesSlides/ 目录(若有残留) — 由 prune 兜底, 此处再保险
    以及从 presentation.xml.rels / notesMasterIdLst / [Content_Types] 移除对应引用.
    """
    root = Path(unpacked_dir)
    # 1. presentation.xml.rels: 删 notesMaster / viewProps / tableStyles 关系
    pres_rels_path = root / "ppt" / "_rels" / "presentation.xml.rels"
    if pres_rels_path.exists():
        pr = pres_rels_path.read_text(encoding="utf-8")
        for rel_type in ("notesMaster", "viewProps", "tableStyles"):
            pr = re.sub(
                rf'\s*<Relationship[^>]*Type="[^"]*{rel_type}"[^>]*/>', "", pr)
        pres_rels_path.write_text(pr, encoding="utf-8")
    # 2. presentation.xml: 删 notesMasterIdLst 段
    pres_path = root / "ppt" / "presentation.xml"
    if pres_path.exists():
        pc = pres_path.read_text(encoding="utf-8")
        pc_new = re.sub(r'<p:notesMasterIdLst>.*?</p:notesMasterIdLst>',
                        "", pc, count=1, flags=re.DOTALL)
        pc_new = re.sub(r'<p:notesMasterIdLst\s*/>', "", pc_new)
        if pc_new != pc:
            pres_path.write_text(pc_new, encoding="utf-8")
    # 3. 分析 theme2 是否被 notesMaster 独占(确认无其他引用者才删)
    rels_files = list((root / "ppt").rglob("*.rels"))
    theme2_users = []
    for rf in rels_files:
        txt = rf.read_text(encoding="utf-8")
        if 'Target="../theme/theme2.xml"' in txt or 'Target="theme/theme2.xml"' in txt:
            owner = str(rf).replace("/_rels", "").replace(".rels", "")
            theme2_users.append(owner)
    # 4. 删除 part 文件
    to_delete = [
        "ppt/notesMasters",                       # 整个目录(含 notesMaster1.xml + _rels)
        "ppt/notesSlides",                        # 残留 notesSlide 保险删除
        "ppt/tableStyles.xml",                    # 空表样式(LibreOffice 也删)
        "ppt/viewProps.xml",                      # 视图属性(LibreOffice 重存也删, 非必需)
    ]
    if all("notesMaster" in u or "notesSlide" in u for u in theme2_users) or not theme2_users:
        to_delete.append("ppt/theme/theme2.xml")
    deleted = []
    for relp in to_delete:
        p = root / relp
        if p.is_dir():
            shutil.rmtree(p)
            deleted.append(relp + "/")
        elif p.exists():
            p.unlink()
            deleted.append(relp)
    # 5. [Content_Types].xml: 删对应 Override
    ct_path = root / "[Content_Types].xml"
    ct = ct_path.read_text(encoding="utf-8")
    for relp in deleted:
        if relp.endswith("/"):
            # 目录: 扫描可能的文件
            for name in ("notesMaster1.xml", "notesSlide1.xml", "notesSlide2.xml"):
                ptn = "/" + relp + name
                ct = re.sub(rf'\s*<Override PartName="{re.escape(ptn)}"[^>]*/>', "", ct)
        else:
            ct = re.sub(
                rf'\s*<Override PartName="/{re.escape(relp)}"[^>]*/>', "", ct)
    ct_path.write_text(ct, encoding="utf-8")


def compress_template_media(unpacked_dir, threshold_kb=2048, target_dpi=160, jpg_quality=88):
    """压缩模板中大尺寸 PNG 背景/图片, 减小生成的 pptx 体积.
    扫描 ppt/media 下 >threshold_kb 的 PNG, 若为 RGB(无透明通道):
      - 按 pptx 整页显示尺寸 × target_dpi 重采样, 转 JPG 替换原 PNG
      - 更新所有 .rels 引用路径 + Content_Types 加 jpg 默认类型
    RGBA(带透明)图跳过. 保证清晰度: 160DPI 对整页背景足够锐利.
    """
    try:
        from PIL import Image
    except ImportError:
        log("⚠️ Pillow 未安装, 跳过模板大图压缩(模板已预压缩则无影响)")
        return
    media_dir = Path(unpacked_dir) / "ppt" / "media"
    if not media_dir.is_dir():
        return
    max_w_px = int(13.34 * target_dpi)
    max_h_px = int(7.5 * target_dpi)
    compressed = []

    def update_refs(old_name, new_name):
        for rels_path in Path(unpacked_dir).rglob("*.rels"):
            txt = rels_path.read_text(encoding="utf-8")
            if old_name in txt:
                txt = txt.replace(f'Target="../media/{old_name}"', f'Target="../media/{new_name}"')
                txt = txt.replace(f'Target="media/{old_name}"', f'Target="media/{new_name}"')
                rels_path.write_text(txt, encoding="utf-8")

    def update_content_types():
        ct_path = Path(unpacked_dir) / "[Content_Types].xml"
        txt = ct_path.read_text(encoding="utf-8")
        if 'Extension="jpg"' not in txt and 'Extension="jpeg"' not in txt:
            txt = txt.replace("<Default ", '<Default Extension="jpeg" ContentType="image/jpeg"/><Default ', 1)
            ct_path.write_text(txt, encoding="utf-8")

    for img_path in sorted(media_dir.glob("*.png")):
        try:
            sz_kb = img_path.stat().st_size / 1024
            if sz_kb < threshold_kb:
                continue
            im = Image.open(img_path)
            if im.mode == "RGBA":
                continue
            w, h = im.size
            scale = min(1.0, max_w_px / w, max_h_px / h) if (w > max_w_px or h > max_h_px) else 1.0
            if scale < 1.0:
                im = im.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
            if im.mode != "RGB":
                im = im.convert("RGB")
            new_name = img_path.stem + ".jpeg"
            new_path = img_path.with_name(new_name)
            im.save(new_path, "JPEG", quality=jpg_quality, optimize=True)
            old_kb = sz_kb
            new_kb = new_path.stat().st_size / 1024
            update_refs(img_path.name, new_name)
            img_path.unlink()
            compressed.append(f"{img_path.name}({old_kb:.0f}KB->{new_kb:.0f}KB,{im.size[0]}x{im.size[1]})")
        except Exception as e:
            log(f"   compress {img_path.name} fail: {e}")
    if compressed:
        update_content_types()
        log(f"compress_template_media: {', '.join(compressed)}")


def remove_slide_files(unpacked_dir, slide_files):
    """删除指定 slide 文件 + rels, 并从 sldIdLst/ContentTypes/presentation.rels 移除引用."""
    slides_dir = unpacked_dir / "ppt" / "slides"
    rels_dir = slides_dir / "_rels"
    keep = set(slide_files)
    # presentation.xml: 重写 sldIdLst, 只保留 keep 中的
    pres_path = unpacked_dir / "ppt" / "presentation.xml"
    pc = pres_path.read_text(encoding="utf-8")
    # 取 sldIdLst 内所有 sldId, 对照 rels 找 target slide
    pres_rels_path = unpacked_dir / "ppt" / "_rels" / "presentation.xml.rels"
    pr = pres_rels_path.read_text(encoding="utf-8")
    rid_to_target = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="slides/(slide\d+\.xml)"', pr))
    sldids = re.findall(r'<p:sldId[^>]*/>', pc)
    kept_sldids = []
    for sid_el in sldids:
        rid = re.search(r'r:id="(rId\d+)"', sid_el).group(1)
        tgt = rid_to_target.get(rid)
        if tgt in keep:
            kept_sldids.append(sid_el)
    new_lst = "<p:sldIdLst>" + "".join(kept_sldids) + "</p:sldIdLst>"
    pc = re.sub(r'<p:sldIdLst>.*?</p:sldIdLst>', new_lst, pc, count=1, flags=re.DOTALL)
    if "<p:sldIdLst>" not in pc:
        pc = re.sub(r'<p:sldIdLst/>', new_lst, pc, count=1)
    pres_path.write_text(pc, encoding="utf-8")
    # 删除非 keep 的 slide 文件 + rels + ContentTypes override
    ct_path = unpacked_dir / "[Content_Types].xml"
    ct = ct_path.read_text(encoding="utf-8")
    removed_slides = []
    for sf in Path(slides_dir).glob("slide*.xml"):
        if sf.name not in keep:
            removed_slides.append(sf.name)
            sf.unlink()
            rf = rels_dir / f"{sf.name}.rels"
            if rf.exists():
                rf.unlink()
            ct = re.sub(rf'\s*<Override PartName="/ppt/slides/{sf.name}"[^>]*/>', "", ct)
    ct_path.write_text(ct, encoding="utf-8")
    # 清理 presentation.xml.rels 中指向已删 slide 的孤立关系
    # (不清理会导致 PowerPoint 打开时找不到文件而报错)
    if removed_slides:
        pr_new = pr
        for sname in removed_slides:
            pr_new = re.sub(
                r'\s*<Relationship[^>]*Target="slides/' + re.escape(sname) + r'"[^>]*/>',
                "", pr_new)
        pres_rels_path.write_text(pr_new, encoding="utf-8")


def prune_orphan_parts(unpack_dir):
    """可达性清理: 从 _rels/.rels 出发遍历关系图, 删除不可达孤儿 part 及其 rels + Content_Types Override.

    修复 PowerPoint 打开时报"内容已修复"的根因: 删除样板页后遗留的 notesSlide 残留,
    其 rels 仍指向已删 slide → broken relationship; 顺带清理无人引用的 themeOverride 等.
    比"定向删除 notesSlide"更稳健: 任何删除样板页产生的孤儿都会被清掉.
    """
    root = Path(unpack_dir)
    all_files = [f.relative_to(root).as_posix() for f in root.rglob("*") if f.is_file()]
    all_set = set(all_files)
    P_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"

    def resolve(base_dir, target):
        if target.startswith("/"):
            return target.lstrip("/")
        combined = (base_dir + "/" + target) if base_dir else target
        stack = []
        for x in combined.split("/"):
            if x in ("", "."):
                continue
            if x == "..":
                if stack:
                    stack.pop()
            else:
                stack.append(x)
        return "/".join(stack)

    def part_rels(part):
        idx = part.rfind("/")
        d = part[:idx] if idx != -1 else ""
        name = part[idx + 1:]
        return (d + "/_rels/" if d else "_rels/") + name + ".rels"

    reachable_parts = set()
    reachable_rels = set()
    rels_queue = ["_rels/.rels"]
    while rels_queue:
        relf = rels_queue.pop()
        if relf in reachable_rels:
            continue
        reachable_rels.add(relf)
        try:
            rt = ET.parse(str(root / relf)).getroot()
        except Exception:
            continue
        # base_dir 用于解析该 rels 文件里 Target 的相对路径
        if relf == "_rels/.rels":
            base_dir = ""
        else:
            owner = relf.replace("/_rels/", "/")[:-5]  # 去掉 .rels 后缀
            base_dir = owner.rsplit("/", 1)[0] if "/" in owner else ""
        for rel in rt.findall(f"{P_REL}Relationship"):
            if rel.get("TargetMode") == "External":
                continue
            full = resolve(base_dir, rel.get("Target", ""))
            if full not in all_set or full in reachable_parts:
                continue
            reachable_parts.add(full)
            pr = part_rels(full)
            if pr in all_set and pr not in reachable_rels:
                rels_queue.append(pr)

    keep = reachable_parts | reachable_rels | {"[Content_Types].xml", "_rels/.rels"}
    ct_path = root / "[Content_Types].xml"
    ct = ct_path.read_text(encoding="utf-8")
    for p in all_files:
        if p in keep:
            continue
        (root / p).unlink()
        if not p.endswith(".rels"):
            ct = re.sub(rf'\s*<Override PartName="{re.escape("/" + p)}"[^>]*/>', "", ct)
    ct_path.write_text(ct, encoding="utf-8")


# ───────────────────────── 图表后处理 (python-pptx) ─────────────────────────


def _normalize_axis_ids(chart):
    """Use small positive IDs for Office and readers with signed 32-bit limits."""
    from pptx.oxml.ns import qn
    root = chart._chartSpace
    identifiers = {}
    for tag in ('c:axId', 'c:crossAx'):
        for node in root.iter(qn(tag)):
            previous = int(node.get('val'))
            current = identifiers.setdefault(previous, len(identifiers) + 1)
            node.set('val', str(current))
    problem = chart_axis_error(root)
    if problem:
        raise ValueError(problem)


def _hide_chart_axis(ax):
    """彻底隐藏图表轴：删除轴标签/刻度/轴线，避免组合图出现两套可见坐标轴。

    单独设置 <c:delete val="1"/> 在 LibreOffice 规范化后可能仍保留顶部分类轴或右侧数值轴
    的可见痕迹，因此同时关闭 tickLblPos、major/minorTickMark，并将 spPr 轴线设为 noFill。
    """
    from pptx.oxml.ns import qn
    from lxml import etree
    delete_el = ax.find(qn('c:delete'))
    if delete_el is None:
        delete_el = etree.Element(qn('c:delete'))
        ax.insert_element_before(delete_el, 'c:axPos')
    delete_el.set('val', '1')
    for tag, val in ((qn('c:tickLblPos'), 'none'),
                     (qn('c:majorTickMark'), 'none'),
                     (qn('c:minorTickMark'), 'none')):
        el = ax.find(tag)
        if el is None:
            el = etree.SubElement(ax, tag)
        el.set('val', val)
    spPr = ax.find(qn('c:spPr'))
    if spPr is None:
        spPr = etree.SubElement(ax, qn('c:spPr'))
    # 清除原有线条/填充设置，写入 noFill 轴线
    for child in list(spPr):
        if child.tag in (qn('a:ln'), qn('a:solidFill'), qn('a:noFill')):
            spPr.remove(child)
    ln = etree.SubElement(spPr, qn('a:ln'))
    etree.SubElement(ln, qn('a:noFill'))


def _conv_series_to_line_on_secondary(chart, line_idx, show_right_axis=True, number_format="0.0"):
    """把柱状图第 line_idx 系列转为折线 + 次坐标轴(实现"柱状+折线"组合图)."""
    from pptx.oxml.ns import qn
    from lxml import etree
    from copy import deepcopy
    chartSpace = chart._chartSpace
    chart_el = chartSpace.find(qn('c:chart'))
    plotArea = chart_el.find(qn('c:plotArea')) if chart_el is not None else None
    if plotArea is None:
        return
    barChart = plotArea.find(qn('c:barChart'))
    if barChart is None:
        return
    sers = barChart.findall(qn('c:ser'))
    if line_idx >= len(sers):
        return
    target_ser = sers[line_idx]
    barChart.remove(target_ser)
    bar_axids = barChart.findall(qn('c:axId'))
    cat_axid = bar_axids[0].get('val') if len(bar_axids) > 0 else None
    existing_ids = []
    for ax in plotArea:
        for axid_el in ax.findall(qn('c:axId')):
            try: existing_ids.append(int(axid_el.get('val')))
            except (TypeError, ValueError): pass
    sec_val_axid = str(max(existing_ids) + 100) if existing_ids else "111111"
    line_xml = f'''<c:lineChart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:grouping val="standard"/>
  <c:varyColors val="0"/>
  <c:ser/>
  <c:smooth val="0"/>
  <c:axId val="{cat_axid}"/>
  <c:axId val="{sec_val_axid}"/>
</c:lineChart>'''
    line_el = etree.fromstring(line_xml)
    empty_ser = line_el.find(qn('c:ser'))
    line_el.replace(empty_ser, target_ser)
    bar_idx = list(plotArea).index(barChart)
    plotArea.insert(bar_idx + 1, line_el)
    val_axes = plotArea.findall(qn('c:valAx'))
    primary_valax = val_axes[0] if val_axes else None
    if primary_valax is not None:
        sec_valax = deepcopy(primary_valax)
        sec_valax.find(qn('c:axPos')).set('val', 'r')
        sec_axid_el = sec_valax.find(qn('c:axId'))
        sec_axid_el.set('val', sec_val_axid)
        scaling = sec_valax.find(qn('c:scaling'))
        if scaling is not None:
            for child in list(scaling):
                if child.tag in (qn('c:max'), qn('c:min')):
                    scaling.remove(child)
        crosses = sec_valax.find(qn('c:crosses'))
        if crosses is None:
            crosses = etree.SubElement(sec_valax, qn('c:crosses'))
        crosses.set('val', 'max')
        tick_pos = sec_valax.find(qn('c:tickLblPos'))
        if tick_pos is None:
            tick_pos = etree.SubElement(sec_valax, qn('c:tickLblPos'))
        tick_pos.set('val', 'nextTo' if show_right_axis else 'none')
        num_fmt = sec_valax.find(qn('c:numFmt'))
        if num_fmt is None:
            num_fmt = etree.SubElement(sec_valax, qn('c:numFmt'))
        num_fmt.set('formatCode', str(number_format))
        num_fmt.set('sourceLinked', '0')
        del_el = sec_valax.find(qn('c:delete'))
        if del_el is None:
            del_el = etree.SubElement(sec_valax, qn('c:delete'))
        del_el.set('val', '0' if show_right_axis else '1')
        if not show_right_axis:
            _hide_chart_axis(sec_valax)
        primary_valax.addnext(sec_valax)


def _chart_type_from_spec(ctype, XL_CHART_TYPE):
    """把 outline 的 chart.type 映射为 python-pptx 图表类型。

    原则：skill 只框定电信风格与稳定渲染，不把所有数据强行做成组合图。
    combo 双轴 XML 属实验能力，默认不启用，避免版式/轴关系混乱。
    """
    ctype = (ctype or "column").lower().replace("-", "_")
    mapping = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "clustered_column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
        "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
        "column_100": XL_CHART_TYPE.COLUMN_STACKED_100,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "clustered_bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
        "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
        "bar_100": XL_CHART_TYPE.BAR_STACKED_100,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "line_plain": XL_CHART_TYPE.LINE,
        "area": XL_CHART_TYPE.AREA,
        "area_stacked": XL_CHART_TYPE.AREA_STACKED,
        "pie": XL_CHART_TYPE.PIE,
        "doughnut": XL_CHART_TYPE.DOUGHNUT,
        "radar": XL_CHART_TYPE.RADAR_MARKERS,
        "scatter": XL_CHART_TYPE.XY_SCATTER,
        "bubble": XL_CHART_TYPE.BUBBLE,
        # The secondary-axis conversion runs after styling.
        "combo": XL_CHART_TYPE.COLUMN_CLUSTERED,
    }
    return mapping.get(ctype, XL_CHART_TYPE.COLUMN_CLUSTERED)


def _apply_chart_style(chart, plot, ctype, n_series, RGBColor, Pt, XL_LEGEND_POSITION, spec=None):
    """Style native charts without flattening data, axes or series."""
    from pptx.enum.chart import XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
    from pptx.oxml.ns import qn
    from lxml import etree

    spec = spec or {}
    ctype = ctype.lower().replace('-', '_')
    circular = ctype in ('pie', 'doughnut')
    categories = spec.get('categories') or []
    dense = len(categories) >= 12
    direct = (n_series == 1 and 2 <= len(categories) <= 10 and
              ctype in ('column', 'bar', 'clustered_column', 'clustered_bar', 'line', 'line_plain')
              and spec.get('data_labels', True))
    ink = RGBColor.from_string(CTUT_COLORS['ink'])
    muted = RGBColor.from_string(CTUT_COLORS['muted'])
    grid = RGBColor.from_string(CTUT_COLORS['line'])
    chart.font.name = '微软雅黑'
    chart.font.size = Pt(11)
    chart.font.color.rgb = ink
    if not circular:
        for axis in (chart.category_axis, chart.value_axis):
            axis.tick_labels.font.size = Pt(10 if dense else 11)
            axis.tick_labels.font.name = '微软雅黑'
            axis.tick_labels.font.color.rgb = muted
            axis.major_tick_mark = XL_TICK_MARK.NONE
            axis.minor_tick_mark = XL_TICK_MARK.NONE
            axis.format.line.fill.background()
        chart.value_axis.has_major_gridlines = not direct
        if ctype in ('scatter', 'bubble'):
            values = [v for series in spec['series'] for v in series['values']]
            spread = max(values) - min(values)
            if spread and min(values) > spread:
                scale = 10 ** math.floor(math.log10(spread)) / 2
                chart.value_axis.minimum_scale = math.floor((min(values) - spread * .15) / scale) * scale
                chart.value_axis.maximum_scale = math.ceil((max(values) + spread * .15) / scale) * scale
            if ctype == 'bubble':
                plot.bubble_scale = 55
        if direct:
            from pptx.enum.chart import XL_TICK_LABEL_POSITION
            chart.value_axis.tick_label_position = XL_TICK_LABEL_POSITION.NONE
            values = spec['series'][0]['values']
            if min(values) >= 0 and max(values) > 0:
                chart.value_axis.minimum_scale = 0
                chart.value_axis.maximum_scale = max(values) * 1.19
            chart.category_axis.format.line.color.rgb = grid
            chart.category_axis.format.line.width = Pt(.8)
            chart.category_axis.tick_labels.font.size = Pt(12 if len(categories) <= 6 else 10)
        else:
            rules = chart.value_axis.major_gridlines.format.line
            rules.color.rgb = grid
            rules.width = Pt(.6)
        if dense and ctype not in ('scatter', 'bubble', 'radar'):
            for axis in chart._chartSpace.iter(qn('c:catAx')):
                body = axis.find('./' + qn('c:txPr') + '/' + qn('a:bodyPr'))
                if body is not None and 'bar' not in ctype:
                    body.set('rot', str(-60 * 60000))
                skip = axis.find(qn('c:tickLblSkip'))
                if skip is None:
                    skip = etree.Element(qn('c:tickLblSkip'))
                    axis.insert_element_before(skip, 'c:tickMarkSkip', 'c:noMultiLvlLbl', 'c:extLst')
                skip.set('val', '1')
    if hasattr(plot, 'gap_width'):
        plot.gap_width = 55 if dense else (125 if len(categories) <= 4 else 80)
    show_labels = spec.get('data_labels', direct or spec.get('percent', circular))
    if ctype not in ('radar', 'scatter', 'bubble'):
        plot.has_data_labels = bool(show_labels)
        if show_labels:
            labels = plot.data_labels
            labels.font.size = Pt(13 if direct and len(categories) <= 6 else (9 if dense else 11))
            labels.font.name = '微软雅黑'
            stacked = 'stacked' in ctype or ctype.endswith('_100')
            labels.font.color.rgb = RGBColor(255, 255, 255) if circular or stacked else ink
            labels.font.bold = circular or stacked or direct
            # PowerPoint repairs doughnut charts with an explicit c:dLblPos.
            if ctype == 'pie' or stacked:
                labels.position = XL_LABEL_POSITION.CENTER
            elif ctype in ('line', 'line_plain'):
                labels.position = XL_LABEL_POSITION.ABOVE
            elif direct:
                labels.position = XL_LABEL_POSITION.OUTSIDE_END
            labels.show_percentage = circular and bool(spec.get('percent'))
            labels.show_value = not labels.show_percentage
            if spec.get('percent') and circular:
                labels.number_format = '0%'
            elif spec.get('number_format'):
                labels.number_format = str(spec['number_format'])

    combo_line = spec.get('line_series_idx', n_series - 1) if ctype == 'combo' and (
        spec.get('experimental_combo') or spec.get('secondary_axis')) else None
    for index, series in enumerate(plot.series):
        color = CHART_COLORS[index % len(CHART_COLORS)]
        if spec.get('_panel') == 1 and n_series == 1:
            color = CTUT_COLORS['ochre'] if 'line' in ctype else CTUT_COLORS['gold']
        if index == 1 and ('stacked' in ctype or ctype.endswith('_100') or ctype in ('line', 'radar')):
            color = CTUT_COLORS['ochre']
        if combo_line is not None:
            color = TELECOM_RED if index == combo_line else CTUT_COLORS['comparison']
        if ctype == 'area' and n_series == 1:
            color = CTUT_COLORS['comparison']
        rgb = RGBColor.from_string(color)
        if circular:
            palette = [TELECOM_RED, CTUT_COLORS['ochre'], CTUT_COLORS['muted'],
                       CTUT_COLORS['clay'], CTUT_COLORS['ink'], CTUT_COLORS['telecom_red_dark']]
            for i, point in enumerate(series.points):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = RGBColor.from_string(palette[i % len(palette)])
                point.format.line.color.rgb = RGBColor(255, 255, 255)
                point.format.line.width = Pt(1.5)
            continue
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = rgb
        if ctype in ('line', 'line_plain', 'radar') or index == combo_line:
            series.format.line.color.rgb = rgb
            series.format.line.width = Pt(2.25)
        else:
            series.format.line.fill.background()
        if ctype in ('line', 'scatter'):
            marker = series.marker
            marker.style = XL_MARKER_STYLE.CIRCLE
            marker.size = 5 if dense else 7
            marker.format.fill.solid()
            marker.format.fill.fore_color.rgb = rgb
            marker.format.line.color.rgb = RGBColor(255, 255, 255)
        if ctype in ('line', 'line_plain'):
            series.smooth = False
        if ctype == 'radar':
            # python-pptx can emit the line-only smooth setting on radar series.
            smooth = series._ser.find(qn('c:smooth'))
            if smooth is not None:
                series._ser.remove(smooth)

    chart.has_legend = bool(spec.get('legend', n_series > 1 or circular))
    if chart.has_legend:
        chart.legend.font.size = Pt(11)
        chart.legend.font.name = '微软雅黑'
        chart.legend.font.color.rgb = ink
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False


def _chart_number_format(spec):
    """Choose one chart-wide format; mixed per-series formats are unstable in LibreOffice."""
    if spec.get("number_format"):
        return str(spec["number_format"])
    formats = [str(s["number_format"]) for s in spec.get("series", []) if s.get("number_format")]
    return formats[0] if formats and all(f == formats[0] for f in formats) else "0.0"


def _shape_chart(slide, spec, left, top, width, height, RGBColor, Pt, Emu):
    """Render non-native, data-driven business charts as editable DrawingML shapes."""
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    ctype = str(spec.get("requested_type") or spec.get("type") or "").lower().replace("-", "_")
    if ctype not in {"waterfall", "funnel", "gauge", "heatmap", "treemap", "pareto", "bullet"}:
        return False
    cats = [str(v) for v in spec.get("categories", [])]
    series = spec.get("series", [])
    values = [float(v) for v in (series[0]['values'] if series else spec.get('values', []))]

    def color(key):
        return RGBColor.from_string(CTUT_COLORS[key])

    ink, muted, red, ochre, white = map(color, ('ink', 'muted', 'telecom_red', 'ochre', 'white'))
    rule, surface = color('line'), color('surface')

    def label(text, x, y, w, h, size=12, bold=False, fill=ink, align=PP_ALIGN.CENTER):
        box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        box.name = 'Chart label'
        frame = box.text_frame
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = frame.paragraphs[0]
        p.text = str(text)
        p.alignment = align
        p.font.name = '微软雅黑'
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = fill

    def shape(name, x, y, w, h, fill, kind=MSO_SHAPE.RECTANGLE):
        obj = slide.shapes.add_shape(kind, Emu(x), Emu(y), Emu(max(1, w)), Emu(max(1, h)))
        obj.name = name
        obj.fill.solid()
        obj.fill.fore_color.rgb = fill
        obj.line.fill.background()
        obj.shadow.inherit = False
        return obj

    def stroke(name, start, end, fill=rule, weight=1):
        obj = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(start[0]), Emu(start[1]),
                                         Emu(end[0]), Emu(end[1]))
        obj.name = name
        obj.line.color.rgb = fill
        obj.line.width = Pt(weight)
        obj.shadow.inherit = False

    if spec.get('title'):
        label(spec['title'], left, top, width, 280000, 14, True)
        top += 390000
        height -= 390000
    compact = height < 2500000
    text_size = 10 if compact or len(cats) > 12 else 12
    if ctype == 'waterfall':
        intervals = []
        running = 0
        totals = set(spec.get('total_indices', []))
        for i, value in enumerate(values):
            is_final = i == len(values) - 1 and i < len(cats) and any(
                word in cats[i].lower() for word in ('total', '合计', '期末'))
            total = i in totals or is_final
            start = 0 if total else running
            running = start + value
            intervals.append((start, running, value, total))
        low = min([0] + [min(a, b) for a, b, _, _ in intervals])
        high = max([0] + [max(a, b) for a, b, _, _ in intervals])
        step = width / len(intervals)
        unit = (height - 700000) / (high - low or 1)
        zero = top + 310000 + high * unit
        stroke('Waterfall baseline', (left, zero), (left + width, zero))
        for i, (a, b, value, total) in enumerate(intervals):
            x = left + step * i
            y = zero - max(a, b) * unit
            fill = ink if total else ochre if value >= 0 else red
            if i < len(intervals) - 1:
                level = zero - b * unit
                stroke('Waterfall bridge', (x + step * .81, level), (x + step * 1.19, level))
            shape('Waterfall bar', x + step * .18, y, step * .64, abs(b - a) * unit, fill)
            label(f'{value:g}', x, y - 285000, step, 255000, text_size, True, fill)
            label(cats[i], x, top + height - 340000, step, 300000, text_size, fill=muted)
        return True

    if ctype == 'funnel':
        maximum = max(values) or 1
        step = height / len(values)
        for i, value in enumerate(values):
            y = top + i * step
            w = width * .57 * value / maximum
            label(cats[i], left, y, width * .22, step, text_size, True, ink, PP_ALIGN.LEFT)
            shape('Funnel stage', left + width * .52 - w / 2, y + step * .18,
                  w, step * .64, red if i == len(values) - 1 else ochre)
            label(f'{value:g}', left + width * .84, y, width * .16, step, text_size + 2,
                  True, ink, PP_ALIGN.RIGHT)
        return True

    if ctype == 'gauge':
        value = float(spec.get('value', values[0] if values else 0))
        low, high = float(spec.get('min', 0)), float(spec.get('max', 100))
        target = spec.get('target')
        rows = [(spec.get('value_label') or '实际值', value, red)]
        if target is not None:
            rows.append((spec.get('target_label') or '参照值', float(target), ochre))
        for index, (name, number, fill) in enumerate(rows):
            y = top + height * (.08 + index * .33)
            label(name, left, y, width * .72, height * .12, 14, True, ink, PP_ALIGN.LEFT)
            label(f'{number:g}', left + width * .72, y, width * .28, height * .12, 18, True, fill, PP_ALIGN.RIGHT)
            ratio = (number - low) / (high - low)
            shape('比较标尺', left, y + height * .15, width, height * .085, surface)
            if ratio > 0:
                shape('比较数值', left, y + height * .15, width * ratio, height * .085, fill)
        if target is not None:
            delta = value - float(target)
            unit = spec.get('difference_unit', '')
            stroke('差值分隔线', (left, top + height * .76), (left + width, top + height * .76))
            label('差值', left, top + height * .8, width * .28, height * .18, 14, True, ink, PP_ALIGN.LEFT)
            label(f'{delta:+g}{unit}', left + width * .28, top + height * .8, width * .72,
                  height * .18, 19, True, red, PP_ALIGN.RIGHT)
        return True

    if ctype == 'heatmap':
        matrix = [row['values'] for row in series]
        low = min(map(min, matrix))
        high = max(map(max, matrix))
        header, margin = min(height * .16, 400000), width * .17
        cw, rh = (width - margin) / len(cats), (height - header) / len(matrix)
        for i, name in enumerate(cats):
            label(name, left + margin + i * cw, top, cw, header, text_size, fill=muted)
        for i, row in enumerate(matrix):
            y = top + header + i * rh
            label(series[i].get('name', i + 1), left, y, margin * .9, rh, text_size, True, ink, PP_ALIGN.LEFT)
            for j, value in enumerate(row):
                x = left + margin + j * cw
                band = round((value - low) / (high - low or 1) * (len(HEAT_COLORS) - 1))
                shape('Heatmap cell', x, y, cw - 26000, rh - 26000, RGBColor.from_string(HEAT_COLORS[band]))
                label(f'{value:g}', x, y, cw, rh, text_size + 1, True, white if band >= 3 else ink)
        return True

    if ctype == 'treemap':
        remaining = sum(values)
        x, y, available_w, available_h = left, top, width, height
        for rank, i in enumerate(sorted(range(len(values)), key=values.__getitem__, reverse=True)):
            value = values[i]
            if value <= 0:
                continue
            fraction = value / remaining
            w, h = available_w, available_h
            if w >= h:
                w *= fraction
            else:
                h *= fraction
            fill = RGBColor.from_string(CHART_COLORS[rank % len(CHART_COLORS)])
            shape('Treemap tile', x, y, w - 32000, h - 32000, fill)
            if w > 360000 and h > 380000:
                label(f'{cats[i]}\n{value:g}', x, y, w - 32000, h - 32000,
                      text_size + 1, True, ink if fill == color('gold') else white)
            if available_w >= available_h:
                x += w
                available_w -= w
            else:
                y += h
                available_h -= h
            remaining -= value
        return True

    if ctype == 'pareto':
        maximum, total = max(values) or 1, sum(values) or 1
        step, base, plot_h = width / len(values), top + height - 370000, height - 700000
        cumulative, previous = 0, None
        stroke('Pareto baseline', (left, base), (left + width, base))
        for i, index in enumerate(sorted(range(len(values)), key=values.__getitem__, reverse=True)):
            value = values[index]
            x, h = left + i * step, value / maximum * plot_h
            shape('Pareto bar', x + step * .19, base - h, step * .62, h, color('comparison'))
            cumulative += value
            point = (x + step / 2, base - cumulative / total * plot_h)
            if previous is not None:
                stroke('Pareto cumulative line', previous, point, red, 2)
            previous = point
            shape('Pareto point', point[0] - 36000, point[1] - 36000, 72000, 72000, red, MSO_SHAPE.OVAL)
            label(f'{cumulative / total:.0%}', x, point[1] - 295000, step, 225000, text_size, True, red)
            label(cats[index], x, base + 30000, step, 300000, text_size, fill=muted)
        return True

    # Bullet rows share a scale. Actual quantities and goals are both legible.
    rows = [(row.get('name', ''), float(row['values'][0]), float(row.get('target', spec.get('target', 0))))
            for row in series]
    minimum = float(spec.get('min', 0))
    maximum = max([float(spec.get('max', minimum)), minimum + 1] + [max(v, t) for _, v, t in rows])
    step = height / len(rows)
    origin, length = left + width * .18, width * .58
    for i, (name, actual, target) in enumerate(rows):
        y = top + i * step
        mid = y + step / 2
        scale = length / (maximum - minimum)
        thickness = min(360000, step * .5)
        label(name, left, y, width * .17, step, text_size, True, ink, PP_ALIGN.LEFT)
        shape('Bullet range', origin, mid - thickness / 2, length, thickness, surface)
        shape('Bullet actual', origin, mid - thickness / 4, (actual - minimum) * scale, thickness / 2, ochre)
        x = origin + (target - minimum) * scale
        stroke('Bullet target', (x, mid - thickness * .65), (x, mid + thickness * .65), red, 2.5)
        label(f'{actual:g} / {target:g}', left + width * .78, y, width * .22, step, text_size, True, ink, PP_ALIGN.RIGHT)
    return True


def _chart_jobs(chart_pages, page_w, page_h):
    for index, spec in chart_pages:
        banner_h = _banner_height(spec.get('banner'))
        if spec.get('purpose') == 'cards':
            cards = spec['cards']
            slots = _card_slots(cards, spec.get('layout', ''), page_w, page_h, banner_h,
                                spec.get('_guide_margin', 457200))
            for j, (card, slot) in enumerate(zip(cards, slots)):
                chart = dict(card['chart'])
                chart['_panel'] = j
                yield index, spec, chart, slot.chart_box
        else:
            y, width, plot_height = _chart_geometry(spec, page_w, page_h, banner_h)
            yield index, spec, spec['chart'], (spec.get('_guide_margin', 548640), y, width, plot_height)


def _draw_chart(slide, ch, chart_box):
    try:
        from pptx.chart.data import CategoryChartData, XyChartData, BubbleChartData
        from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
        from pptx.util import Emu, Pt
        from pptx.dml.color import RGBColor
    except ImportError as exc:
        raise ValueError('绘制图表需要 python-pptx。') from exc
    chart_x, chart_y, chart_cx, chart_cy = chart_box
    if chart_cy < DENSITY_RULES['cards_chart']['min_chart_height_emu']:
        raise ValueError('图表高度不足')
    # Unsupported OOXML chart families are rendered as editable, data-driven shapes.
    if _shape_chart(slide, ch, chart_x, chart_y, chart_cx, chart_cy,
                    RGBColor, Pt, Emu):
        return
    # 根据 outline 指定的 chart.type 插入图表；默认不再强制组合图。
    ctype = ch.get("type", "column")
    ctype_key = (ctype or "column").lower().replace("-", "_")
    if ctype_key == "scatter":
        cd = XyChartData()
        for s in ch.get("series", []):
            ser = cd.add_series(s.get("name", ""))
            for x, y in zip(s.get("x_values", ch.get("categories", [])), s.get("values", [])):
                ser.add_data_point(x, y)
    elif ctype_key == "bubble":
        cd = BubbleChartData()
        for s in ch.get("series", []):
            ser = cd.add_series(s.get("name", ""))
            for x, y, size in zip(s.get("x_values", ch.get("categories", [])),
                                  s.get("values", []), s.get("sizes", [])):
                ser.add_data_point(x, y, size)
    else:
        cd = CategoryChartData()
        cd.categories = ch.get("categories", [])
        for s in ch.get("series", []):
            cd.add_series(s.get("name", ""), s.get("values", []))
    chart_type = _chart_type_from_spec(ctype_key, XL_CHART_TYPE)
    gf = slide.shapes.add_chart(
        chart_type,
        Emu(chart_x), Emu(chart_y), Emu(chart_cx), Emu(chart_cy), cd)
    if '_panel' in ch:
        gf.name = f"原生图表{ch['_panel'] + 1} [D]"
    chart = gf.chart
    if ch.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = ch["title"]
        for r in chart.chart_title.text_frame.paragraphs[0].runs:
            r.font.size = Pt(14)
            r.font.color.rgb = RGBColor.from_string(CTUT_COLORS['ink'])
            r.font.name = "微软雅黑"
            r.font.bold = True
    else:
        chart.has_title = False
    plot = chart.plots[0]
    n_series = len(ch.get("series", []))
    number_format = _chart_number_format(ch)
    style_spec = dict(ch)
    style_spec["number_format"] = number_format
    _apply_chart_style(chart, plot, ctype, n_series, RGBColor, Pt, XL_LEGEND_POSITION, style_spec)
    try:
        chart.value_axis.tick_labels.number_format = "0%" if ctype_key.endswith("_100") else number_format
    except Exception:
        pass
    # combo/secondary_axis: explicit secondary_axis enables the proven XML conversion.
    if (ctype or "").lower().replace("-", "_") == "combo" and (
            ch.get("experimental_combo") is True or ch.get("secondary_axis") is True):
        line_idx = ch.get("line_series_idx", n_series - 1)
        _conv_series_to_line_on_secondary(chart, line_idx,
                                          show_right_axis=bool(ch.get("show_secondary_axis", True)),
                                          number_format=number_format)
    _normalize_axis_ids(chart)


def post_process_charts(pptx_path, chart_pages, *, document=None):
    """Insert editable charts after normalization, one workbook per native chart."""
    from pptx import Presentation
    prs = document if document is not None else Presentation(pptx_path)
    slides = list(prs.slides)
    page_w, page_h = prs.slide_width, prs.slide_height
    for idx, spec, ch, chart_box in _chart_jobs(chart_pages, page_w, page_h):
        if idx >= len(slides):
            raise ValueError(f'P{idx + 1}: 未找到图表所在页。')
        slide = slides[idx]
        chart_x, chart_y, chart_cx, chart_cy = chart_box
        if spec.get('content'):
            content_x = chart_x + chart_cx + CHART_GAP
            content_cx = page_w - chart_x - content_x
            _chart_comments(slide, spec['content'], content_x, chart_y, content_cx, chart_cy)
        _draw_chart(slide, ch, chart_box)
    if document is None:
        prs.save(pptx_path)


def _package_counts(pptx_path):
    """Return invariant counts used to accept or reject a LibreOffice roundtrip."""
    from lxml import etree
    counts = {"charts": 0, "images": 0, "series": 0}
    with zipfile.ZipFile(pptx_path) as zf:
        names = zf.namelist()
        counts["charts"] = sum(n.startswith("ppt/charts/chart") and n.endswith(".xml") for n in names)
        counts["images"] = sum(n.startswith("ppt/media/") for n in names)
        cns = "http://schemas.openxmlformats.org/drawingml/2006/chart"
        for name in names:
            if name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                root = etree.fromstring(zf.read(name))
                counts["series"] += len(root.findall(".//{%s}ser" % cns))
    return counts


def normalize_with_libreoffice(pptx_path):
    """Normalize in an isolated profile before inserting editable charts."""
    import shutil as _sh
    import tempfile
    soffice = shutil.which("soffice")
    if not soffice and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
        soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if not soffice:
        log("⚠️ LibreOffice 不可用, 跳过 schema 规范化(降级, PowerPoint 可能报修复)")
        return
    import subprocess
    pptx_path = Path(pptx_path)
    backup_path = pptx_path.with_suffix(pptx_path.suffix + ".pre-lo.bak")
    baseline = _package_counts(pptx_path)
    _sh.copy2(pptx_path, backup_path)
    with tempfile.TemporaryDirectory() as td:
        try:
            r = subprocess.run(
                [soffice, '-env:UserInstallation=' + (Path(td) / 'profile').as_uri(),
                 "--headless", "--convert-to", "pptx",
                 "--outdir", td, str(pptx_path)],
                capture_output=True, text=True, timeout=180)
        except subprocess.TimeoutExpired:
            backup_path.unlink(missing_ok=True)
            log("⚠️ LibreOffice 转存超时, 跳过规范化(降级)")
            return
        except Exception as e:
            backup_path.unlink(missing_ok=True)
            log(f"⚠️ LibreOffice 转存失败: {e}, 跳过规范化(降级)")
            return
        out_file = Path(td) / pptx_path.name
        if not out_file.exists():
            backup_path.unlink(missing_ok=True)
            log(f"⚠️ LibreOffice 未产出文件, 跳过规范化(降级). stderr={r.stderr[:200]}")
            return
        # Validate the temporary candidate before replacing the original.
        orig_size = pptx_path.stat().st_size
        try:
            from pptx import Presentation as _P
            candidate = _P(str(out_file))
            n = len(candidate.slides)
            candidate_counts = _package_counts(out_file)
            decreased = {key: (baseline[key], candidate_counts[key]) for key in baseline
                         if candidate_counts[key] < baseline[key]}
            if decreased:
                raise ValueError(f"package counts decreased: {decreased}")
            _sh.copy2(out_file, pptx_path)
            new_size = pptx_path.stat().st_size
            log(f"✅ LibreOffice 规范化完成: {n} 页, "
                f"{round(orig_size/1024/1024,1)}MB → {round(new_size/1024/1024,1)}MB; "
                f"parts={candidate_counts}")
        except Exception as e:
            _sh.copy2(backup_path, pptx_path)
            log(f"⚠️ LibreOffice 规范化校验失败，已回滚: {e}")
        finally:
            try:
                backup_path.unlink()
            except FileNotFoundError:
                pass


def _finalize_page_numbers(pptx_path, slides_spec, template_map=None, *, document=None):
    """Replace stale template page-number text deterministically after all roundtrips."""
    from pptx import Presentation
    from card_label_style import style_cards
    prs = document if document is not None else Presentation(str(pptx_path))
    labels = style_cards(prs)
    changed = 0
    for index, (slide, spec) in enumerate(zip(prs.slides, slides_spec), 1):
        if spec.get("purpose", "single") == "cover":
            continue
        candidates = []
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            if template_map and not shape._element.xpath('.//p:ph[@type="sldNum"]'):
                continue
            text = shape.text.strip()
            name = (shape.name or "").lower()
            if text == "<number>" or "sldnum" in name or "slide number" in name or "页码" in name:
                candidates.append(shape)
            elif (text == "1" and shape.top > prs.slide_height * .82 and shape.left > prs.slide_width * .70
                  and not name.startswith(('chart label', 'rectangle', '卡片', '正文'))):
                candidates.append(shape)
        for shape in candidates:
            fields = shape._element.xpath('.//a:fld[@type="slidenum"]/a:t')
            if fields:
                if slide.slide_layout.name.startswith('A5 ') and index >= 10:
                    shape.text_frame.word_wrap = False
                    shape.text_frame.margin_left = shape.text_frame.margin_right = 0
                for field in fields:
                    field.text = str(index)
            else:
                shape.text_frame.text = str(index)
            changed += 1
    if changed or labels:
        if document is None:
            prs.save(str(pptx_path))
        log(f'页码校正 {changed} 处，卡片分点 {labels} 条')


def _split_content_by_h1(content):
    """按 h1 拆分 content: 每个 h1 开启新 section, h1 文本作 subtitle, 其后到下个 h1 前的内容作 content.
    h1 前的游离内容(无 h1 锚定)并入首个 h1 section, 避免丢失."""
    sections = []
    cur = None
    pending = []
    for blk in content:
        if blk.get("lvl") == "h1":
            if cur is not None:
                sections.append(cur)
            cur = {"subtitle": blk.get("text", ""), "content": list(pending)}
            pending = []
        else:
            if cur is None:
                pending.append(blk)
            else:
                cur["content"].append(blk)
    if cur is not None:
        sections.append(cur)
    return sections


def _ruled_usage(slide):
    sections = slide['sections']
    subtitles = any(c.get('subtitle') for c in sections)
    slots = ruled_geometry(len(sections), subtitles, _banner_height(slide.get('banner')),
                            slide.get('_guide_margin', 457200))
    for section, slot in zip(sections, slots):
        _, _, width, height = slot['body']
        yield _card_lines(section, width), (height - 91440) // BODY_LINE


def _upgrade_multi_h1_slides(slides_spec, enabled=True, density_level='L2'):
    """Use complete, fitting groups only. Keep every paragraph and its order."""
    if not enabled:
        return
    for page, slide in enumerate(slides_spec, 1):
        if (slide.get('purpose') not in ('single', 'chart') or slide.get('image')
                or slide.get('layout') or slide.get('_fixed_single')):
            continue
        is_chart = slide['purpose'] == 'chart'
        if is_chart and (slide.get('chart') or {}).get('type') not in (
                'bar', 'column', 'column_stacked', 'column_100', 'line', 'line_plain', 'area', 'combo'):
            continue
        content = slide.get('content') or []
        if not content or content[0].get('lvl') != 'h1':
            continue
        groups = _split_content_by_h1(content)
        if not 2 <= len(groups) <= 4:
            continue
        if any(not group['subtitle'].strip() or not _blocks_chars(group['content']) for group in groups):
            continue
        cards = [{'title': group['subtitle'], 'content': group['content']} for group in groups]
        candidate = dict(slide, purpose='cards_chart' if is_chart else 'cards', cards=cards)
        candidate.pop('content')
        # Vary whole pages only when repeated, unpinned groups fit the open columns.
        previous = slides_spec[page - 3:page - 1] if page >= 3 else []
        if (not is_chart and len(cards) <= 3 and len(previous) == 2
                and all(p['purpose'] == 'cards' for p in previous)
                and not re.search(r'\d+\s*[/／]\s*\d+', slide.get('title', ''))
                and previous[-1].get('title') != slide.get('title')):
            ruled = dict(slide, purpose='ruled', sections=cards)
            ruled.pop('content')
            minimum_fill = .65 if density_level == 'L3' else .55
            if (_slide_density_result(ruled, page)['ok'] and not _overflow_reason(ruled)
                    and all(used >= cap * minimum_fill for used, cap in _ruled_usage(ruled))):
                slide.clear()
                slide.update(ruled)
                log(f'   P{page} 连续两页卡片，当前分组适合 D2 细红线分栏。')
                continue
        if (not _slide_density_result(candidate, page)['ok'] or _overflow_reason(candidate)
                or (is_chart and not _slide_density_result(slide, page)['ok'])):
            log(f'   P{page} 分组与卡片容量不匹配，沿用原布局，请复核层级和篇幅。')
            continue
        slide.clear()
        slide.update(candidate)
        log(f'   P{page} 识别出 {len(cards)} 组完整论点，按经典卡片排版。')


def _fit_unpinned_cards(slide, page, level):
    """Try finite geometries in memory. Never reorder, rewrite or truncate cards."""
    cards = slide.get('cards', [])
    if (slide['purpose'] != 'cards' or len(cards) not in (3, 4, 5, 6, 8)
            or any('image' in c or 'chart' in c or 'premise' in c for c in cards)):
        return
    original = slide.get('layout', '')
    if original and (original not in ('2x2','1x4','2x3','1x6','1big2','1big3')
                     or _card_capacity(original, len(cards)) != len(cards) or not _overflow_reason(slide)):
        return
    layouts = {3: ['', '1big2'], 4: ['', '2x2', '1big3'],
               5: ['1x5'], 6: ['2x3', '1x6'], 8: ['2x4']}
    viable = []
    for layout in layouts[len(cards)]:
        variant = dict(slide, layout=layout)
        try:
            check = _slide_density_result(variant, page)
            if check['level'] == 'capacity' or _overflow_reason(variant):
                continue
            check['warnings'] = []
            _check_card_balance(variant, check, level)
        except ValueError:
            continue
        fills = [r['fill'] for r in check['regions']]
        penalty = sum(abs(.85 - fill) for fill in fills) / len(fills)
        if not check['ok']:
            penalty += 1
        viable.append((penalty, layout))
        if not original and not layout and check['ok'] and min(fills) >= .65 and max(fills)-min(fills) <= .30:
            return
    if viable:
        _, layout = min(viable)
        if layout != original:
            slide['layout'] = layout
            log(f'P{page} 按原顺序适配经典卡片 {layout or "单行"}。')


def _normalize_chapter_transition_slides(outline):
    """规范章节导航页：默认只保留 toc 高亮页，不再额外生成重复的大标题 section 页。

    需要目录后再放一张独立过渡页时，可在 outline.meta 中设置：
      - include_section_pages: true，或
      - chapter_transition_mode: "section"
    末页 section 仍按 ending 兼容处理，不受此规则影响。
    """
    meta = outline.get("meta", {}) if isinstance(outline, dict) else {}
    slides = list(outline.get("slides", []))
    keep_section = bool(meta.get("include_section_pages")) or meta.get("chapter_transition_mode") == "section"
    if keep_section:
        return slides
    normalized = []
    removed = 0
    for i, sp in enumerate(slides):
        purpose = sp.get("purpose", "single")
        is_last = (i == len(slides) - 1)
        if purpose == "section" and not is_last and normalized and normalized[-1].get("purpose") == "toc":
            removed += 1
            log(f"   🧭 章节导航去重: 跳过 toc 后重复 section 页 {sp.get('title','')[:20]!r}")
            continue
        normalized.append(sp)
    if removed:
        log(f"✅ 章节导航去重: 已移除 {removed} 张 toc 后重复大标题过渡页")
    return normalized


def _chars(value):
    return len(''.join(str(value).split())) if value is not None else 0


def _blocks_chars(blocks):
    return sum(_chars(b.get('text')) for b in blocks or [] if isinstance(b, dict))


def _card_regions(slide):
    cards = slide['cards']
    layout = (slide.get('layout') or '').lower()
    banner_h = _banner_height(slide.get('banner'))
    page_h = _card_page_height(slide, PAGE_W, PAGE_H, banner_h)
    return zip(cards, _card_slots(cards, layout, PAGE_W, page_h, banner_h, slide.get('_guide_margin', 457200)))


def _overflow_reason(slide):
    """Check the same text boxes the renderers use, including per-box margins."""
    purpose = slide['purpose']
    banner_h = _banner_height(slide.get('banner'))
    boxes = []
    if banner_h > 2 * 457200 + 216000:
        return '横幅预计超过两行，请保留一句总判断和关键证据'
    if slide.get('image') and purpose not in ('single', 'dual', 'image'):
        return '页级图片会遮挡组件，请改用图文页或卡内图片'
    if purpose=='compose':
        if 'grid' in slide:
            grid.plan(slide, banner_h)
        else:
            composition.plan(slide,banner_h)
        return ''
    if purpose == 'ruled':
        sections = slide['sections']
        slots = ruled_geometry(len(sections), any(c.get('subtitle') for c in sections), banner_h,
                                slide.get('_guide_margin', 457200))
        for i, (section, slot) in enumerate(zip(sections, slots), 1):
            _, _, width, height = slot['body']
            for key, size in [('title', 16), ('subtitle', 14)]:
                if _line_count(section.get(key, ''), width - 91440, size) > 1:
                    return f'D2 第{i}栏 {key} 超过一行，请精简栏题或改为两栏'
            boxes.append((f'D2 第{i}栏正文', _card_lines(section, width), height))
    if purpose in ('single', 'dual'):
        image = slide.get('image') or {}
        position = image.get('position', 'right') if image else ''
        if position in ('full', 'contain', 'cover') and any(_body_columns(slide)):
            return '通栏图片会遮挡正文，请将 position 设为 left 或 right'
        positions = _content_geometry(purpose, PAGE_W, PAGE_H - _comparison_space(slide), banner_h, position, slide.get('_guide_margin', 548640))
        for i, (blocks, (_, _, width, height)) in enumerate(zip(_body_columns(slide), positions), 1):
            lines = _body_lines(blocks, width - 182880)
            boxes.append((f'正文第{i}栏', lines, height))
    if purpose in ('cards', 'cards_chart'):
        for i, (card, slot) in enumerate(_card_regions(slide), 1):
            if _line_count(slot.title, slot.width - 182880, CARD_TITLE_SZ // 100) > 2:
                return f'第{i}卡标题超过两行'
            if slot.image < 0 or 0 < slot.image <= 182880:
                return f'第{i}卡图片高度不足'
            if 'chart' in card:
                if slot.chart_box[3] < DENSITY_RULES['cards_chart']['min_chart_height_emu']:
                    return '双图的解读占用过多行，每图至少需要 5 厘米净高'
                ch = card['chart']
                count = len(ch.get('categories') or [])
                if count > 12 and ch.get('type') not in ('scatter', 'bubble'):
                    return f'第{i}图有 {count} 个分类，双图窄栏难以识别，请改为单个通栏图'
            boxes.append((f'第{i}卡正文', _card_lines(card, slot.text_width), slot.text_height))
    if purpose in ('chart', 'cards_chart'):
        top, width, plot_height = _chart_geometry(slide, PAGE_W, PAGE_H, banner_h)
        if plot_height < DENSITY_RULES['cards_chart']['min_chart_height_emu']:
            return '图表可用高度不足'
        if slide.get('content'):
            if sum(_comment_heights(slide['content'], width)) > plot_height:
                return '右栏图表解读超过图表高度，请压缩重复信息或拆分论点'
    if purpose == 'flow':
        nodes = slide.get('nodes') or []
        inner = PAGE_W - 2 * slide.get('_guide_margin', 548640)
        node_width, note_lines = _flow_grid(nodes, inner)
        for i, node in enumerate(nodes, 1):
            if node_width <= 182880 or _line_count(node.get('name', ''), node_width - 340000, 16) > 1:
                return f'第{i}个流程节点放不下，请缩短节点名称或分段'
            if _line_count(node.get('note', ''), node_width - 91440, 14) > 2:
                return f'第{i}个节点说明超过两行，请精简内容或改到下方说明区'
        height = PAGE_H - _flow_detail_y(banner_h, note_lines) - 360000
        for group, _, width in _flow_columns(slide.get('content') or [], inner, height):
            boxes.append(('流程说明', _body_lines(group, width - 182880), height))
    if purpose == 'timeline':
        rows = timeline_geometry(slide, PAGE_W, PAGE_H, banner_h, slide.get('_guide_margin', 548640))
        if not rows or rows[-1]['y'] + rows[-1]['height'] > PAGE_H - 360000:
            return '时间节点内容超过可用高度，请精简日期说明或拆分里程碑'
    overflow = []
    for label, lines, height in boxes:
        capacity = (height - 91440) // BODY_LINE
        if lines > capacity or height <= 0:
            overflow.append(f'{label}预计需 {lines} 行，可容纳约 {max(0, capacity)} 行')
    return '；'.join(overflow)


def _chart_data_points(chart):
    """Return the usable data-point count for native and custom chart contracts."""
    if not isinstance(chart, dict) or not chart:
        return 0
    if chart.get('type') == 'gauge' and 'value' in chart:
        return 1
    if chart.get("matrix"):
        return sum(len(row) for row in chart.get("matrix", []) if isinstance(row, list))
    series = chart.get("series") or []
    return sum(len(item.get("values", []) or []) for item in series if isinstance(item, dict))


def _min_points(chart, rule):
    return 1 if chart.get('type') in ('gauge', 'bullet') else rule['min_data_points']


def _card_capacity(layout, count):
    layout = (layout or "").lower()
    if layout:
        if layout in DENSITY_RULES["cards"]["capacities"]:
            return DENSITY_RULES["cards"]["capacities"][layout]
        if layout == "1xn":
            return DENSITY_RULES["cards"]["default_max"]
        return 0
    return DENSITY_RULES["cards"]["default_max"]


def _slide_density_result(slide, index):
    """Evaluate one slide against exported density and geometry-capacity rules."""
    purpose = slide.get("purpose") if isinstance(slide, dict) else None
    title = slide.get("title", "") if isinstance(slide, dict) else ""

    def fail(core, reason, suggestion, level="low", **extra):
        result = {"index": index, "purpose": purpose or "unknown", "title": title,
                  "ok": False, "core_chars": core, "level": level,
                  "reason": reason, "suggestion": suggestion}
        result.update(extra)
        return result

    def ok(core, level="ok", reason="", **extra):
        result = {"index": index, "purpose": purpose, "title": title, "ok": True,
                  "core_chars": core, "level": level, "reason": reason, "suggestion": ""}
        result.update(extra)
        return result

    if purpose=='compose':
        cells,words=grid.metrics(slide) if 'grid' in slide else composition.metrics(slide)
        rule=DENSITY_RULES['compose']
        if cells<rule['min_cells'] and words<rule['min_narrative_chars']:
            return fail(words, '数据和解释不足以独立成页', '合并同题证据或改短卡，勿填充模拟数。')
        return ok(words,evidence_cells=cells)
    if purpose in SPECIAL_PURPOSES:
        return ok(0, level="nav", reason="导航/封面/封底页不参与密度检查")
    if not purpose:
        return fail(0, "页面缺少 purpose，不能确定容量规则", "设置受支持的 purpose。", level="unknown")

    if purpose == 'image':
        if slide.get('content'):
            return fail(0, '图片页包含正文', '改用 single 搭配左右配图。', level='capacity')
        if not (slide.get('image') or {}).get('src'):
            return fail(0, '图片页缺少图片', '填写 image.src。', level='capacity')
        return ok(0, reason='图片页按素材检查')

    if purpose == "single":
        core = _blocks_chars(slide.get("content", []))
        if not core and not slide.get('image'):
            return fail(0, '通栏页缺正文', '用 content 填写实际正文。', level='capacity')
        minimum = DENSITY_RULES["single"]["min_core_chars"]
        if core < minimum:
            return fail(core, f"single 正文核心字数 {core}<{minimum}，可能偏空",
                        "可合并相邻同主题页，或补充结论与行动说明。")
        return ok(core)

    if purpose == 'ruled':
        sections = slide.get('sections') or []
        counts = [_blocks_chars(s.get('content')) for s in sections]
        if not 2 <= len(sections) <= 3:
            return fail(sum(counts), 'D2 需要 2–3 栏', '按并列关系分栏。', level='capacity')
        rule = DENSITY_RULES['ruled']
        if min(counts) < rule['min_section_chars'] or sum(counts) < rule['min_total_chars']:
            return fail(sum(counts), 'D2 分栏正文偏少', '合并相近分组，或回到材料补充依据。')
        return ok(sum(counts))

    if purpose == "dual":
        rule = DENSITY_RULES["dual"]
        section_chars = [_blocks_chars(sec.get("content", []))
                         for sec in (slide.get("sections", []) or []) if isinstance(sec, dict)]
        core = sum(section_chars)
        if len(section_chars) != rule["min_sections"] or len(slide['sections']) != len(section_chars):
            return fail(core, "dual 需要恰好两栏", "改为 single，或调整为左右两栏。", level="capacity")
        if not min(section_chars):
            return fail(core, '双栏存在空栏', '每栏填写 content，或改为通栏。', level='capacity')
        if core < rule["min_total_chars"] or min(section_chars) < rule["min_section_chars"]:
            return fail(core, f"dual 总字数 {core}<{rule['min_total_chars']} 或单栏最小 "
                        f"{min(section_chars)}<{rule['min_section_chars']}",
                        "合并相邻内容，或为每栏补充完整说明。")
        return ok(core)

    if purpose in ("cards", "cards_chart"):
        cards = slide.get("cards", []) or []
        layout = (slide.get("layout") or "").lower()
        per = [_blocks_chars(card.get('content')) + _chars(card.get('premise')) + _chars(card.get('result'))
               for card in cards if isinstance(card, dict)]
        core = sum(per)
        if not per or len(per) != len(cards):
            return fail(0, f"{purpose} 缺少有效卡片", "改为 single 或补齐卡片。", level="capacity")
        capacity = _card_capacity(layout, len(per))
        if capacity == 0:
            return fail(core, f"未知卡片布局 {layout!r}，不能确定容量", "使用受支持的 card layout。",
                        level="capacity", card_count=len(per), card_capacity=0)
        if len(per) > capacity:
            return fail(core, f"卡片数量 {len(per)} 超过布局容量 {capacity}，生成会截断内容",
                        "减少卡片数量或改用更大容量布局。", level="capacity",
                        card_count=len(per), card_capacity=capacity)

        if len(cards) == 1 or (layout.startswith(('1big', '2x', '1x5', '1x6')) and len(cards) != capacity):
            return fail(core, f'当前布局含 {len(cards)} 张卡，会产生空列',
                        '使用与卡数匹配的布局。', level='capacity')
        if 'chart' in cards[0]:
            counts = [_chart_data_points(c['chart']) for c in cards]
            for i, (count, chars) in enumerate(zip(counts, per), 1):
                if count < 2 or chars < 35:
                    return fail(core, f'第{i}图有 {count} 个数据点、{chars} 字解读，比较依据不足',
                                '用原材料说明差异及适用条件，单个数值可直接写入分点。')
            return ok(core, chart_data_points=sum(counts), chart_count=2)

        if purpose == "cards_chart":
            rule = DENSITY_RULES["cards_chart"]
            avg = core / len(per)
            chart = slide.get("chart", {}) or {}
            points = _chart_data_points(chart)
            if not chart:
                return fail(core, '卡图页缺少图表', '提供 chart 数据。', level='capacity')
            if points < _min_points(chart, rule):
                return fail(core, f"cards_chart 图表数据点 {points}<{_min_points(chart, rule)}",
                            "补充 chart 数据，或改为 cards。", chart_data_points=points,
                            min_chart_height_emu=rule["min_chart_height_emu"])
            if avg < rule["min_card_avg_chars"] or min(per) < rule["min_card_each_chars"]:
                return fail(core, f"cards_chart 平均每卡 {avg:.0f} 字或最小卡 {min(per)} 字低于阈值",
                            "补充每卡的行动说明。", chart_data_points=points,
                            min_chart_height_emu=rule["min_chart_height_emu"])
            return ok(core, chart_data_points=points,
                      min_chart_height_emu=rule["min_chart_height_emu"])

        rules = DENSITY_RULES["cards"]["layouts"]
        if layout in ("2x3", "2x4") or len(per) >= 5:
            rule = rules["dense"]
        elif layout in ("2x2", "2x2-image") or len(per) == 4:
            rule = rules["2x2"]
        elif len(per) == 2:
            rule = rules["2"]
        else:
            rule = rules["default"]
        # The minimum must fit a CJK paragraph in the real box, including photos.
        capacities = []
        for _, slot in _card_regions(slide):
            rows = max(0, (slot.height - slot.heading - slot.image - 91440) // BODY_LINE)
            chars_per_line = (slot.text_width - 2 * CARD_PAD) // (14 * 12700)
            capacities.append(int(rows * chars_per_line * .68))
        required = sum(min(rule['min_avg_chars'], limit) for limit in capacities)
        short = [str(i) for i, (count, limit) in enumerate(zip(per, capacities), 1)
                 if count < min(rule['min_each_chars'], limit)]
        if core < required or short:
            reason = f'卡片正文合计 {core} 字，当前布局建议至少 {required} 字'
            if short:
                reason += '，偏疏卡片序号 ' + '、'.join(short)
            return fail(core, reason, '合并低密度卡片、改用单栏或补充已有依据。')
        return ok(core)

    if purpose == "chart":
        rule = DENSITY_RULES["chart"]
        content_chars = _blocks_chars(slide.get("content", []))
        chart = slide.get("chart", {}) or {}
        points = _chart_data_points(chart)
        core = content_chars
        if not chart:
            return fail(core, '图表页缺少图表', '提供 chart 数据。', level='capacity')
        if points < _min_points(chart, rule):
            return fail(core, f"chart 数据点 {points}<{_min_points(chart, rule)}",
                        "补充 chart 数据或改为 single。", chart_data_points=points)
        if content_chars < rule["min_explanation_chars"]:
            return fail(core, f"chart 说明 {content_chars}<{rule['min_explanation_chars']}，图表解读不足",
                        "补充图表结论、管理含义和风险提示。", chart_data_points=points)
        return ok(core, chart_data_points=points)

    if purpose == "flow":
        content_chars = _blocks_chars(slide.get("content", []))
        if not slide.get('nodes'):
            return fail(content_chars, '流程图缺少节点', '填写 nodes。', level='capacity')
        node_chars = sum(len(str(node.get("name", ""))) + len(str(node.get("note", "")))
                         for node in (slide.get("nodes", []) or []) if isinstance(node, dict))
        minimum = DENSITY_RULES["flow"]["min_explanation_chars"]
        core = content_chars + node_chars
        if content_chars < minimum:
            return fail(core, f"flow 下方说明 {content_chars}<{minimum}，容易只占半页",
                        "在 content 中补充阶段要求、管控机制、交付物或风险提示。")
        return ok(core)

    if purpose in ANALYSIS_PURPOSES:
        field = "evidence" if purpose == "evidence" else "items"
        if purpose == "kpi": field = "items" if slide.get("items") is not None else "kpis"
        if purpose == "timeline": field = "items" if slide.get("items") is not None else "milestones"
        items = slide.get(field) or slide.get('items') or []
        core = sum(_chars(v) for item in items if isinstance(item, dict) for v in item.values())
        if purpose == 'evidence':
            core += _chars(slide.get('conclusion'))
        rule = DENSITY_RULES[purpose]
        if purpose == "matrix":
            rows, columns = slide.get("rows") or [], slide.get("columns") or []
            core = sum(_chars(cell) for row in rows for cell in row.get('values', []))
            if any(len(row.get('values', [])) != len(columns) for row in rows):
                return fail(core, '矩阵行列不匹配', '每行 values 与 columns 一一对应。', level='capacity')
            if not (rule["min_rows"] <= len(rows) <= rule["max_rows"] and
                    rule["min_columns"] <= len(columns) <= rule["max_columns"]):
                return fail(core, f"matrix 容量要求 {rule['min_rows']}-{rule['max_rows']} 行、{rule['min_columns']}-{rule['max_columns']} 列",
                            "调整矩阵行列，超出时拆页。", level="capacity")
        else:
            min_n = rule.get("min_evidence", rule.get("min_items", 0))
            max_n = rule.get("max_evidence", rule.get("max_items", 999))
            if not min_n <= len(items) <= max_n:
                return fail(core, f"{purpose} 元素数 {len(items)} 超出容量 {min_n}-{max_n}",
                            "调整元素数量，超出时拆页。", level="capacity")
        return ok(core)

    return fail(_blocks_chars(slide.get("content", [])), f"未知 purpose {purpose!r}，不能套用密度规则",
                "改用受支持的 purpose。", level="unknown")


def _check_card_balance(slide, result, level):
    regions = []
    for i, (card, slot) in enumerate(_card_regions(slide), 1):
        lines = _card_lines(card, slot.text_width)
        capacity = max(1, (slot.text_height - 91440) // BODY_LINE)
        if slot.premise:
            lines += sum(_line_count(card[k], slot.width - 2 * CARD_PAD, 14) for k in ('premise', 'result'))
            capacity += (slot.premise + slot.result - 220000) // BODY_LINE
        regions.append({'label': f'第{i}卡', 'lines': lines, 'capacity': capacity,
                        'fill': round(lines / capacity, 3)})
    result['regions'] = regions
    warnings = result['warnings']
    fills = [r['fill'] for r in regions]
    if max(fills) - min(fills) > .30:
        warnings.append('卡片用行比例相差超过 30 个百分点，请核对分组或调整长短卡布局。')
    sparse = [f"{r['label']} {r['lines']}/{r['capacity']} 行" for r in regions
              if r['fill'] < (.65 if level == 'L3' else .55)]
    if sparse:
        message = '正文偏疏，' + '，'.join(sparse)
        if level == 'L3':
            result.update(ok=False, level='low', reason=message,
                          suggestion='合并同主题内容，或从原文补入比较基准、适用条件和结果。')
        elif level != 'L1':
            warnings.append(message)


def _editorial_warnings(slide):
    banner = slide.get('banner', '').strip()
    body = [block.get('text', '') for block in slide.get('content') or []]
    for item in (slide.get('cards') or slide.get('sections') or []):
        body.extend(item[k] for k in ('title', 'subtitle', 'premise', 'result') if item.get(k))
        body.extend(block.get('text', '') for block in item.get('content') or [])
    body.extend(n['text'] for n in slide.get('findings', []))
    if 'grid' in slide:
        for panel in grid.leaves(slide['grid']):
            for row in panel.get('items', []):
                body.extend(row[k] for k in ('label','text','note') if row.get(k))
                body.extend(p['text'] for p in row.get('points', []))
            for row in panel.get('rows', []):
                body.extend(str(v) for v in row['values'])
    warnings = review_wording(slide.get('title', ''), banner, '\n'.join(body))
    if slide.get('purpose')=='chart' and not slide.get('comparison') and _chart_data_points(slide.get('chart',{}))<=4:
        warnings.append('单图仅有少量数据，优先检查同口径的基准、分项或相邻论据能否一起呈现。')
    if slide.get('purpose')=='timeline' and len(slide.get('items') or slide.get('milestones') or [])<=4:
        warnings.append('时间节点较少。若有每期交付或验收依据，可用 compose 的 stages 按列对读。')
    chart = slide.get('chart', {})
    for series in chart.get('series', []):
        values = series.get('values', [])
        if len(values) < 2 or not all(type(v) in (int,float) for v in values):
            continue
        if (len(values) <= 4 and len(values) > 2 and values[0] > 0 and
                math.isclose(values[0], sum(values[1:])) and all(v >= 0 for v in values[1:])):
            warnings.append('图表首项等于其余项合计，请核对是否为总量和构成，宜分列总数与占比。')
        if values[-2] > 0 and re.search('快于|慢于|增速超过|增长更快',slide.get('title','')):
            growth = (values[-1]/values[-2]-1)*100
            warnings.append(f'可比性：{series.get("name", "图中序列")}末两项变化 {growth:+.1f}%，请核对比较时段和标题方向。')
    lines = _banner_lines(banner)
    if len(lines) > 1 and _text_units(lines[-1]) < 8:
        warnings.append('横幅末行过短，请在完整分句处断行。')
    return warnings


def _review_sequence(pages, results):
    seen = {}
    transitions = 0
    streak = 0
    previous = None
    for i, (page, report) in enumerate(zip(pages, results), 1):
        purpose = page['purpose']
        if i > 1 and purpose in ('cover', 'section'):
            transitions += 1
        if purpose in SPECIAL_PURPOSES:
            streak = 0
            continue
        notes = report.setdefault('warnings', [])
        signature = (purpose, page.get('layout'), len(page.get('cards', [])))
        streak = streak + 1 if signature == previous else 1
        previous = signature
        if streak == 3 and purpose in ('cards','ruled','single'):
            notes.append('连续三页采用同一结构。若有同口径分项，可改用对照表或图文组合。')
        banner = re.sub(r'\s+', '', page.get('banner', ''))
        if not banner:
            notes.append('缺少总结本页的横幅，请核对是否有意省略。')
        elif banner in seen:
            notes.append(f'横幅与 P{seen[banner]} 相同，核对两页的判断是否有差别。')
        seen[banner] = i
    if transitions >= 2 and transitions * 8 >= len(pages):
        results[0].setdefault('warnings', []).append(f'全稿含 {transitions} 张章间过渡页，请核对实际汇报时间与正文篇幅。')


def validate_outline_density(slides_spec, strict=False, density_level='L2'):
    """Separate narrative targets, minimum content and per-region fit."""
    if density_level not in DENSITY_TARGETS:
        raise ValueError('meta.density_level must be L1, L2 or L3')
    low, high = DENSITY_TARGETS[density_level]
    results = []
    rank_notes = facts.rank_review(slides_spec)
    for i, spec in enumerate(slides_spec, 1):
        try:
            result = _slide_density_result(spec, i)
        except (ValueError, KeyError, TypeError, IndexError, AttributeError) as exc:
            result = dict(index=i, purpose=spec['purpose'], title=spec.get('title', ''), ok=False,
                          core_chars=0, level='capacity', reason=str(exc), suggestion='检查组件字段和版式容量。')
        results.append(result)
        if result['level'] in ('nav', 'unknown', 'capacity'):
            continue
        result['warnings'] = rank_notes[i-1] + _editorial_warnings(spec)
        try:
            overflow = _overflow_reason(spec)
        except (ValueError, KeyError, TypeError, IndexError, AttributeError) as exc:
            overflow = str(exc)
        if overflow:
            result.update(ok=False, level='capacity', reason=overflow,
                          suggestion='调整分段、改用更宽版式或拆页，保留原始数据。')
        elif spec['purpose'] == 'chart' and spec.get('content'):
            top, width, height = _chart_geometry(spec, PAGE_W, PAGE_H, _banner_height(spec.get('banner')))
            used = sum(_comment_heights(spec['content'], width))
            available = PAGE_H - 360000 - top - _comparison_space(spec)
            result['discussion_fill'] = round(used / available, 3)
            result['bottom_gap'] = round(1 - height / available, 3)
            if used < .65 * available or height < .85 * available:
                issue = f'解读实占正文高度 {used / available:.0%}，底部预计空余 {1 - height / available:.0%}。'
                if density_level == 'L3':
                    result.update(ok=False, level='low', reason=issue, suggestion='补充同口径对照、分项或例外，或与相邻证据合页。')
                else:
                    result['warnings'].append(issue)
        elif spec['purpose']=='compose' and density_level=='L3':
            primary=spec['panels'][0] if 'panels' in spec else None
            sparse_chart=(primary is not None and len(spec['panels'])==1 and primary['kind'] in composition.PLOTS
                          and not primary.get('rows') and not spec.get('findings') and len(primary['values'])<DENSITY_RULES['compose']['min_solo_points'])
            if sparse_chart or (result.get('evidence_cells',0)<DENSITY_RULES['compose']['min_l3_cells'] and ('grid' not in spec or result['core_chars'] < 140)):
                result.update(ok=False, level='low', reason='组合页仅有少量依据，长段文字不能替代横向比较。',
                              suggestion='回到来源找同题基数、结构或案例。资料不足时并入邻页，或用 D1–D4。')
        elif spec['purpose'] in ('cards', 'cards_chart'):
            _check_card_balance(spec, result, density_level)
        elif spec['purpose'] == 'ruled':
            result['regions'] = []
            for j, (used, capacity) in enumerate(_ruled_usage(spec), 1):
                result['regions'].append({'label': f'第{j}栏', 'lines': used, 'capacity': capacity})
                if used < capacity * .65:
                    result['warnings'].append(f'D2 第{j}栏仅用 {used}/{capacity} 行，请复核同主题依据。')
        if spec['purpose'] in ('single', 'dual') and not spec.get('image'):
            count = result['core_chars']
            status = 'below' if count < low else 'above' if count > high else 'within'
            result.update(target_status=status, target_level=density_level)
            if not overflow:
                result['regions'] = []
                sizes = _content_geometry(spec['purpose'], PAGE_W, PAGE_H, _banner_height(spec.get('banner')),
                                          margin_x=spec.get('_guide_margin', 548640))
                for j, (blocks, (_, _, width, height)) in enumerate(zip(_body_columns(spec), sizes), 1):
                    used = _body_lines(blocks, width - 182880)
                    capacity = (height - 91440) // BODY_LINE
                    result['regions'].append({'label': f'第{j}栏', 'lines': used, 'capacity': capacity})
                    if density_level == 'L3' and used < capacity * .55:
                        result['warnings'].append(f'第{j}栏仅用 {used}/{capacity} 行，可以合并同题材料或按论点分卡。')
    _review_sequence(slides_spec, results)
    failures = [result for result in results if not result["ok"]]
    log("\n📏 页面密度预检")
    for result in results:
        if result["purpose"] in ("cover", "toc", "ending", "section"):
            continue
        mark = "✓" if result["ok"] else "⚠"
        log(f"  {mark} P{result['index']:02d} {result['purpose']:<11} core={result['core_chars']:>3} | {result['title'][:28]}")
        if result.get('evidence_cells'):
            log(f"      证据区共 {result['evidence_cells']} 个数据或表格单元，仍须人工复核来源与推论。")
        for warning in result.get('warnings', []):
            log(f'      提示: {warning}')
        if result.get('regions'):
            log('      预计用行/容量: ' + '，'.join(
                f"{r['label']} {r['lines']}/{r['capacity']}" for r in result['regions']))
        if result.get('target_status') in ('below', 'above'):
            direction = '低于' if result['target_status'] == 'below' else '高于'
            log(f'      提示: {direction}{density_level} 叙述页参考区间 {low}–{high} 字，按材料和版面取舍。')
        if result['purpose'] in CONTENT_PURPOSES and not slides_spec[result['index'] - 1].get('banner'):
            log('      提示: 缺少概括全页的横幅，请核对是否有意省略。')
        if not result["ok"]:
            log(f"      原因: {result['reason']}")
            log(f"      建议: {result['suggestion']}")
    if failures:
        log(f"⚠️ 页面密度预检发现 {len(failures)} 页未通过。")
        if strict:
            raise SystemExit("页面密度预检未通过，请按页调整。")
    else:
        log("✅ 页面密度预检通过，请复核逐页提示。")
    return results


# ───────────────────────── 主流程 ─────────────────────────

ANALYSIS_PURPOSES = {"kpi", "matrix", "quadrant", "ranking", "timeline", "evidence"}


def post_process_analysis_layouts(pptx_path, slides_spec, *, document=None):
    """Draw CTUT business-analysis layouts as native editable PowerPoint shapes."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.util import Inches, Pt

    prs = document if document is not None else Presentation(str(pptx_path))
    # All analysis-layout coordinates use the CTUT 16:9 design canvas
    # (13.333 × 7.5 in). Scale them to the presentation's real page size so
    # direct API use and custom templates cannot place shapes out of bounds.
    design_w, design_h = PAGE_W / 914400, PAGE_H / 914400
    page_w = prs.slide_width / 914400
    page_h = prs.slide_height / 914400
    scale_x = page_w / design_w
    scale_y = page_h / design_h
    red = RGBColor.from_string(TELECOM_RED)
    ink = RGBColor.from_string(CTUT_COLORS['ink'])
    muted = RGBColor.from_string(CTUT_COLORS['muted'])
    line = RGBColor.from_string(CTUT_COLORS['line'])
    ochre = RGBColor.from_string(CTUT_COLORS['ochre'])

    def mark(slide, x, y, w, h, fill=line, kind=MSO_SHAPE.RECTANGLE):
        shape = slide.shapes.add_shape(kind, Inches(x * scale_x), Inches(y * scale_y),
                                       Inches(w * scale_x), Inches(h * scale_y))
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
        shape.line.fill.background()
        shape.shadow.inherit = False
        return shape

    def text(slide, value, x, y, w, h, size=14, color=ink, bold=False, align=PP_ALIGN.LEFT):
        box = slide.shapes.add_textbox(Inches(x * scale_x), Inches(y * scale_y),
                                       Inches(w * scale_x), Inches(h * scale_y))
        frame = box.text_frame
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = 0
        frame.margin_top = frame.margin_bottom = 0
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        paragraph = frame.paragraphs[0]
        paragraph.alignment = align
        run = paragraph.add_run()
        run.text = str(value if value is not None else '')
        run.font.name = '微软雅黑'
        run.font.size = Pt(size * min(scale_x, scale_y))
        run.font.bold = bold
        run.font.color.rgb = color

    for idx, spec in enumerate(slides_spec):
        purpose = spec.get('purpose')
        if purpose not in ANALYSIS_PURPOSES or idx >= len(prs.slides):
            continue
        slide = prs.slides[idx]
        if '_guide_margin' in spec:
            x0 = spec['_guide_margin'] / 914400
            width = design_w - 2 * x0
        else:
            x0, width = .65, 12.0
        y0 = max(1.36, (900000 + _banner_height(spec.get('banner'))) / 914400 + .10)
        height = 6.97 - y0
        items = spec.get('items') or spec.get('kpis') or spec.get('milestones') or []
        if spec.get('banner') and not any(sh.name.startswith('横幅总结句') for sh in slide.shapes):
            text(slide, spec['banner'], x0, .99, width, y0 - .99, 17, red, True, PP_ALIGN.CENTER)
        if purpose == 'kpi':
            # Shared comparison columns keep units, zeros and growth rates aligned.
            metrics = [key for key in ('yoy', 'mom') if any(row.get(key) is not None for row in items)]
            value_end = width - 2.55 * len(metrics)
            text(slide, '经营指标', x0, y0, 3.6, .45, 13, muted)
            text(slide, '本期', x0 + 3.7, y0, value_end - 3.7, .45, 13, muted, align=PP_ALIGN.RIGHT)
            for j, key in enumerate(metrics):
                label = '同比' if key == 'yoy' else '环比'
                if any('目标' in str(row.get(key,'')) for row in items):
                    label = '比较基准'
                text(slide, label, x0 + value_end + j * 2.55,
                     y0, 2.55, .45, 13, muted, align=PP_ALIGN.RIGHT)
            step = (height - .55) / max(1, len(items))
            for i, item in enumerate(items):
                y = y0 + .55 + i * step
                mark(slide, x0, y, width, .012, red if i == 0 else line)
                text(slide, item.get('label', ''), x0, y, 3.6, step, 16, ink, True)
                value = item.get('value', '—')
                size = min(27 if step > 1 else 21, 220 / max(1, len(str(value))))
                text(slide, value, x0 + 3.7, y, value_end - 3.7, step, size, red, True, PP_ALIGN.RIGHT)
                for j, key in enumerate(metrics):
                    text(slide, item.get(key, '—'), x0 + value_end + j * 2.55, y, 2.55,
                         step, 16, ink, False, PP_ALIGN.RIGHT)

        elif purpose == 'ranking':
            values = [float(item.get('value', 0)) for item in items]
            low, high = min([0] + values), max([0] + values)
            unit = (width - 4.5) / (high - low or 1)
            zero = x0 + 2.65 - low * unit
            step = height / max(1, len(items))
            thickness = min(.34, step * .45)
            for i, (item, value) in enumerate(zip(items, values)):
                y = y0 + i * step
                color = red if i == 0 else ochre
                text(slide, i + 1, x0, y, .38, step, 13, muted)
                text(slide, item.get('label', ''), x0 + .46, y, 2.1, step, 14, ink, i == 0)
                if value:
                    mark(slide, zero + min(0, value) * unit, y + (step - thickness) / 2,
                         abs(value) * unit, thickness, color)
                text(slide, item.get('display', item.get('value')), x0 + width - 1.75,
                     y, 1.75, step, 15, color, True, PP_ALIGN.RIGHT)

        elif purpose == 'timeline':
            rows = timeline_geometry(spec, prs.slide_width, prs.slide_height,
                                     _banner_height(spec.get('banner')), round(x0 * 914400))
            rail = x0 + 1.37
            centers = [(row['y'] + row['height'] / 2) / 914400 for row in rows]
            mark(slide, rail - .012, centers[0], .024, centers[-1] - centers[0],
                 RGBColor.from_string(CTUT_COLORS['comparison']))
            for i, (row, center, item) in enumerate(zip(rows, centers, items)):
                y, row_h = row['y'] / 914400, row['height'] / 914400
                accent = ochre if item.get('target') else red
                dot = mark(slide, rail - .085, center - .085, .17, .17, accent, MSO_SHAPE.OVAL)
                dot.name = f'时间节点{i+1}'
                text(slide, row['date'], x0, y, 1.18, row_h, 15, accent, True, PP_ALIGN.RIGHT)
                text(slide, row['title'], x0 + 1.62, y, 2.52, row_h, 15, ink, True)
                text(slide, row['detail'], x0 + 4.35, y, width - 4.35, row_h, 14, ink)
                if i:
                    mark(slide, x0 + 1.62, y, width - 1.62, .009, line)

        elif purpose == 'quadrant':
            labels = spec.get('quadrants') or ['高价值·高增长', '高价值·低增长', '低价值·高增长', '低价值·低增长']
            fills = ('FBE1DA', 'FFF1CB', 'F7E6D3', 'F0EDE8')
            for i, label in enumerate(labels[:4]):
                x = x0 + (0 if i % 2 else width / 2 + .0125)
                y = y0 + (height / 2 if i >= 2 else 0)
                panel = mark(slide, x, y, width / 2 - .0125, height / 2 - .025,
                             RGBColor.from_string(fills[i]))
                panel.name = f'象限底纹{i+1}'
                title = label.get('label', '') if isinstance(label, dict) else label
                title_y = y + .06 if i < 2 else y + height / 2 - .45
                text(slide, title, x + .16, title_y, min(width / 2 - .32, _text_units(title) * .21 + .2), .31, 14,
                     red if i == 0 else ochre if i == 1 else ink, True)
            for item in items:
                vx = max(0, min(100, float(item.get('x', 50))))
                vy = max(0, min(100, float(item.get('y', 50))))
                x = x0 + .18 + vx / 100 * (width - .36)
                y = y0 + .52 + (1 - vy / 100) * (height - 1.04)
                mark(slide, x - .076, y - .076, .152, .152, red, MSO_SHAPE.OVAL)
                name = item.get('label', '')
                label_w = max(.60, _text_units(name) * 13 / 72 + .12)
                right_edge = x0 + (width / 2 if vx < 50 else width)
                on_left = x + label_w + .2 > right_edge
                text(slide, name, x - label_w - .12 if on_left else x + .12,
                     y - .17, label_w, .34, 13, ink, True, PP_ALIGN.RIGHT if on_left else PP_ALIGN.LEFT)

        elif purpose == 'matrix':
            columns, rows = spec['columns'], spec['rows']
            label_width = 2.45
            cell = (width - label_width) / len(columns)
            step = (height - .62) / len(rows)
            text(slide, spec.get('corner_label', '维度'), x0, y0, label_width, .55, 13, muted)
            for j, col in enumerate(columns):
                text(slide, col.get('label', '') if isinstance(col, dict) else col,
                     x0 + label_width + j * cell, y0, cell, .55, 14, ochre, True, PP_ALIGN.CENTER)
            for i, row in enumerate(rows):
                y = y0 + .62 + i * step
                mark(slide, x0, y, width, .012, red if i == 0 else line)
                text(slide, row.get('label', ''), x0, y, label_width - .1, step, 14, ink, True)
                for j, value in enumerate(row.get('values', [])):
                    emphasis = str(value) in ('●', '强', '领先')
                    text(slide, value, x0 + label_width + j * cell, y, cell, step,
                         13, red if emphasis else ink, emphasis, PP_ALIGN.CENTER)

        elif purpose == 'evidence':
            evidence = spec.get('evidence') or items
            text(slide, spec.get('conclusion', ''), x0, y0, width, 1.05, 21, ink, True)
            step = (height - 1.25) / len(evidence)
            for i, item in enumerate(evidence):
                y = y0 + 1.25 + i * step
                mark(slide, x0, y, width, .012)
                text(slide, item.get('title', item.get('label', '')), x0, y, 2.8, step, 15, red, True)
                text(slide, item.get('detail', item.get('text', '')), x0 + 3, y, width - 3, step, 14)


    if document is None:
        prs.save(str(pptx_path))
    return sum(1 for s in slides_spec if s.get("purpose") in ANALYSIS_PURPOSES)


def generate(template_path, map_path, outline_path, out_path, keep_unpack=False,
             allow_low_density=False, density_check_only=False, strict_outline=False, *, draft_review=None):
    if os.environ.get('CTUT_TASK_DIR') and draft_review is None:
        raise ValueError('本任务由 deliver.py 统一预检、生成和复核。')
    # Strict shorthand and legacy paths keep their original density defaults.
    shorthand = is_short_name(template_path)
    strict_outline = bool(strict_outline or shorthand)
    template_path, map_path = resolve_template(template_path, map_path)
    outline_path = Path(outline_path)
    out_path = Path(out_path)
    if not density_check_only:
        protect_output(out_path, template_path, map_path, outline_path)
    expected = template_key(template_path)
    builtin = expected in BUILTINS and template_path.resolve().parent == TEMPLATES
    if builtin:
        check_assets(expected, template_path, map_path)

    template_map = json.loads(map_path.read_text(encoding="utf-8"))
    raw_outline = json.loads(outline_path.read_text(encoding="utf-8"))
    if builtin:
        check_inputs(raw_outline)
    problems = []
    outline, outline_warnings = normalize_validate_outline(
        raw_outline, outline_path=outline_path, strict=strict_outline, issues=problems)
    if builtin:
        with zipfile.ZipFile(template_path) as original:
            margin = guide_margin(original)
        is_a = expected == 'CTUT'
        for page, slide in enumerate(outline['slides'], 1):
            slide['_guide_margin'] = margin
            if 'blocks' in slide:
                problems.append(f'P{page}: 页级文字请用 content 或 cards，不支持 blocks。')
            if slide['purpose'] in ('cover', 'section') and not str(slide.get('title') or '').strip():
                problems.append(f'P{page} T: 封面标题不能为空。')
            if is_a:
                for i, label in enumerate(slide.get('section_titles', []), 1):
                    if len(_section_label(label)) > 6 or re.search(r'[\r\n\t]', label):
                        problems.append(f'P{page} Z{i}: 去掉序号后最多 6 字，请把完整限定语移入 T 标题。')
            if slide['purpose'] in CONTENT_PURPOSES:
                title = _page_title(slide['title'], slide.get('section_titles', []), is_a)
                limit = 28 if is_a else 33
                if re.search(r'[\n\r\t]', title) or title.strip() != title or _text_units(title) > limit:
                    problems.append(f'P{page} T: 页眉合计预计超过一行（约 {limit} 个全角字），请压缩重复前缀。')
                banner = slide.get('banner', '')
                lines = _banner_lines(banner)
                if banner.strip() and (len(lines) > 2 or any(not line.strip() or _text_units(line) > 45 for line in lines)):
                    problems.append(f'P{page} S: 请按语义分成 1–2 个非空行，每行最多约 45 个全角字。')
            if slide.get('chart') and slide['purpose'] not in ('chart', 'cards_chart'):
                problems.append(f'P{page}: chart 需配合 chart 或 cards_chart 页型。')
    for warning in outline_warnings:
        if shorthand and warning['code'] == 'chart_unknown':
            raise ValueError(f"P{warning['slide']}: 图表类型无法识别，请核对 chart.type。")
        log(f"⚠️ outline P{warning['slide']} [{warning['code']}]: {warning['message']}")

    template_id = _infer_template_id_from_map(template_map)
    if expected and expected != template_id:
        raise ValueError(f'{template_path.name} 与映射 {map_path.name} 的模板标识 {template_id} 不匹配')
    log(f'模板: {template_path.name}，映射: {map_path.name}')

    style_pool = build_style_pool(template_map)
    sample_map = build_sample_map(template_map)

    slides_spec = _normalize_chapter_transition_slides(outline)
    if strict_outline or density_check_only:
        from image_v2 import _prepared_image
        image_errors = []
        for index, slide in enumerate(slides_spec, 1):
            for item in [slide, *(slide.get('cards') or [])]:
                if 'image' in item:
                    image = item['image']
                    if not isinstance(image, dict) or not image.get('src'):
                        image_errors.append(f'P{index}: image.src is required')
                        continue
                    try:
                        _prepared_image(image['src'])
                    except ValueError as exc:
                        image_errors.append(f'P{index}: {exc}')
        problems.extend(image_errors)
    # auto-upgrade 必须在密度检查前完成，确保检查对象与最终页型一致。
    meta = outline['meta']
    _upgrade_multi_h1_slides(slides_spec, enabled=meta.get('auto_upgrade_multi_h1', True),
                             density_level=meta.get('density_level', 'L2'))
    prior_layouts = [(s.get('layout',''), s.get('grid')) for s in slides_spec]
    for page, slide in enumerate(slides_spec, 1):
        _fit_unpinned_cards(slide, page, meta.get('density_level', 'L2'))
    density_gate = (density_check_only or strict_outline) and not allow_low_density
    results = validate_outline_density(slides_spec, strict=density_gate and draft_review is None and not problems,
                                       density_level=meta.get('density_level', 'L2'))
    if draft_review is not None:
        adjustments = []
        for i, (old, page) in enumerate(zip(prior_layouts, slides_spec), 1):
            if old[0] != page.get('layout',''):
                adjustments.append(f'P{i} 经典卡片改用 {page.get("layout") or "单行"}')
            elif page['purpose'] == 'cards' and len(page['cards']) <= 4 and not page.get('layout','').startswith('1big'):
                widths = [slot.width for _, slot in _card_regions(page)]
                if widths and max(widths) - min(widths) > 4:
                    adjustments.append(f'P{i} 经典卡片按分点行数调宽')
            if old[1] != page.get('grid'):
                adjustments.append(f'P{i} 组合分栏和行高已重排')
        draft_review.update(pages=results, facts=outline['_fact_usage'], warnings=outline_warnings,
                            adjustments=adjustments)
    blocked = [f"P{r['index']} {r['reason']} {r['suggestion']}" for r in results
               if r['level'] in ('capacity', 'unknown')]
    if problems or blocked:
        raise ValueError('\n'.join(problems + blocked))
    if density_check_only:
        log("✅ 仅执行密度预检，未生成 PPT")
        return ""
    chart_pages = [(i, sp) for i, sp in enumerate(slides_spec)
                   if sp['purpose'] in ('chart', 'cards_chart') or any('chart' in c for c in sp.get('cards', []))]

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=out_path.parent) as stage:
        unpack_dir = Path(mkdtemp(prefix='ctut-unpack-', dir=out_path.parent)) if keep_unpack else Path(stage) / 'parts'
        if keep_unpack:
            log(f'保留解包目录: {unpack_dir}')
        _prepare_slides(unpack_dir, template_path, template_id, builtin, sample_map, style_pool, slides_spec)
        candidate = Path(stage) / 'result.pptx'
        # A/B passes share one in-memory presentation. Only the final ZIP needs compression.
        pack_directory(unpack_dir, candidate, zipfile.ZIP_STORED if builtin else zipfile.ZIP_DEFLATED)
        _finish_deck(candidate, slides_spec, chart_pages, template_map if builtin else None)
        if builtin:
            errors = validate_branded_deck(candidate, expected, slides_spec)
            if errors:
                raise ValueError('模板与文字位置校验失败：' + '；'.join(errors[:8]))
        candidate.replace(out_path)
    log(f"✅ 已生成 {len(slides_spec)} 页: {out_path}")
    return str(out_path)


def _prepare_slides(unpack_dir, template_path, template_id, builtin, sample_map, style_pool, slides_spec):
    unpack_template(template_path, unpack_dir)
    if not builtin:
        compress_template_media(unpack_dir)

    new_slide_files = []
    for i, slide_spec in enumerate(slides_spec):
        purpose = slide_spec.get("purpose", "single")
        if purpose in SPECIAL_PURPOSES:
            sample_file = sample_map.get(purpose)
        else:
            two_labels = len(slide_spec.get('section_titles', [])) == 2
            sample_file = sample_map.get('dual' if two_labels else 'single')
        if not sample_file:
            raise ValueError(f'P{i+1}: {template_id} 缺少 {purpose} 所需样板')
        dest, _, _ = duplicate_slide(unpack_dir, sample_file)
        new_slide_files.append(dest)
        fill_slide(unpack_dir, dest, slide_spec, style_pool, template_id=template_id)

    # 删除所有样板页(只保留新生成的)
    remove_slide_files(unpack_dir, set(new_slide_files))

    # potx → pptx 转换: 把 Content_Types 里 presentation.xml 的模板类型改为演示文稿类型
    # (否则 PowerPoint/Keynote 识别为模板, 双击打不开)
    convert_template_to_presentation(unpack_dir)
    strip_notes_master(unpack_dir)
    prune_orphan_parts(unpack_dir)


ICON_NAMES = frozenset({
    'cpu', 'server', 'database', 'network', 'messages-square',
    'chart-no-axes-combined', 'wallet', 'shield-check', 'gauge', 'headset',
    'workflow', 'users', 'landmark', 'factory', 'lightbulb', 'zap',
})


def validate_icon_catalog():
    root = Path(__file__).resolve().parent.parent / 'assets' / 'icons'
    return all((root / f'{name}.png').is_file() and (root / f'{name}.png').stat().st_size > 400
               for name in ICON_NAMES) and (root / 'LICENSE').is_file()


def post_process_card_icons(pptx_path, slides_spec, *, document=None):
    """Place a small, pre-rendered warm accent beside selected classic-card titles."""
    cards_with_icons = [(i, s) for i, s in enumerate(slides_spec)
                        if s.get('purpose') == 'cards' and any(c.get('icon') for c in s.get('cards', []))]
    if not cards_with_icons:
        return 0
    if not validate_icon_catalog():
        raise ValueError('内置卡片图标资源缺失或不完整。')
    try:
        from pptx import Presentation
        from pptx.util import Emu
    except ImportError as exc:
        raise ValueError('插入内置图标需要 python-pptx。') from exc
    prs = document if document is not None else Presentation(str(pptx_path))
    size = 245000
    inserted = 0
    for slide_index, spec in cards_with_icons:
        slide = prs.slides[slide_index]
        banner_h = _banner_height(spec.get('banner'))
        page_h = _card_page_height(spec, prs.slide_width, prs.slide_height, banner_h)
        slots = _card_slots(spec['cards'], spec.get('layout', ''), prs.slide_width, page_h,
                            banner_h, spec.get('_guide_margin', 457200))
        for card, slot in zip(spec['cards'], slots):
            icon = card.get('icon')
            if not icon:
                continue
            path = Path(__file__).resolve().parent.parent / 'assets' / 'icons' / f'{icon}.png'
            x = slot.x + 100000
            y = slot.y + (slot.heading - size) // 2
            picture = slide.shapes.add_picture(str(path), Emu(x), Emu(y), Emu(size), Emu(size))
            picture.name = f'预制图标 {icon} [D]'
            inserted += 1
    if document is None:
        prs.save(pptx_path)
    return inserted


def _grid_card(slide, item, box):
    from pptx.oxml import parse_xml
    slot = CardSlot(*box.emu(), item['title'], 456840)
    blocks = [{'lvl': 'h3', 'text': point['label'] + '：' + point['text']} for point in item['points']]
    tree = ET.Element('shapes')
    add_card(tree, slide.shapes._next_shape_id, slot, blocks, DEFAULT_STYLE_POOL, None)
    for child in tree:
        slide.shapes._spTree.insert_element_before(parse_xml(ET.tostring(child)), 'p:extLst')
    if item.get('icon'):
        picture = Path(__file__).resolve().parents[1] / 'assets/icons' / (item['icon'] + '.png')
        shape = slide.shapes.add_picture(str(picture),slot.x+100000,slot.y+105920,245000,245000)
        shape.name = '预制图标 ' + item['icon']


def _finish_deck(out_path, slides_spec, chart_pages, template_map):
    from pptx import Presentation
    document = Presentation(out_path) if template_map is not None else None
    if any(s['purpose'] in ANALYSIS_PURPOSES for s in slides_spec):
        post_process_analysis_layouts(out_path, slides_spec, document=document)
    expected = sum(bool(item.get('image')) for slide in slides_spec
                   for item in [slide, *(slide.get('cards') or [])])
    if expected:
        count = post_process_images(out_path, slides_spec, warn=log, document=document)
        if count != expected:
            raise ValueError(f'原图 {expected} 张，实际插入 {count} 张，请检查图片文件和版式。')
    if document is None:
        normalize_with_libreoffice(out_path)
    if chart_pages:
        post_process_charts(out_path, chart_pages, document=document)
    if any(s['purpose']=='compose' for s in slides_spec):
        if document is None:
            raise ValueError('组合页仅适用于 A 或 B 内置母版。')
        for slide, spec in zip(document.slides,slides_spec):
            if 'grid' in spec:
                grid.draw(slide, spec, _banner_height(spec.get('banner')), _normalize_axis_ids, _grid_card, _draw_chart)
            elif spec['purpose']=='compose':
                composition.draw(slide,spec,_banner_height(spec.get('banner')),_normalize_axis_ids)
    if any(s.get('comparison') for s in slides_spec):
        if document is None:
            document = Presentation(out_path)
        for slide, spec in zip(document.slides, slides_spec):
            if spec.get('comparison'):
                composition.draw_comparison(slide, spec, document.slide_width, document.slide_height)
    post_process_card_icons(out_path, slides_spec, document=document)
    _finalize_page_numbers(out_path, slides_spec, template_map, document=document)
    if document is None:
        document = Presentation(out_path)
    protect_editing(document)
    document.save(out_path)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=f"CTUT-PPT-Master 生成引擎 v{VERSION}")
    ap.add_argument("--version", action="version", version=f"CTUT-PPT-Master {VERSION}")
    ap.add_argument("--template", required=True, help="A 左红签版、B 右上5G版，或 potx/pptx 路径")
    ap.add_argument("--map", help="自定义模板映射路径，内置 A/B 自动匹配")
    ap.add_argument("--outline", required=True, help="文案大纲 JSON 路径")
    ap.add_argument("--out", default="", help="输出 pptx 路径；--density-check-only 时可省略")
    ap.add_argument("--keep-unpack", action="store_true", help="保留解包目录(调试)")
    ap.add_argument("--density-check-only", action="store_true", help="仅执行 outline 页面密度/容量预检；失败时退出码非零")
    ap.add_argument("--allow-low-density", action="store_true", help="仅允许低密度，仍校验容量和结构")
    ap.add_argument("--strict-outline", action="store_true", help="outline 结构/数据及密度 warning 按错误处理")
    args = ap.parse_args()
    if not args.out and not args.density_check_only:
        ap.error("--out is required unless --density-check-only is used")
    try:
        generate(args.template, args.map, args.outline, args.out,
                 args.keep_unpack, args.allow_low_density, args.density_check_only,
                 args.strict_outline)
    except (ValueError, OSError) as exc:
        ap.error(str(exc))
