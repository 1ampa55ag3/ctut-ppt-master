#!/usr/bin/env python3
"""
CTUT-PPT-Master 模板解析器 (Phase 0)

功能: 解包 potx/pptx → 扫描所有 slideLayout / slideMaster 的占位符与各层级文本样式
      → 输出 template-map.json 映射表(版式/占位符/层级样式)

这是"让模板控制各层级文字样式"的前提:
  - 占位符位置/类型/索引 → 决定往哪填
  - txStyles 的 lvl1pPr~lvl9pPr → 决定每级文字的字体/字号/颜色/项目符号
  - 生成时只填文字、用 <a:pPr lvl="N"> 控层级, 不写显式 rPr → 样式由模板说了算

用法:
  python template_inspect.py <potx_or_pptx> [--out template-map.json] [--unpack-dir <dir>]

输出 JSON 结构:
{
  "source": "xxx.potx",
  "slide_size": {"cx": 12192000, "cy": 6858000},
  "masters": [ { "file": "slideMaster1.xml", "name": "...", "txStyles": {...} } ],
  "layouts": [
    {
      "file": "slideLayout1.xml",
      "name": "标题幻灯片",
      "master": "slideMaster1.xml",
      "placeholders": [
        {
          "idx": 0, "type": "title", "name": "标题 1",
          "off": {"x":..., "y":...}, "ext": {"cx":..., "cy":...},
          "levels": [ {"lvl":0, "font":"微软雅黑", "size":44, "bold":true, "color":"0077BE", "bullet":""} ]
        }
      ],
      "inherit_txStyles": true   # 是否继承 master 的 txStyles
    }
  ],
  "sample_slides": [ ... ]  # 若是 pptx 且含已有页, 列出每页用了哪个 layout + 占位符内容
}
"""
import argparse
import json
import re
import sys
import zipfile
import shutil
from pathlib import Path
from template_names import template_key, resolve_template
from xml.etree import ElementTree as ET

# OOXML 命名空间
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
# 注册前缀, 使输出可读
for k, v in NS.items():
    ET.register_namespace(k, v)

PH_TYPE_MAP = {
    "title": "title", "ctrTitle": "title",
    "body": "body", "obj": "body", "txt": "body",
    "subTitle": "subtitle",
    "ftr": "footer", "sldNum": "slideNum", "dt": "date",
    "pic": "picture", "chart": "chart", "tbl": "table",
    "media": "media", "dgm": "diagram",
}


def emu_to_pt(emu):
    """EMU → pt (1pt = 12700 EMU)"""
    if emu is None:
        return None
    return round(int(emu) / 12700, 1)


def parse_color(rpr_or_solidfill):
    """从 rPr 或 solidFill 提取颜色 hex"""
    if rpr_or_solidfill is None:
        return None
    # <a:solidFill><a:srgbClr val="0077BE"/>
    sf = rpr_or_solidfill.find("a:solidFill", NS)
    if sf is not None:
        clr = sf.find("a:srgbClr", NS)
        if clr is not None:
            return clr.get("val").upper()
        sclr = sf.find("a:sysClr", NS)
        if sclr is not None:
            return sclr.get("lastClr", "").upper() or None
    # schemeClr 需查主题, 这里返回标记
    sf2 = rpr_or_solidfill.find("a:solidFill", NS)
    if sf2 is not None:
        sc = sf2.find("a:schemeClr", NS)
        if sc is not None:
            return f"scheme:{sc.get('val')}"
    return None


def parse_font(rpr):
    """从 rPr 提取字体/字号/加粗/颜色"""
    if rpr is None:
        return {}
    info = {}
    sz = rpr.get("sz")
    if sz:
        info["size"] = round(int(sz) / 100, 1)  # sz 单位 1/100 pt
    if rpr.get("b") == "1":
        info["bold"] = True
    if rpr.get("i") == "1":
        info["italic"] = True
    color = parse_color(rpr)
    if color:
        info["color"] = color
    # latin/ea/cs 字体
    for tag in ("a:latin", "a:ea", "a:cs"):
        f = rpr.find(tag, NS)
        if f is not None and f.get("typeface"):
            info[tag.split(":")[1]] = f.get("typeface")
    return info


def parse_bullet(pPr):
    """从 pPr 提取项目符号类型"""
    if pPr is None:
        return None
    if pPr.find("a:buNone", NS) is not None:
        return "none"
    buChar = pPr.find("a:buChar", NS)
    if buChar is not None:
        return f"char:{buChar.get('char')}"
    buAutoNum = pPr.find("a:buAutoNum", NS)
    if buAutoNum is not None:
        return f"autonum:{buAutoNum.get('type', 'arabicPeriod')}"
    buFont = pPr.find("a:buFont", NS)
    if buFont is not None:
        return f"font:{buFont.get('typeface')}"
    return None


def parse_txStyles(parent_el):
    """
    解析 <p:txStyles> 下的 bodyStyle/titleStyle/otherStyle 及其 lvlNpPr
    返回 {section: [ {lvl, ...font_info, bullet, indent, align} ]}
    """
    txs = parent_el.find("p:txStyles", NS)
    if txs is None:
        return {}
    result = {}
    for section in ("a:bodyStyle", "a:titleStyle", "a:otherStyle"):
        sec_el = txs.find(section, NS)
        if sec_el is None:
            continue
        sec_name = section.split(":")[1].replace("Style", "")
        levels = []
        # lvl1pPr ~ lvl9pPr
        for n in range(1, 10):
            lvl_el = sec_el.find(f"a:lvl{n}pPr", NS)
            if lvl_el is None:
                continue
            entry = {"lvl": n - 1}
            entry["align"] = lvl_el.get("algn")
            marL = lvl_el.get("marL")
            indent = lvl_el.get("indent")
            if marL:
                entry["marL_pt"] = emu_to_pt(marL)
            if indent:
                entry["indent_pt"] = emu_to_pt(indent)
            entry["bullet"] = parse_bullet(lvl_el)
            # defRPr (默认 run 属性)
            defrpr = lvl_el.find("a:defRPr", NS)
            if defrpr is not None:
                entry.update(parse_font(defrpr))
            levels.append(entry)
        result[sec_name] = levels
    return result


def parse_placeholder(sp):
    """解析单个 shape (占位符) 的关键信息"""
    nvSpPr = sp.find("p:nvSpPr", NS)
    if nvSpPr is None:
        return None
    cNvPr = nvSpPr.find("p:cNvPr", NS)
    name = cNvPr.get("name", "") if cNvPr is not None else ""
    nvPr = nvSpPr.find("p:nvPr", NS)
    ph = nvPr.find("p:ph", NS) if nvPr is not None else None
    if ph is None:
        return None  # 非占位符(自由文本框), 跳过
    ph_type = ph.get("type", "obj")
    ph_idx = ph.get("idx")
    sz = ph.get("sz")  # placeholder size (full/half/quarter)
    ph_orient = ph.get("orient")

    info = {
        "name": name,
        "type": PH_TYPE_MAP.get(ph_type, ph_type),
        "raw_type": ph_type,
        "idx": int(ph_idx) if ph_idx is not None else None,
    }
    if sz:
        info["ph_sz"] = sz
    if ph_orient and ph_orient != "horz":
        info["orient"] = ph_orient

    # 位置和尺寸 spPr/xfrm
    spPr = sp.find("p:spPr", NS)
    if spPr is not None:
        xfrm = spPr.find("a:xfrm", NS)
        if xfrm is not None:
            off = xfrm.find("a:off", NS)
            ext = xfrm.find("a:ext", NS)
            if off is not None:
                info["off"] = {"x": int(off.get("x", 0)), "y": int(off.get("y", 0))}
            if ext is not None:
                info["ext"] = {"cx": int(ext.get("cx", 0)), "cy": int(ext.get("cy", 0))}

    # 占位符内已有的文本样式的各层级 (txBody > lstStyle > lvlNpPr)
    txBody = sp.find("p:txBody", NS)
    levels = []
    if txBody is not None:
        lstStyle = txBody.find("a:lstStyle", NS)
        if lstStyle is not None:
            for n in range(1, 10):
                lvl_el = lstStyle.find(f"a:lvl{n}pPr", NS)
                if lvl_el is None:
                    continue
                entry = {"lvl": n - 1}
                entry["align"] = lvl_el.get("algn")
                marL = lvl_el.get("marL")
                indent = lvl_el.get("indent")
                if marL:
                    entry["marL_pt"] = emu_to_pt(marL)
                if indent:
                    entry["indent_pt"] = emu_to_pt(indent)
                entry["bullet"] = parse_bullet(lvl_el)
                defrpr = lvl_el.find("a:defRPr", NS)
                if defrpr is not None:
                    entry.update(parse_font(defrpr))
                levels.append(entry)
        # 也提取占位符里已有的示例文字 (帮助识别占位符用途)
        paras = txBody.findall("a:p", NS)
        sample_texts = []
        for p_el in paras[:3]:
            texts = "".join(t.text or "" for t in p_el.findall(".//a:t", NS))
            if texts.strip():
                sample_texts.append(texts.strip()[:40])
        if sample_texts:
            info["sample_text"] = sample_texts
    if levels:
        info["levels"] = levels
    return info


def parse_layout(layout_path, master_file_for_layout):
    """解析单个 slideLayout"""
    tree = ET.parse(layout_path)
    root = tree.getroot()
    # layout 名称在 cSld/name 属性
    name = root.find("p:cSld", NS).get("name", "") if root.find("p:cSld", NS) is not None else ""
    placeholders = []
    for sp in root.findall(".//p:sp", NS):
        ph = parse_placeholder(sp)
        if ph:
            placeholders.append(ph)
    # layout 自己的 txStyles (可选, 多数继承 master)
    own_txs = parse_txStyles(root)
    return {
        "file": layout_path.name,
        "name": name,
        "master": master_file_for_layout,
        "placeholders": placeholders,
        "own_txStyles": own_txs if own_txs else None,
    }


def parse_master(master_path):
    tree = ET.parse(master_path)
    root = tree.getroot()
    name = ""
    csld = root.find("p:cSld", NS)
    if csld is not None:
        name = csld.get("name", "")
    txs = parse_txStyles(root)
    return {"file": master_path.name, "name": name, "txStyles": txs}


def resolve_layout_master_relationship(unpacked_dir, layout_file):
    """从 slideLayoutN.xml.rels 找到它依赖的 slideMaster"""
    rels_path = unpacked_dir / "ppt" / "slideLayouts" / "_rels" / f"{layout_file}.rels"
    if not rels_path.exists():
        return None
    txt = rels_path.read_text(encoding="utf-8")
    m = re.search(r'Target="\.\./slideMasters/(slideMaster\d+\.xml)"', txt)
    return m.group(1) if m else None


def infer_lvl(ppr_attrs, rpr_attrs):
    """根据段落 pPr/rPr 推断层级标签: h1/h2/h3/body/heading"""
    if not ppr_attrs or (not ppr_attrs.get("buChar") and not ppr_attrs.get("buNone")
                         and "marL" not in ppr_attrs):
        # 无项目符号且无缩进 → 正文或大标题(靠对齐+加粗区分)
        if ppr_attrs.get("algn") == "ctr" and rpr_attrs.get("bold") and rpr_attrs.get("color"):
            return "heading"  # 居中加粗有色=大标题(如 slide6 文本框3)
        return "body"
    bu = ppr_attrs.get("buChar")
    if bu == "—":
        return "h3"
    if rpr_attrs.get("bold") and rpr_attrs.get("color"):
        return "h1"  # 加粗有色=一级要点
    return "h2"


def para_snapshot(p_el):
    """提取一个 <a:p> 段落的样式快照.
    返回 {text, pPr(可读属性), rPr(可读指纹), pPr_xml(原始XML), rPr_xml(原始XML), lvl_hint}
    generate.py 克隆段落时直接复用 pPr_xml/rPr_xml, 100% 还原模板样式.
    """
    snap = {"text": "", "pPr": {}, "rPr": {}}
    ppr = p_el.find("a:pPr", NS)
    ppr_attrs = {}
    if ppr is not None:
        for k in ("algn", "marL", "indent", "lvl"):
            if ppr.get(k):
                ppr_attrs[k] = ppr.get(k)
        ln = ppr.find("a:lnSpc/a:spcPct", NS)
        if ln is not None:
            ppr_attrs["lnSpc_pct"] = ln.get("val")
        buf = ppr.find("a:buFont", NS)
        if buf is not None:
            ppr_attrs["buFont"] = buf.get("typeface")
        buc = ppr.find("a:buChar", NS)
        if buc is not None:
            ppr_attrs["buChar"] = buc.get("char")
        if ppr.find("a:buNone", NS) is not None:
            ppr_attrs["buNone"] = True
        snap["pPr"] = ppr_attrs
        snap["pPr_xml"] = ET.tostring(ppr, encoding="unicode").strip()
    runs = p_el.findall("a:r", NS)
    text = "".join((t.text or "") for r in runs for t in r.findall("a:t", NS))
    snap["text"] = text.strip()
    rpr = runs[0].find("a:rPr", NS) if runs else p_el.find("a:endParaRPr", NS)
    if rpr is not None:
        snap["rPr_xml"] = ET.tostring(rpr, encoding="unicode").strip()
        snap["rPr"] = parse_font(rpr)
    snap["lvl_hint"] = infer_lvl(ppr_attrs, snap["rPr"])
    return snap


def parse_slide_shapes(slide_path):
    """解析单个 slide 的所有 shape(占位符+自由文本框), 输出统一结构与段落样式快照."""
    tree = ET.parse(slide_path)
    root = tree.getroot()
    shapes = []
    for sp in root.findall(".//p:sp", NS):
        nvSpPr = sp.find("p:nvSpPr", NS)
        if nvSpPr is None:
            continue
        cNvPr = nvSpPr.find("p:cNvPr", NS)
        name = cNvPr.get("name", "") if cNvPr is not None else ""
        ph = nvSpPr.find("p:nvPr/p:ph", NS)
        kind = "placeholder" if ph is not None else "textbox"
        info = {
            "kind": kind,
            "name": name,
            "type": PH_TYPE_MAP.get(ph.get("type", "obj"), ph.get("type", "obj")) if ph is not None else None,
            "raw_type": ph.get("type") if ph is not None else None,
            "idx": int(ph.get("idx")) if ph is not None and ph.get("idx") else None,
        }
        # 位置尺寸
        spPr = sp.find("p:spPr", NS)
        if spPr is not None:
            xfrm = spPr.find("a:xfrm", NS)
            if xfrm is not None:
                off = xfrm.find("a:off", NS)
                ext = xfrm.find("a:ext", NS)
                if off is not None:
                    info["off"] = {"x": int(off.get("x", 0)), "y": int(off.get("y", 0))}
                if ext is not None:
                    info["ext"] = {"cx": int(ext.get("cx", 0)), "cy": int(ext.get("cy", 0))}
        # 段落快照
        txBody = sp.find("p:txBody", NS)
        paras = []
        if txBody is not None:
            for p_el in txBody.findall("a:p", NS):
                paras.append(para_snapshot(p_el))
        info["paragraphs"] = paras
        # 汇总该 shape 提供的层级(便于 generate.py 选样板)
        lvls = sorted({p["lvl_hint"] for p in paras if p["lvl_hint"]})
        if lvls:
            info["provides_lvls"] = lvls
        shapes.append(info)
    return shapes


def parse_sample_slides(unpacked_dir):
    """列出已有页: 用了哪个 layout + 每个 shape 的段落样式快照(含原始XML).
    这是 generate.py '复制样板页+替换文字保样式+克隆段落' 的依据.
    """
    slides_dir = unpacked_dir / "ppt" / "slides"
    if not slides_dir.exists():
        return []
    out = []
    for slide_file in sorted(slides_dir.glob("slide*.xml")):
        rels_path = slides_dir / "_rels" / f"{slide_file.name}.rels"
        layout = None
        if rels_path.exists():
            m = re.search(r'Target="\.\./slideLayouts/(slideLayout\d+\.xml)"',
                          rels_path.read_text(encoding="utf-8"))
            layout = m.group(1) if m else None
        shapes = parse_slide_shapes(slide_file)
        # 用途推断(用于场景->样板页映射)
        purpose = guess_slide_purpose(slide_file.name, shapes)
        out.append({"file": slide_file.name, "layout": layout,
                    "purpose": purpose, "shapes": shapes})
    return out


def guess_slide_purpose(slide_file, shapes):
    """根据 shape 构成推断样板页用途: cover/section/single/dual/style-sample/other"""
    kinds = [s["kind"] for s in shapes]
    txt_count = kinds.count("textbox")
    ph_types = [s["type"] for s in shapes if s["type"]]
    has_title = "title" in ph_types
    body_count = ph_types.count("body")
    # slide6 这类: 含多个文本框且提供 h1/h2/h3 层级 → 样式样板页
    provides = []
    for s in shapes:
        provides.extend(s.get("provides_lvls", []))
    if {"h1", "h2", "h3"} <= set(provides) or (txt_count >= 2 and "heading" in provides):
        return "style-sample"
    if txt_count >= 4 and not has_title:
        return "cover"
    if has_title and body_count >= 2:
        return "dual"
    if has_title and body_count == 1:
        return "single"
    if body_count >= 2 and not has_title:
        return "section"
    return "other"


def infer_template_id(template_path):
    """按模板文件名推断 template_id: WRKJ-N / CTUT / default.
    generate.py 据此分派样板页映射、目录样式、标题落位等模板专属逻辑.
    """
    key = template_key(template_path)
    if key:
        return key
    stem = Path(template_path).stem.upper()
    if "WRKJ" in stem:
        return "WRKJ-N"
    if "CTUT" in stem:
        return "CTUT"
    return "default"


def fix_sample_purposes(sample_slides, template_id):
    """修正 template_inspect 启发式误判的 purpose(按模板版式特征).

    WRKJ-N.potx 4 样板页探测全误判(slide1=section实为cover, slide2=style-sample实为toc,
    slide3/4=other实为single/section), 按 layout 名 + shape 构成纠正:
      slideLayout1(1_标题页)            → cover    (body#10主标题+body#12落款)
      slideLayout2(2_仅标题) + 多文本框 → toc      (序号方框+章节横框, 4行)
      slideLayout2(2_仅标题) + 仅title  → single   (内容页)
      slideLayout3(2_竖排标题与文本)    → section  (封底"恳请批评指正")
      slideLayout4(1_5G尾页)            → 5g-tail  (5G Logo 背景尾页)
    CTUT 的 purpose 纠正在 generate.py 的 build_sample_map 里做, 此处不动.
    """
    if template_id != "WRKJ-N":
        return sample_slides
    for s in sample_slides:
        lay = s.get("layout", "") or ""
        shapes = s.get("shapes", [])
        n_txt = sum(1 for sh in shapes if sh.get("kind") == "textbox")
        if "slideLayout1" in lay:
            s["purpose"] = "cover"
        elif "slideLayout3" in lay:
            s["purpose"] = "section"
        elif "slideLayout4" in lay:
            s["purpose"] = "5g-tail"
        elif "slideLayout2" in lay:
            s["purpose"] = "toc" if n_txt >= 4 else "single"
    return sample_slides


def get_slide_size(unpacked_dir):
    pres = unpacked_dir / "ppt" / "presentation.xml"
    if not pres.exists():
        return None
    tree = ET.parse(pres)
    root = tree.getroot()
    sldSz = root.find("p:sldSz", NS)
    if sldSz is not None:
        return {"cx": int(sldSz.get("cx", 0)), "cy": int(sldSz.get("cy", 0))}
    return None


def inspect(template_path, out_path=None, unpack_dir=None, keep_unpack=False):
    template_path = Path(template_path)
    if template_key(template_path):
        template_path, _ = resolve_template(template_path)
    if not template_path.exists():
        print(f"❌ 模板不存在: {template_path}", file=sys.stderr)
        sys.exit(1)
    if template_path.stat().st_size == 0:
        print(f"❌ 模板文件为 0 字节(空文件), 无法解析: {template_path}", file=sys.stderr)
        sys.exit(2)

    # potx 也按 zip 解包 (OOXML 结构相同)
    if unpack_dir is None:
        unpack_dir = template_path.parent / f".unpacked_{template_path.stem}"
    unpack_dir = Path(unpack_dir)
    if unpack_dir.exists():
        shutil.rmtree(unpack_dir)
    unpack_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(template_path, "r") as zf:
        zf.extractall(unpack_dir)

    slide_size = get_slide_size(unpack_dir)

    # masters
    masters_dir = unpacked_dir_within = unpack_dir / "ppt" / "slideMasters"
    masters = []
    if masters_dir.exists():
        for mf in sorted(masters_dir.glob("slideMaster*.xml")):
            masters.append(parse_master(mf))

    # layouts
    layouts_dir = unpack_dir / "ppt" / "slideLayouts"
    layouts = []
    if layouts_dir.exists():
        for lf in sorted(layouts_dir.glob("slideLayout*.xml")):
            master_file = resolve_layout_master_relationship(unpack_dir, lf.name)
            layouts.append(parse_layout(lf, master_file))

    sample_slides = parse_sample_slides(unpack_dir)
    template_id = infer_template_id(template_path)
    sample_slides = fix_sample_purposes(sample_slides, template_id)

    result = {
        "source": str(template_path),
        "template_id": template_id,
        "slide_size": slide_size,
        "masters": masters,
        "layouts": layouts,
        "sample_slides": sample_slides,
        "_meta": {
            "layouts_count": len(layouts),
            "masters_count": len(masters),
            "sample_slides_count": len(sample_slides),
            "note": "生成时按 layout.file 选版式; 占位符按 type+idx 定位; "
                    "层级样式查 levels(占位符自带) 或 master.txStyles; "
                    "填文字用 a:pPr lvl=N 控层级, 不写显式 rPr 以保留模板样式.",
        },
    }

    out_path = Path(out_path) if out_path else template_path.with_suffix(".template-map.json")
    out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"✅ 模板解析完成: {out_path}")
    print(f"   版式数: {len(layouts)} | 母版数: {len(masters)} | 样例页: {len(sample_slides)}")
    # 打印速览
    print("\n── 版式速览 ──")
    for lay in layouts:
        ph_summary = ", ".join(f"{p['type']}#{p['idx']}" for p in lay["placeholders"])
        print(f"  {lay['file']:22s} [{lay['name']}]  占位符: {ph_summary}")
    if masters:
        print("\n── 母版层级样式 ──")
        for m in masters:
            for sec, lvls in (m.get("txStyles") or {}).items():
                if lvls:
                    print(f"  {m['file']} > {sec}: {len(lvls)}级 "
                          f"(lvl0 字号={lvls[0].get('size')}, 色={lvls[0].get('color')}, "
                          f"字={lvls[0].get('latin') or lvls[0].get('ea')})")

    if sample_slides:
        print("\n── 样板页速览(场景→样板映射依据) ──")
        for s in sample_slides:
            lvls = sorted({lv for sh in s["shapes"] for lv in sh.get("provides_lvls", [])})
            shape_summary = ", ".join(
                f"{'PH' if sh['kind']=='placeholder' else 'TXT'}"
                f"{sh.get('type') or ''}#{sh.get('idx','')}"
                f"{'/'+':'.join(sh.get('provides_lvls',[])) if sh.get('provides_lvls') else ''}"
                for sh in s["shapes"])
            print(f"  {s['file']:12s} purpose={s['purpose']:12s} layout={s['layout']} "
                  f"lvls={lvls}")
            print(f"               shapes: {shape_summary}")

    if not keep_unpack:
        shutil.rmtree(unpack_dir)
    return result


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="CTUT-PPT-Master 模板解析器")
    ap.add_argument("template", help="potx 或 pptx 模板文件路径")
    ap.add_argument("--out", default=None, help="输出 JSON 路径(默认同目录 .template-map.json)")
    ap.add_argument("--unpack-dir", default=None, help="解包临时目录")
    ap.add_argument("--keep-unpack", action="store_true", help="保留解包目录(调试用)")
    args = ap.parse_args()
    inspect(args.template, args.out, args.unpack_dir, args.keep_unpack)
