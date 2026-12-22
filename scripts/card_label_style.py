#!/usr/bin/env python3
"""卡片正文“小标题：”红色加粗后处理（CTUT-PPT-Master 配套脚本）.

用法: python3 card_label_style.py <pptx文件>   （直接覆写原文件）

对每张卡片正文（形状名以“卡片正文”开头）的每个段落：
  整段文本匹配 ^(2~8字)：(.+)$ → 把“小标题：”部分设为加粗＋电信红(C00000)，内容保持原样式。

"""
import copy
import re
import sys

from pptx import Presentation
from pptx.oxml.ns import qn
from theme_tokens import TELECOM_RED

LABEL_RE = re.compile(r"^([^：\s]{2,8})：(.+)$", re.S)
LABEL_COLOR = TELECOM_RED


def set_label_style(r_el, is_label=True, color=LABEL_COLOR):
    """把 run 设为加粗＋LABEL_COLOR，保留字体等其他属性；solidFill 须位于 latin/ea 等元素之前。"""
    rPr = r_el.find(qn("a:rPr"))
    if rPr is None:
        rPr = r_el.makeelement(qn("a:rPr"), {})
        r_el.insert(0, rPr)
    rPr.set("b", "1" if is_label else "0")
    for sf in rPr.findall(qn("a:solidFill")):
        rPr.remove(sf)
    sf = rPr.makeelement(qn("a:solidFill"), {})
    sf.append(rPr.makeelement(qn("a:srgbClr"), {"val": color if is_label else "000000"}))
    anchors = {qn(f"a:{t}") for t in (
        "effectLst", "uFillTx", "uFill", "latin", "ea", "cs", "sym",
        "hlinkClick", "hlinkMouseOver")}
    pos = len(rPr)
    for i, child in enumerate(rPr):
        if child.tag in anchors:
            pos = i
            break
    rPr.insert(pos, sf)


def process_paragraph(p, color=LABEL_COLOR):
    runs = p.runs
    if not runs:
        return False
    full = ''.join(run.text for run in runs)
    match = LABEL_RE.match(full)
    if not match:
        return False
    remaining = match.start(2)
    for run in runs:
        length = len(run.text)
        if 0 < remaining < length:
            tail = copy.deepcopy(run._r)
            tail.find(qn('a:t')).text = run.text[remaining:]
            run.text = run.text[:remaining]
            run._r.addnext(tail)
            set_label_style(tail, False)
        set_label_style(run._r, remaining > 0, color)
        remaining -= length
    return True


def style_cards(prs):
    count = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame or not shape.name.startswith(('卡片正文', '分栏正文', '流程补充说明')):
                continue
            for paragraph in shape.text_frame.paragraphs:
                square = paragraph._p.xpath('./a:pPr/a:buFont[@typeface="Wingdings"]')
                black = square or shape.name.startswith(('分栏正文', '流程补充说明'))
                count += process_paragraph(paragraph, '000000' if black else LABEL_COLOR)
    return count


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else "output.pptx"
    prs = Presentation(src)
    n = style_cards(prs)
    prs.save(src)
    print(f"处理段落数: {n}")


if __name__ == "__main__":
    main()
