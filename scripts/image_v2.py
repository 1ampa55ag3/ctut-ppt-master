#!/usr/bin/env python3
"""python-pptx post-processing for reliable page and card images."""
from pathlib import Path
import io
import re

VALID_POSITIONS = {"left", "right", "full", "contain", "cover"}
VALID_FITS = {"contain", "cover"}
CARD_BORDER_INDEX_RE = re.compile(r"卡片边框-原始索引-(\d+)$")


def _prepared_image(src):
    from PIL import Image
    path = Path(src)
    if not path.exists() or not path.is_file():
        raise ValueError(f"image does not exist: {path}")
    if path.stat().st_size < 64:
        raise ValueError(f"image file is too small: {path}")
    try:
        im = Image.open(path)
        im.load()
    except Exception as exc:
        raise ValueError(f"invalid image: {path}: {exc}") from exc
    if im.width < 16 or im.height < 16:
        raise ValueError(f"image dimensions too small: {im.width}x{im.height}")
    if im.format in ("PNG", "JPEG"):
        return str(path), im.size
    buf = io.BytesIO()
    if im.mode not in ("RGB", "RGBA"):
        im = im.convert("RGBA")
    im.save(buf, format="PNG")
    buf.seek(0)
    return buf, im.size


def _crop_for_cover(iw, ih, bw, bh):
    """Return symmetric python-pptx crop fractions for a cover fit."""
    if min(iw, ih, bw, bh) <= 0:
        raise ValueError("image and target dimensions must be positive")
    image_ratio, box_ratio = iw / ih, bw / bh
    if image_ratio > box_ratio:
        shown = box_ratio / image_ratio
        crop = (1 - shown) / 2
        return crop, 0, crop, 0
    shown = image_ratio / box_ratio
    crop = (1 - shown) / 2
    return 0, crop, 0, crop


def _validated_fit(image):
    fit = str(image.get("fit") or "contain").lower()
    if fit not in VALID_FITS:
        raise ValueError(f"unsupported image fit {fit!r}; expected contain or cover")
    return fit


def side_image_height(image, width, height):
    from PIL import Image
    if image.get('fit', 'contain') == 'cover':
        return height
    with Image.open(image['src']) as src:
        return min(height, round(width * src.height / src.width) + (220000 if image.get('caption') else 0))


def _page_image_box(image, page_w, page_h, margin=None):
    """Resolve a page image spec to ``(x, y, w, h, fit)`` without mutating it."""
    position = str(image.get("position") or image.get("layout") or "right").lower()
    if position not in VALID_POSITIONS:
        raise ValueError(
            f"unsupported image position {position!r}; expected left, right, full, contain, or cover")
    fit = str(image.get("fit") or (position if position in VALID_FITS else "contain")).lower()
    if fit not in VALID_FITS:
        raise ValueError(f"unsupported image fit {fit!r}; expected contain or cover")

    if margin is None:
        margin = int(page_w * .045)
    top, bottom = int(page_h * .18), int(page_h * .055)
    if position == "full":
        box = (0, 0, page_w, page_h)
    elif position in ("left", "right"):
        width = (page_w - 2 * margin - 360000) // 2
        x = margin if position == 'left' else page_w - margin - width
        box = (x, top, width, page_h - top - bottom)
    else:
        box = (margin, top, page_w - 2 * margin, page_h - top - bottom)
    return (*box, fit)


def add_image(slide, image, x, y, w, h):
    """Insert one image with deterministic contain/cover, alt text, and caption geometry."""
    from pptx.util import Emu, Pt
    if not isinstance(image, dict) or not image.get("src"):
        raise ValueError("image.src is required")
    if min(w, h) <= 0:
        raise ValueError(f"invalid image box {w}x{h}")

    fit = _validated_fit(image)
    data, (iw, ih) = _prepared_image(image["src"])
    caption = image.get("caption")
    caption_h = min(220000, max(0, h // 4)) if caption else 0
    picture_h = h - caption_h
    if picture_h <= 0:
        raise ValueError("image box is too short for its caption")

    if fit == "cover":
        pic = slide.shapes.add_picture(data, Emu(x), Emu(y), Emu(w), Emu(picture_h))
        (pic.crop_left, pic.crop_top,
         pic.crop_right, pic.crop_bottom) = _crop_for_cover(iw, ih, w, picture_h)
    else:
        scale = min(w / iw, picture_h / ih)
        pw, ph = int(iw * scale), int(ih * scale)
        pic = slide.shapes.add_picture(
            data, Emu(x + (w - pw) // 2), Emu(y + (picture_h - ph) // 2), Emu(pw), Emu(ph))

    if image.get('position') == 'left':
        pic.left = x
    elif image.get('position') == 'right':
        pic.left = x + w - pic.width
    alt = image.get("alt") or caption or "Custom image"
    try:
        pic._element._pic.nvPicPr.cNvPr.set("descr", str(alt))
    except Exception:
        try:
            pic._element.xpath(".//p:cNvPr")[0].set("descr", str(alt))
        except Exception:
            pass

    if caption:
        tb = slide.shapes.add_textbox(
            pic.left, Emu(pic.top + pic.height), pic.width, Emu(caption_h))
        tb.name = "图片说明"
        tb.text_frame.text = str(caption)
        for run in tb.text_frame.paragraphs[0].runs:
            run.font.size, run.font.name = Pt(9), "微软雅黑"
    return pic


def _card_borders_by_original_index(slide):
    """Bind generated card borders by original outline index, with legacy order fallback."""
    borders = [s for s in slide.shapes if "卡片边框" in str(s.name)]
    ordered = sorted(borders, key=lambda s: (s.top, s.left))
    indexed, unindexed = {}, []
    for border in ordered:
        match = CARD_BORDER_INDEX_RE.search(str(border.name))
        if match:
            indexed[int(match.group(1))] = border
        else:
            unindexed.append(border)
    for index, border in enumerate(unindexed):
        indexed.setdefault(index, border)
    return indexed


def post_process_images(pptx_path, slides_spec, warn=print, *, document=None):
    from pptx import Presentation
    prs = document if document is not None else Presentation(pptx_path)
    page_w, page_h = prs.slide_width, prs.slide_height
    inserted = 0
    for idx, spec in enumerate(slides_spec):
        if idx >= len(prs.slides):
            break
        slide = prs.slides[idx]
        image = spec.get("image")
        if isinstance(image, dict) and image.get("src"):
            try:
                # A full-width image on a branded slide fills the content area.
                if image.get('position') == 'full' and slide.slide_layout.name.startswith(('A3 ', 'A4 ', 'B2 ')):
                    image = dict(image, position='contain')
                x, y, w, h, fit = _page_image_box(image, page_w, page_h, spec.get('_guide_margin'))
                if spec.get('banner'):
                    banner = next((s for s in slide.shapes if s.name.startswith('横幅总结句')), None)
                    if banner is not None:
                        top = max(y, banner.top + banner.height + 216000)
                        h -= top - y
                        y = top
                normalized = dict(image, fit=fit)
                columns = [s for s in slide.shapes if s.name.startswith('正文内容')]
                if columns and image.get('position') in ('left', 'right'):
                    y, h = columns[0].top, columns[0].height
                    h = side_image_height(normalized, w, h)
                add_image(slide, normalized, x, y, w, h)
                inserted += 1
            except ValueError as exc:
                warn(f"WARNING image P{idx + 1}: {exc}")

        cards = spec.get("cards") or []
        borders = _card_borders_by_original_index(slide) if cards else {}
        for card_index, card in enumerate(cards):
            image = card.get("image") if isinstance(card, dict) else None
            if not isinstance(image, dict) or not image.get("src"):
                continue
            border = borders.get(card_index)
            if border is None:
                warn(f"WARNING card image P{idx + 1} C{card_index + 1}: card border not found")
                continue
            body = next((s for s in slide.shapes if s.name.startswith('卡片正文')
                         and s.left == border.left and border.top < s.top < border.top + border.height), None)
            if body is not None and body.width < border.width:
                x = body.left + body.width
                y = body.top + 45720
                w = border.width - body.width - 60000
                h = body.height - 91440
            else:
                reserved = int(card.get('image_h') or border.height * .4)
                x, y = border.left + 60000, border.top + border.height - reserved + 30000
                w, h = border.width - 120000, reserved - 60000
            try:
                picture = add_image(slide, image, x, y, w, h)
                picture.name = f'卡片图片{card_index+1}'
                inserted += 1
            except ValueError as exc:
                warn(f"WARNING card image P{idx + 1} C{card_index + 1}: {exc}")
    if inserted and document is None:
        prs.save(pptx_path)
    return inserted
