#!/usr/bin/env python3
"""Export a selected PPTX slide with the same renderer used by the QA report."""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

from inspect_qa import find_soffice, slides_to_images
from layout_guard import protect_output


def main():
    parser = argparse.ArgumentParser(description='按放映顺序导出单页预览。')
    parser.add_argument('pptx', type=Path, nargs='?', default=Path('output.pptx'))
    parser.add_argument('png', type=Path, nargs='?', default=Path('preview.png'))
    parser.add_argument('slide', type=int, nargs='?', default=1)
    args = parser.parse_args()
    if args.slide < 1 or args.png.suffix.lower() != '.png':
        parser.error('页码需从 1 开始，预览文件后缀应为 .png。')
    protect_output(args.png, args.pptx)
    soffice = find_soffice()
    if not soffice:
        parser.error('预览需要 LibreOffice。')
    args.png.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=args.png.parent) as stage:
        images = slides_to_images(args.pptx, stage, soffice, page=args.slide, dpi=200)
        if len(images) != 1:
            parser.error('无法生成预览，请核对页码、文件和 PDFium 或 Poppler。')
        Path(images[0]).replace(args.png)
    print(f'预览图: {args.png}')


if __name__ == '__main__':
    main()
