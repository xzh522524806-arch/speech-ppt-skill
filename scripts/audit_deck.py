#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
keynote-mg-deck 全片自动化质检与 PIL 预览图抽检脚本
一键验证：
  1. OOXML 结构顺序 (<p:transition>/<mc:AlternateContent> 必须位于 <p:timing> 前)
  2. Morph 与 timing 零冲突
  3. 内嵌视频双保险配置 (showWhenStopped, bldLst, repeatCount)
  4. 高舞台底部安全区零越界 (默认 y + h <= 6.08 in)
  5. 正文与演讲者备注禁词扫描
  6. 导出指定页的 1600x900 预览图（带底部安全红虚线），供肉眼复检孤字与叠压
"""

import argparse
import math
import os
import sys
import zipfile
from io import BytesIO

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation

P_NS = '{http://schemas.openxmlformats.org/presentationml/2006/main}'


def pick_font_path() -> str:
    candidates = [
        '/System/Library/Fonts/STHeiti Medium.ttc',
        '/System/Library/Fonts/Hiragino Sans GB.ttc',
        '/Library/Fonts/Arial Unicode.ttf',
        '/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc',
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return ''


def render_preview(prs: Presentation, slide_nums: list, out_dir: str, safe_bottom_in: float):
    os.makedirs(out_dir, exist_ok=True)
    W, H = 1600, 900
    SX, SY = W / 13.333, H / 7.5
    font_path = pick_font_path()

    rendered = []
    for snum in slide_nums:
        if snum < 1 or snum > len(prs.slides):
            continue
        slide = prs.slides[snum - 1]
        bg = (255, 255, 255)
        try:
            rgb = slide.background.fill.fore_color.rgb
            bg = (rgb[0], rgb[1], rgb[2])
        except Exception:
            pass

        img = Image.new('RGB', (W, H), bg)
        draw = ImageDraw.Draw(img)

        # 绘制高舞台安全区红虚线
        safe_y = int(safe_bottom_in * SY)
        for x in range(0, W, 16):
            draw.line([(x, safe_y), (x + 8, safe_y)], fill=(230, 175, 175), width=1)

        for sh in slide.shapes:
            x = int((sh.left / 914400.0) * SX)
            y = int((sh.top / 914400.0) * SY)
            w = int((sh.width / 914400.0) * SX)
            h = int((sh.height / 914400.0) * SY)

            if sh.shape_type == 13:  # Picture
                try:
                    im = Image.open(BytesIO(sh.image.blob)).convert('RGBA')
                    im = im.resize((max(1, w), max(1, h)), Image.LANCZOS)
                    img.paste(im, (x, y), im)
                except Exception:
                    pass
                continue

            try:
                if sh.fill.type == 1:
                    c = sh.fill.fore_color.rgb
                    draw.rectangle([x, y, x + w, y + h], fill=(c[0], c[1], c[2]))
            except Exception:
                pass
            try:
                if sh.line.fill.type == 1:
                    c = sh.line.color.rgb
                    draw.rectangle([x, y, x + w, y + h], outline=(c[0], c[1], c[2]), width=2)
            except Exception:
                pass

            if sh.has_text_frame:
                cy = y + 4
                for p in sh.text_frame.paragraphs:
                    txt = p.text
                    if not txt:
                        cy += 10
                        continue
                    fs = 18
                    col = (22, 25, 32)
                    for r in p.runs:
                        if r.font.size:
                            fs = int(r.font.size.pt * (W / 960.0))
                        try:
                            if r.font.color and r.font.color.rgb:
                                rc = r.font.color.rgb
                                col = (rc[0], rc[1], rc[2])
                        except Exception:
                            pass
                        break
                    font = ImageFont.truetype(font_path, max(10, fs)) if font_path else ImageFont.load_default()
                    for sub_ln in txt.split('\n'):
                        line, lines = '', []
                        for ch in sub_ln:
                            if draw.textlength(line + ch, font=font) > max(20, w - 8) and line:
                                lines.append(line)
                                line = ch
                            else:
                                line += ch
                        lines.append(line)
                        for ln in lines:
                            if not ln:
                                cy += int(fs * 0.8)
                                continue
                            lw = draw.textlength(ln, font=font)
                            tx = x + 4
                            if p.alignment == 2:
                                tx = x + max(0, (w - lw) // 2)
                            elif p.alignment == 3:
                                tx = x + max(0, w - lw - 4)
                            draw.text((tx, cy), ln, fill=col, font=font)
                            cy += int(fs * 1.28)
                    cy += 6

        out_p = os.path.join(out_dir, f'S{snum:02d}.png')
        img.save(out_p)
        rendered.append(out_p)
    return rendered


def main():
    parser = argparse.ArgumentParser(description='Keynote MG Deck 全片自动化质检工具')
    parser.add_argument('--pptx', required=True, help='待检 PPTX 绝对路径')
    parser.add_argument('--safe-bottom-in', type=float, default=6.08, help='舞台安全区底边阈值（英寸，高舞台默认 6.08）')
    parser.add_argument('--forbidden', default='', help='逗号分隔的禁词列表')
    parser.add_argument('--preview-dir', default='', help='输出抽检 PNG 的目录')
    parser.add_argument('--preview-slides', default='', help='逗号分隔的抽检页码，如 1,8,14,26')
    args = parser.parse_args()

    prs = Presentation(args.pptx)
    forbidden = [w.strip() for w in args.forbidden.split(',') if w.strip()]

    with zipfile.ZipFile(args.pptx, 'r') as z:
        mp4s = [n for n in z.namelist() if n.endswith('.mp4')]

    xml_errors = []
    bottom_violations = []
    forbidden_hits = []
    video_report = []
    morph_slides = []

    for idx, slide in enumerate(prs.slides, 1):
        tags = [etree.QName(c).localname for c in slide._element]
        xml_str = etree.tostring(slide._element, encoding='unicode')

        # 1. XML 顺序校验
        if 'timing' in tags:
            t_idx = tags.index('timing')
            for pre in ('transition', 'AlternateContent'):
                if pre in tags and tags.index(pre) > t_idx:
                    xml_errors.append(f'S{idx:02d}: <{pre}> 出现在 <timing> 之后 ({tags})')

        # 2. Morph 校验
        if 'morph' in xml_str:
            morph_slides.append(f'S{idx:02d}')
            if 'timing' in tags and 'video' not in xml_str:
                xml_errors.append(f'S{idx:02d}: 纯 Morph 页存在冲突的 <timing> 节点')

        # 3. 视频双保险校验
        if 'video' in xml_str:
            has_show = 'showWhenStopped="1"' in xml_str
            has_loop = 'repeatCount="indefinite"' in xml_str
            has_bld  = 'bldLst' in xml_str
            delays = [
                el.get('delay') for el in slide._element.iter(f'{P_NS}cond')
                if el.get('delay') and el.get('delay') not in ('0', 'indefinite')
            ]
            video_report.append(
                f'S{idx:02d} | showWhenStopped={has_show} | loop={has_loop} | bldLst={has_bld} | endDelay={delays}'
            )

        # 4. 文本底部安全区与禁词校验
        for sh in slide.shapes:
            bot_in = (sh.top + sh.height) / 914400.0
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if not txt:
                    continue
                for kw in forbidden:
                    if kw in txt:
                        forbidden_hits.append(f"S{idx:02d}: 命中禁词 '{kw}' -> '{txt[:36]}'")
                if bot_in > args.safe_bottom_in:
                    bottom_violations.append(
                        f"S{idx:02d}: bottom={bot_in:.2f}in > {args.safe_bottom_in:.2f}in | '{txt[:36]}'"
                    )

        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            nt = slide.notes_slide.notes_text_frame.text
            for kw in forbidden:
                if kw in nt:
                    forbidden_hits.append(f"S{idx:02d} NOTES: 命中禁词 '{kw}'")

    size_mb = os.path.getsize(args.pptx) / (1024 * 1024)
    print(f'=== Keynote MG Deck 质检报告 ===')
    print(f'File       : {args.pptx} ({size_mb:.2f} MB)')
    print(f'Slides     : {len(prs.slides)}')
    print(f'MP4 Count  : {len(mp4s)} ({mp4s})')
    print(f'Morph ({len(morph_slides):2d}) : {morph_slides}')
    print(f'Videos     :')
    for vr in video_report:
        print(f'  - {vr}')
    print(f'XML Errors        : {len(xml_errors)}')
    for e in xml_errors:
        print(f'  [ERR] {e}')
    print(f'Forbidden Hits    : {len(forbidden_hits)}')
    for h in forbidden_hits:
        print(f'  [HIT] {h}')
    print(f'Bottom Violations : {len(bottom_violations)} (threshold={args.safe_bottom_in}in)')
    for v in bottom_violations:
        print(f'  [BOT] {v}')

    if args.preview_dir and args.preview_slides:
        nums = [int(s.strip()) for s in args.preview_slides.split(',') if s.strip().isdigit()]
        outs = render_preview(prs, nums, args.preview_dir, args.safe_bottom_in)
        print(f'Previews ({len(outs)}) : {outs}')

    if xml_errors or forbidden_hits or bottom_violations:
        sys.exit(2)


if __name__ == '__main__':
    main()
