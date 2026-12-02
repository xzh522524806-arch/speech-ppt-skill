# -*- coding: utf-8 -*-
"""
keynote-mg-deck 可复用底层动效与排印辅助库
封装经大会堂/比赛实测验证的 OOXML Morph、视频双保险定格与跨平台排印工具。
"""

import os
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

P_NS    = 'http://schemas.openxmlformats.org/presentationml/2006/main'
MC_NS   = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
P159_NS = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main'
P14_NS  = 'http://schemas.microsoft.com/office/powerpoint/2010/main'

DEFAULT_FONT_CN = 'PingFang SC'
DEFAULT_FONT_EN = 'Helvetica Neue'


def _p(tag: str) -> str:
    return f'{{{P_NS}}}{tag}'


def create_widescreen_deck() -> tuple:
    """创建 16:9 宽屏演示文稿 (13.333 x 7.5 in)，返回 (prs, blank_layout)。"""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs, prs.slide_layouts[6]


def _clear_transitions(sld):
    for tag in (_p('transition'), f'{{{MC_NS}}}AlternateContent'):
        for el in list(sld.findall(tag)):
            sld.remove(el)


def _insert_before_timing(sld, node):
    """严格遵循 OOXML Schema：<p:transition>/<mc:AlternateContent> 必须位于 <p:timing> 之前。"""
    timing = sld.find(_p('timing'))
    if timing is not None:
        sld.insert(list(sld).index(timing), node)
    else:
        sld.append(node)


def set_morph(slide, dur_ms: int = 780):
    """启用原生按对象 Morph 平滑切换，并内置不支持版本的 fade 优雅降级。"""
    sld = slide._element
    _clear_transitions(sld)
    ac = etree.Element(f'{{{MC_NS}}}AlternateContent', nsmap={'mc': MC_NS})
    choice = etree.SubElement(ac, f'{{{MC_NS}}}Choice', nsmap={'p159': P159_NS}, Requires='p159')
    tr = etree.SubElement(choice, _p('transition'), nsmap={'p14': P14_NS}, spd='med', advClick='1')
    tr.set(f'{{{P14_NS}}}dur', str(int(dur_ms)))
    etree.SubElement(tr, f'{{{P159_NS}}}morph', option='byObject')

    fb = etree.SubElement(ac, f'{{{MC_NS}}}Fallback')
    tr_fb = etree.SubElement(fb, _p('transition'), spd='med', advClick='1')
    etree.SubElement(tr_fb, _p('fade'), thruBlk='0')

    _insert_before_timing(sld, ac)


def set_fade(slide, dur_ms: int = 420):
    """设置简洁柔和的淡入淡出页面切换。"""
    sld = slide._element
    _clear_transitions(sld)
    tr = etree.Element(_p('transition'), nsmap={'p14': P14_NS}, spd='fast', advClick='1')
    tr.set(f'{{{P14_NS}}}dur', str(int(dur_ms)))
    etree.SubElement(tr, _p('fade'), thruBlk='0')
    _insert_before_timing(sld, tr)


def set_movie_autoplay(slide, movie_shape, loop: bool = False, end_shape=None, hold_delay_ms=None):
    """
    配置内嵌 MP4 切入即自动播放，并支持双保险尾帧定格：
    - 底层视频采用 f=0 零剧透首帧封面 + showWhenStopped="1"
    - 非循环视频在顶层叠加与最后一帧逐像素一致的 PNG (end_shape)，注册到 bldLst（切入 0ms 隐藏不剧透），
      并在 hold_delay_ms（通常为 dur_ms - 350ms）无感显现并 fill="hold" 永久锁死尾帧！
    - 循环视频开启 repeatCount="indefinite"（建议配合 60-90s 无音轨连续流彻底防闪烁）。
    """
    sld = slide._element
    for old in list(sld.findall(_p('timing'))):
        sld.remove(old)

    spid = str(movie_shape.shape_id)
    timing = etree.SubElement(sld, _p('timing'))
    tnLst = etree.SubElement(timing, _p('tnLst'))
    par_r = etree.SubElement(tnLst, _p('par'))
    cTn_r = etree.SubElement(par_r, _p('cTn'), id='1', dur='indefinite', restart='never', nodeType='tmRoot')
    ch_r  = etree.SubElement(cTn_r, _p('childTnLst'))

    seq = etree.SubElement(ch_r, _p('seq'), concurrent='1', nextAc='seek')
    cTn_s = etree.SubElement(seq, _p('cTn'), id='2', dur='indefinite', nodeType='mainSeq')
    ch_s  = etree.SubElement(cTn_s, _p('childTnLst'))

    par1 = etree.SubElement(ch_s, _p('par'))
    cTn1 = etree.SubElement(par1, _p('cTn'), id='3', fill='hold')
    etree.SubElement(etree.SubElement(cTn1, _p('stCondLst')), _p('cond'), delay='0')
    ch1  = etree.SubElement(cTn1, _p('childTnLst'))

    par2 = etree.SubElement(ch1, _p('par'))
    cTn2 = etree.SubElement(par2, _p('cTn'), id='4', fill='hold')
    etree.SubElement(etree.SubElement(cTn2, _p('stCondLst')), _p('cond'), delay='0')
    ch2  = etree.SubElement(cTn2, _p('childTnLst'))

    # 1) 切入第 0ms 立即自动播放视频
    par3 = etree.SubElement(ch2, _p('par'))
    cTn3 = etree.SubElement(
        par3, _p('cTn'), id='5', presetID='1', presetClass='mediacall',
        presetSubtype='0', fill='hold', nodeType='afterEffect'
    )
    etree.SubElement(etree.SubElement(cTn3, _p('stCondLst')), _p('cond'), delay='0')
    ch3  = etree.SubElement(cTn3, _p('childTnLst'))

    cmd = etree.SubElement(ch3, _p('cmd'), type='call', cmd='playFrom(0.0)')
    cBhvr = etree.SubElement(cmd, _p('cBhvr'))
    etree.SubElement(cBhvr, _p('cTn'), id='6', dur='1', fill='hold')
    etree.SubElement(etree.SubElement(cBhvr, _p('tgtEl')), _p('spTgt'), spid=spid)

    # 2) 非循环视频：到达尾段静止帧时无感叠显高清尾帧图，彻底杜绝播完弹回首帧
    use_end_hold = (not loop) and (end_shape is not None) and (hold_delay_ms is not None)
    if use_end_hold:
        end_spid = str(end_shape.shape_id)
        par4 = etree.SubElement(ch2, _p('par'))
        cTn4 = etree.SubElement(
            par4, _p('cTn'), id='8', presetID='1', presetClass='entr',
            presetSubtype='0', fill='hold', nodeType='withEffect'
        )
        etree.SubElement(etree.SubElement(cTn4, _p('stCondLst')), _p('cond'), delay=str(int(hold_delay_ms)))
        ch4  = etree.SubElement(cTn4, _p('childTnLst'))

        set_el = etree.SubElement(ch4, _p('set'))
        cBhvr_e = etree.SubElement(set_el, _p('cBhvr'))
        cTn_e = etree.SubElement(cBhvr_e, _p('cTn'), id='9', dur='1', fill='hold')
        etree.SubElement(etree.SubElement(cTn_e, _p('stCondLst')), _p('cond'), delay='0')
        etree.SubElement(etree.SubElement(cBhvr_e, _p('tgtEl')), _p('spTgt'), spid=end_spid)
        attr_lst = etree.SubElement(cBhvr_e, _p('attrNameLst'))
        etree.SubElement(attr_lst, _p('attrName')).text = 'style.visibility'
        etree.SubElement(etree.SubElement(set_el, _p('to')), _p('strVal'), val='visible')

    for evt, tag in (('onPrev', 'prevCondLst'), ('onNext', 'nextCondLst')):
        c = etree.SubElement(etree.SubElement(seq, _p(tag)), _p('cond'), evt=evt, delay='0')
        etree.SubElement(etree.SubElement(c, _p('tgtEl')), _p('sldTgt'))

    vid = etree.SubElement(ch_r, _p('video'))
    cMedia = etree.SubElement(vid, _p('cMediaNode'), vol='80000', showWhenStopped='1')
    m_attrs = {'id': '7', 'fill': 'hold', 'display': '0'}
    if loop:
        m_attrs['repeatCount'] = 'indefinite'
    cTn_m = etree.SubElement(cMedia, _p('cTn'), **m_attrs)
    etree.SubElement(etree.SubElement(cTn_m, _p('stCondLst')), _p('cond'), delay='indefinite')
    etree.SubElement(etree.SubElement(cMedia, _p('tgtEl')), _p('spTgt'), spid=spid)

    if use_end_hold:
        bldLst = etree.SubElement(timing, _p('bldLst'))
        etree.SubElement(bldLst, _p('bldP'), spid=str(end_shape.shape_id), grpId='0')


def add_mg_slide(
    prs, blank_layout, mp4_path: str, poster_f0_path: str,
    end_poster_path: str = None, hold_delay_ms: int = None,
    bg_color: RGBColor = RGBColor(0xFF, 0xFF, 0xFF),
    loop: bool = False, transition_fade: bool = True, notes: str = ''
):
    """
    一键创建全屏 16:9 高动效 MG 幻灯片：
    - 普通独立 MG 页：transition_fade=True
    - 无缝承接上一页的推进转场 MG 页：transition_fade=False（0ms 瞬切）
    """
    sl = prs.slides.add_slide(blank_layout)
    set_bg(sl, bg_color)
    if transition_fade:
        set_fade(sl, dur_ms=360)

    mov = sl.shapes.add_movie(
        mp4_path, Inches(0), Inches(0), Inches(13.333), Inches(7.5),
        poster_frame_image=poster_f0_path, mime_type='video/mp4'
    )
    end_pic = None
    if (not loop) and end_poster_path and (hold_delay_ms is not None):
        end_pic = sl.shapes.add_picture(
            end_poster_path, Inches(0), Inches(0), width=Inches(13.333), height=Inches(7.5)
        )
        end_pic.name = f'end_hold_{os.path.basename(mp4_path)}'

    set_movie_autoplay(sl, mov, loop=loop, end_shape=end_pic, hold_delay_ms=hold_delay_ms)
    if notes:
        sl.notes_slide.notes_text_frame.text = notes
    return sl


def set_bg(slide, color: RGBColor):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = color


def set_font(run, size: float, color: RGBColor, bold: bool = False, font_name: str = DEFAULT_FONT_CN, ea_font: str = DEFAULT_FONT_CN):
    """设置跨平台一致的中英文字体，显式写入 <a:ea> 防止 Windows/WPS 退回宋体。"""
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = etree.SubElement(rPr, qn('a:ea'))
    ea.set('typeface', ea_font)


def add_rect(slide, x, y, w, h, fill=None, line_color=None, line_pt: float = 1.0, name: str = None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    if name:
        sh.name = name
    return sh


def add_text(
    slide, x, y, w, h, text: str, size: float = 18,
    color: RGBColor = RGBColor(0x16, 0x19, 0x20), bold: bool = False,
    align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
    line_spacing: float = 1.25, font_name: str = DEFAULT_FONT_CN, name: str = None
):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.02)
    lines = text.split('\n')
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = ln
        set_font(r, size, color=color, bold=bold, font_name=font_name)
    if name:
        tb.name = name
    return tb


def add_rich(slide, x, y, w, h, paragraphs: list, align=PP_ALIGN.LEFT, line_spacing: float = 1.32, name: str = None):
    """
    多色/多字号富文本段落：
    paragraphs = [
        [('普通前缀 ', 18, C_MUTED, False), ('重点强调', 24, C_RED, True)],
        ...
    ]
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, para in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        for txt, sz, col, bld in para:
            r = p.add_run()
            r.text = txt
            set_font(r, sz, color=col, bold=bld)
    if name:
        tb.name = name
    return tb


def add_pic_fit(slide, path: str, x, y, max_w, max_h, center: bool = True, name: str = None):
    """按原始宽高比等比缩放并适配到指定边界框，杜绝图片拉伸变形。"""
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    fw, fh = iw * ratio, ih * ratio
    fx = x + (max_w - fw) / 2 if center else x
    fy = y + (max_h - fh) / 2 if center else y
    sh = slide.shapes.add_picture(path, Inches(fx), Inches(fy), width=Inches(fw), height=Inches(fh))
    if name:
        sh.name = name
    return sh
