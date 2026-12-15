#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Restyle ANY .pptx into the BizFlow look (template + "Claude 업무 활용 가이드" style).

usage:  python3 restyle.py INPUT.pptx [-o OUTPUT.pptx] [--template T.pptx] [--keep-footer-text TEXT]

What it does (slide by slide):
  * rebuilds each slide on the BizFlow template layouts (gradient title bar, logo, footer, page number)
  * title  -> template title placeholder (28pt bold, 맑은 고딕)
  * tables -> guide table look (black frame, black header underline, thin grey row rules, no fills)
  * boxes / cards / arrows / lines / groups -> palette of the guide (F4F6F9 cards, C3CAD5 arrows, navy/blue text)
  * text   -> 맑은 고딕, 1A1A1A, headings 1B2A4A, footnotes 595F6B
  * pictures / charts are carried over (scaled to fit the content area)
  * speaker notes are kept
Slides that cannot be converted automatically (SmartArt, OLE, video) are reported, not silently dropped.
"""
import argparse
import copy
import hashlib
import os
import sys
import json

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.parts.image import ImagePart

import bizflow_style as S

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(HERE, '..', 'template', 'BizFlow_Template.pptx')
FOOTER_TEXT = 'Proprietary and Confidential – All Rights Reserved – BizFlow Corp.'

ARROW_PRST = ('rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'upDownArrow', 'bentArrow',
              'uturnArrow', 'curvedRightArrow', 'curvedLeftArrow', 'chevron', 'homePlate', 'notchedRightArrow',
              'stripedRightArrow', 'rightArrowCallout', 'circularArrow')
CARD_PRST = ('rect', 'roundRect', 'round1Rect', 'round2SameRect', 'round2DiagRect', 'snip1Rect', 'snip2SameRect',
             'snipRoundRect', 'flowChartProcess', 'flowChartAlternateProcess')


# ============================================================ small helpers
def emu(v):
    return int(round(v))


def xfrm_of(el):
    """(xfrm element, off, ext) of a p:sp/p:pic/p:cxnSp/p:grpSp/p:graphicFrame, or None."""
    tag = etree.QName(el).localname
    if tag == 'grpSp':
        x = el.find(qn('p:grpSpPr')).find(qn('a:xfrm'))
    elif tag == 'graphicFrame':
        x = el.find(qn('p:xfrm'))
    else:
        sp = el.find(qn('p:spPr'))
        x = sp.find(qn('a:xfrm')) if sp is not None else None
    return x


def set_xfrm(el, l, t, w, h):
    tag = etree.QName(el).localname
    x = xfrm_of(el)
    if x is None:
        if tag == 'graphicFrame':
            x = etree.Element(qn('p:xfrm'))
            el.insert(1, x)
        else:
            parent = el.find(qn('p:grpSpPr')) if tag == 'grpSp' else el.find(qn('p:spPr'))
            x = etree.Element(qn('a:xfrm'))
            parent.insert(0, x)
    off = x.find(qn('a:off'))
    ext = x.find(qn('a:ext'))
    if off is None:
        off = etree.SubElement(x, qn('a:off'))
    if ext is None:
        ext = etree.SubElement(x, qn('a:ext'))
        x.remove(ext)
        off.addnext(ext)
    off.set('x', str(emu(l))); off.set('y', str(emu(t)))
    ext.set('cx', str(max(emu(w), 0))); ext.set('cy', str(max(emu(h), 0)))


def geom_of(sh):
    try:
        l, t, w, h = sh.left, sh.top, sh.width, sh.height
    except Exception:
        return None
    if l is None or t is None or w is None or h is None:
        return None
    return int(l), int(t), int(w), int(h)


def text_of(sh):
    if not getattr(sh, 'has_text_frame', False) or not sh.has_text_frame:
        return ''
    return sh.text_frame.text.replace('\x0b', ' ').strip()


def has_visible_text(el):
    return any((t.text or '').strip() for t in el.iter(qn('a:t')))


def max_font_pt(sh):
    best = 0
    for rp in sh._element.iter(qn('a:rPr')):
        if rp.get('sz'):
            best = max(best, int(rp.get('sz')) / 100)
    return best


# ============================================================ relationship copying (images / charts)
class Rels:
    def __init__(self, dst_package):
        self.pkg = dst_package
        self.cache = {}

    def image(self, src_part, rid, dst_part):
        sp = src_part.related_part(rid)
        key = hashlib.sha1(sp.blob).hexdigest()
        if key not in self.cache:
            ext = sp.partname.ext
            pn = self.pkg.next_image_partname(ext)
            self.cache[key] = ImagePart(pn, sp.content_type, self.pkg, sp.blob)
        return dst_part.relate_to(self.cache[key], RT.IMAGE)

    def chart(self, src_part, rid, dst_part):
        from pptx.parts.chart import ChartPart
        sp = src_part.related_part(rid)
        pn = self.pkg.next_partname('/ppt/charts/chart%d.xml')
        wb_blob = None
        try:
            wb = sp.chart_workbook.xlsx_part
            wb_blob = wb.blob if wb is not None else None
        except Exception:
            pass
        cp = ChartPart.load(pn, sp.content_type, self.pkg, sp.blob)
        # the copied XML still points at the SOURCE package's workbook rId -> drop it, re-embed ours
        for ed in cp._element.findall(qn('c:externalData')):
            cp._element.remove(ed)
        if wb_blob is not None:
            cp.chart_workbook.update_from_xlsx_blob(wb_blob)
        return dst_part.relate_to(cp, RT.CHART)


def remap_embeds(el, src_part, dst_part, rels, report, sno):
    """Re-point r:embed (images) of a copied element; drop links we cannot carry."""
    for node in el.iter():
        for attr in (qn('r:embed'), qn('r:link')):
            rid = node.get(attr)
            if not rid:
                continue
            if attr == qn('r:link'):
                del node.attrib[attr]
                continue
            try:
                node.set(attr, rels.image(src_part, rid, dst_part))
            except Exception as e:  # noqa
                report.append('slide %d: picture could not be copied (%s)' % (sno, e))
                del node.attrib[attr]


# ============================================================ text restyle
def lst_default_sz(tx):
    ls = tx.find(qn('a:lstStyle'))
    if ls is not None:
        for d in ls.iter(qn('a:defRPr')):
            if d.get('sz'):
                return int(d.get('sz')) / 100
    return None


def fontscale_of(tx):
    bp = tx.find(qn('a:bodyPr'))
    if bp is None:
        return 1.0
    na = bp.find(qn('a:normAutofit'))
    if na is not None and na.get('fontScale'):
        return int(na.get('fontScale')) / 100000.0
    return 1.0


def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def restyle_txbody(tx, *, fill_new, def_color, f, mode, theme, base_pt=18, force_pt=None, align=None,
                   header=False):
    """mode: 'shape' (keep paragraph layout), 'body' (placeholder text -> guide bullet layout),
    'cell' (table cell)"""
    paras = tx.findall(qn('a:p'))
    fs = fontscale_of(tx)
    lst_sz = lst_default_sz(tx)
    levels = []
    for p in paras:
        ppr = p.find(qn('a:pPr'))
        levels.append(int(ppr.get('lvl', 0)) if ppr is not None else 0)
    hier = mode == 'body' and any(l > 0 for l in levels) and any(l == 0 for l in levels)

    for p, lvl in zip(paras, levels):
        ppr = p.find(qn('a:pPr'))
        if ppr is None:
            ppr = etree.Element(qn('a:pPr'))
            p.insert(0, ppr)
        text = ''.join(t.text or '' for t in p.iter(qn('a:t')))

        if mode == 'body':
            for a in ('marL', 'indent', 'lvl', 'algn'):
                if a in ppr.attrib:
                    del ppr.attrib[a]
            for ch in list(ppr):
                ppr.remove(ch)
            if hier and lvl == 0:
                marl, ind, ch, size, bold, col, spc = 360000, -360000, '•', 20, True, S.NAVY, 10
            elif hier:
                marl, ind, ch = (640000 + 280000 * (lvl - 1)), -228600, ('•' if lvl == 1 else '–')
                size, bold, col, spc = 15 if lvl == 1 else 14, None, S.TEXT, 3
            else:
                marl, ind, ch, size, bold, col, spc = 285750 + 285750 * lvl, -285750, ('•' if lvl == 0 else '–'), \
                    16 if lvl == 0 else 14, None, S.TEXT, 6
            ppr.set('marL', str(marl)); ppr.set('indent', str(ind))
            ls = S.sub(ppr, 'a:lnSpc'); S.sub(ls, 'a:spcPct', val=120000 if not hier else 125000)
            sb = S.sub(ppr, 'a:spcBef'); S.sub(sb, 'a:spcPts', val=spc * 100)
            if text.strip():
                bc = S.sub(ppr, 'a:buClr'); S.sub(bc, 'a:srgbClr', val=S.BULLET_BLUE if not hier or lvl else S.NAVY)
                S.sub(ppr, 'a:buFont', typeface='Arial')
                S.sub(ppr, 'a:buChar', char=ch)
            else:
                S.sub(ppr, 'a:buNone')
            size = size * f
        elif mode == 'cell':
            size = force_pt
            col = None
            bold = None
            if align:
                ppr.set('algn', align)
        else:  # shape
            size = None
            col = None
            bold = None

        for r in list(p):
            tag = etree.QName(r).localname
            if tag in ('r', 'fld', 'br'):
                rpr = S.run_props(r)
            elif tag == 'endParaRPr':
                rpr = r
            else:
                continue
            src_sz = int(rpr.get('sz')) / 100 if rpr.get('sz') else None
            src_col = S.solid_hex(rpr, theme) if rpr.find(qn('a:solidFill')) is not None else None
            src_b = rpr.get('b') == '1'
            if mode == 'body':
                sz, b, c = size, (bold if bold is not None else src_b), col
                if tag != 'endParaRPr' and src_col and S.is_reddish(src_col) and col == S.TEXT:
                    c = S.RED
                if tag == 'r' and r.find(qn('a:rPr')) is not None and r.find(qn('a:rPr')).find(qn('a:hlinkClick')) is not None:
                    c = S.ACCENT
            elif mode == 'cell':
                sz, b = force_pt, (src_b or header and False)
                c = S.map_text(src_col, None) if src_col and (S.is_reddish(src_col)) else S.TEXT
                if src_b and not header and c == S.TEXT and False:
                    c = S.NAVY
            else:
                eff = (src_sz or lst_sz or base_pt) * fs
                sz = clamp(eff * f, 10.5, 44) if force_pt is None else force_pt
                b = src_b
                c = S.map_text(src_col if src_col else def_color, fill_new)
                if b and sz >= 16 and c == S.TEXT and not (fill_new and S.is_dark(fill_new)):
                    c = S.NAVY
            S.style_rpr(rpr, size_pt=sz, color=c, bold=(True if b else None) if mode != 'cell' else (True if b else None))
            if not b and rpr.get('b') == '1':
                del rpr.attrib['b']
            if tag == 'endParaRPr':
                # endParaRPr must be last child of a:p
                p.remove(rpr)
                p.append(rpr)
    # drop shrink-on-overflow that we already baked in; keep other bodyPr bits
    bp = tx.find(qn('a:bodyPr'))
    if bp is not None:
        na = bp.find(qn('a:normAutofit'))
        if na is not None and 'fontScale' in na.attrib:
            del na.attrib['fontScale']
            if 'lnSpcReduction' in na.attrib:
                del na.attrib['lnSpcReduction']


def scale_text(tx, factor):
    for rp in tx.iter(qn('a:rPr'), qn('a:endParaRPr'), qn('a:defRPr')):
        if rp.get('sz'):
            rp.set('sz', str(max(1000, int(int(rp.get('sz')) * factor // 50 * 50))))
    for ppr in tx.iter(qn('a:pPr')):
        pass


def tx_paras_est(tx, base_pt=14):
    out = []
    for p in tx.findall(qn('a:p')):
        text, sz, marl = S.para_info(p, base_pt)
        spc = 0
        ppr = p.find(qn('a:pPr'))
        if ppr is not None:
            sb = ppr.find(qn('a:spcBef'))
            if sb is not None and sb.find(qn('a:spcPts')) is not None:
                spc = int(sb.find(qn('a:spcPts')).get('val')) / 100
        out.append((text, sz, marl, spc))
    return out


def fit_text(tx, w, h, lnspc=1.2):
    """Shrink fonts (down to 70%) until the rough height estimate fits (w,h in EMU)."""
    bp = tx.find(qn('a:bodyPr'))
    li = int(bp.get('lIns', 91440)) if bp is not None else 91440
    ri = int(bp.get('rIns', 91440)) if bp is not None else 91440
    ti = int(bp.get('tIns', 45720)) if bp is not None else 45720
    bi = int(bp.get('bIns', 45720)) if bp is not None else 45720
    avail_w = w - li - ri
    avail_h = h - ti - bi
    for _ in range(8):
        need = S.est_height(tx_paras_est(tx), avail_w, line_spacing=lnspc)
        if need <= avail_h or avail_h <= 0:
            return
        total = sum(1 for _ in tx.iter(qn('a:rPr')))
        cur = min([int(x.get('sz')) for x in tx.iter(qn('a:rPr')) if x.get('sz')] or [1200])
        if cur <= 1050:
            return
        scale_text(tx, 0.92)


# ============================================================ shape restyle
def src_style_colors(sp, theme):
    """fill / line / font colours coming from <p:style> refs."""
    st = sp.find(qn('p:style'))
    out = {'fill': None, 'ln': None, 'font': None, 'has_fill': False, 'has_ln': False}
    if st is None:
        return out
    fr = st.find(qn('a:fillRef'))
    lr = st.find(qn('a:lnRef'))
    fo = st.find(qn('a:fontRef'))
    if fr is not None and fr.get('idx', '0') != '0':
        out['fill'] = S.clr_hex(fr, theme); out['has_fill'] = True
    if lr is not None and lr.get('idx', '0') != '0':
        out['ln'] = S.clr_hex(lr, theme); out['has_ln'] = True
    if fo is not None:
        out['font'] = S.clr_hex(fo, theme)
    return out


def restyle_sp(sp, f, theme, report, sno, *, size_hint=None):
    tag = etree.QName(sp).localname          # sp / cxnSp
    sppr = sp.find(qn('p:spPr'))
    if sppr is None:
        return
    tx = sp.find(qn('p:txBody'))
    stc = src_style_colors(sp, theme)

    geom = sppr.find(qn('a:prstGeom'))
    prst = geom.get('prst') if geom is not None else None
    custom = sppr.find(qn('a:custGeom'))

    # ---- source fill / line
    pic_fill = sppr.find(qn('a:blipFill')) is not None
    if sppr.find(qn('a:noFill')) is not None:
        src_fill, fill_present = None, False
    elif sppr.find(qn('a:solidFill')) is not None or sppr.find(qn('a:gradFill')) is not None \
            or sppr.find(qn('a:pattFill')) is not None:
        if sppr.find(qn('a:pattFill')) is not None and sppr.find(qn('a:solidFill')) is None \
                and sppr.find(qn('a:gradFill')) is None:
            pf = sppr.find(qn('a:pattFill')).find(qn('a:fgClr'))
            src_fill = S.clr_hex(pf, theme) if pf is not None else 'CCCCCC'
        else:
            src_fill = S.solid_hex(sppr, theme)
        fill_present = src_fill is not None
    else:
        src_fill, fill_present = stc['fill'], stc['has_fill']

    ln = sppr.find(qn('a:ln'))
    if ln is not None and ln.find(qn('a:noFill')) is not None:
        src_ln, ln_present = None, False
    elif ln is not None and (ln.find(qn('a:solidFill')) is not None or ln.find(qn('a:gradFill')) is not None):
        src_ln, ln_present = S.solid_hex(ln, theme), True
    elif ln is not None:
        src_ln, ln_present = stc['ln'], stc['has_ln']
    else:
        src_ln, ln_present = stc['ln'], stc['has_ln']
    ln_w = int(ln.get('w')) if ln is not None and ln.get('w') else 12700

    is_cxn = tag == 'cxnSp' or (prst or '').lower().startswith(('line', 'straightconnector', 'bentconnector',
                                                                 'curvedconnector'))
    is_arrow = prst in ARROW_PRST
    is_txbox = (sp.find(qn('p:nvSpPr')) is not None and
                sp.find(qn('p:nvSpPr')).find(qn('p:cNvSpPr')) is not None and
                sp.find(qn('p:nvSpPr')).find(qn('p:cNvSpPr')).get('txBox') == '1')
    has_txt = tx is not None and has_visible_text(tx)

    # ---- new fill
    if pic_fill:
        new_fill = 'PIC'
    elif is_cxn:
        new_fill = None
    elif is_arrow:
        new_fill = S.ACCENT if has_txt else S.ARROW
    elif fill_present and src_fill:
        new_fill = S.map_fill(src_fill)
    else:
        new_fill = None
    # big saturated/dark panels become light cards (the guide is light + navy text); small ones stay chips
    if new_fill in (S.NAVY, S.ACCENT, S.RED) and not is_arrow and not is_cxn:
        xf = sppr.find(qn('a:xfrm'))
        if xf is not None and xf.find(qn('a:ext')) is not None:
            ew, eh = int(xf.find(qn('a:ext')).get('cx')), int(xf.find(qn('a:ext')).get('cy'))
            if ew * eh > 0.022 * S.SLIDE_W * S.SLIDE_H and min(ew, eh) > 600000:
                new_fill = S.CARD
    # very pale/white boxes on top of a card keep CARD; pure white small boxes stay white
    if new_fill == S.CARD and src_fill and src_fill.upper() == 'FFFFFF' and not ln_present:
        new_fill = None

    # ---- rebuild spPr (keep xfrm + geometry)
    keep_x = sppr.find(qn('a:xfrm'))
    keep_g = geom if geom is not None else custom
    old_children = list(sppr)
    if new_fill != 'PIC':
        for ch in old_children:
            if ch is keep_x or ch is keep_g:
                continue
            sppr.remove(ch)
        if geom is not None and prst in CARD_PRST and (new_fill in (S.CARD, S.NAVY, S.ACCENT, S.RED)) and not is_cxn:
            geom.set('prst', 'roundRect')
            av = geom.find(qn('a:avLst'))
            if av is None:
                av = etree.SubElement(geom, qn('a:avLst'))
            for g in list(av):
                av.remove(g)
            S.sub(av, 'a:gd', name='adj', fmla='val 6000')
        if new_fill:
            sppr.append(S.solid(sppr, new_fill))
        else:
            S.sub(sppr, 'a:noFill')
        ln_el = S.sub(sppr, 'a:ln')
        if is_cxn:
            col = S.GRAY
            if src_ln:
                col = S.RED if S.is_reddish(src_ln) else S.ACCENT if S.is_bluish(src_ln) else (
                    S.ARROW if S.hex2hls(src_ln)[1] > 0.75 else S.GRAY)
            ln_el.set('w', str(clamp(ln_w, 12700, 28575)))
            sf = S.sub(ln_el, 'a:solidFill'); S.sub(sf, 'a:srgbClr', val=col)
            if ln is not None:
                for t in ('a:prstDash', 'a:headEnd', 'a:tailEnd'):
                    e = ln.find(qn(t))
                    if e is not None:
                        ln_el.append(copy.deepcopy(e))
        elif ln_present and not new_fill:
            ln_el.set('w', '9525')
            sf = S.sub(ln_el, 'a:solidFill'); S.sub(sf, 'a:srgbClr', val=S.RULE)
        else:
            S.sub(ln_el, 'a:noFill')
        S.sub(sppr, 'a:effectLst')
    st = sp.find(qn('p:style'))
    if st is not None:
        sp.remove(st)

    # ---- text
    if tx is not None:
        def_col = stc['font'] if stc['font'] else '000000'
        fill_for_text = new_fill if new_fill not in (None, 'PIC') else None
        bullet_mode = is_txbox and not fill_for_text and not ln_present and _wants_bullet_layout(tx, sp)
        restyle_txbody(tx, fill_new=fill_for_text, def_color=def_col, f=f, mode='body' if bullet_mode else 'shape',
                       theme=theme)
        bp = tx.find(qn('a:bodyPr'))
        if bp is not None and fill_for_text and not is_txbox:
            for k, v in (('lIns', 137160), ('rIns', 137160), ('tIns', 73152), ('bIns', 73152)):
                bp.set(k, str(v))
        if tag == 'sp' and has_txt:
            x = sppr.find(qn('a:xfrm'))
            if x is not None and x.find(qn('a:ext')) is not None:
                w = int(x.find(qn('a:ext')).get('cx')); h = int(x.find(qn('a:ext')).get('cy'))
                bp = tx.find(qn('a:bodyPr'))
                autofit = bp is not None and bp.find(qn('a:spAutoFit')) is not None
                if not autofit and w > 0 and h > 0:
                    fit_text(tx, w, h)


# ============================================================ tables
def convert_table(gf_el, geo, area, report, sno, theme):
    new = copy.deepcopy(gf_el)
    tbl = new.find('.//' + qn('a:tbl'))
    tblpr = tbl.find(qn('a:tblPr'))
    for a in list(tblpr.attrib):
        del tblpr.attrib[a]
    tblpr.set('firstRow', '1')
    for ch in list(tblpr):
        tblpr.remove(ch)
    sid = etree.SubElement(tblpr, qn('a:tableStyleId')); sid.text = S.TABLE_STYLE_ID

    grid = tbl.find(qn('a:tblGrid'))
    cols = [int(g.get('w')) for g in grid]
    rows = tbl.findall(qn('a:tr'))
    nrows, ncols = len(rows), len(cols)
    L, T, W, H = geo
    # width: wide tables use the full content width; narrow ones keep their (scaled) width
    target_w = area['w'] if W >= 0.62 * area['src_w'] else min(W * area['s'], area['w'])
    left = area['l'] if W >= 0.62 * area['src_w'] else area['x0'] + (L - area['bl']) * area['s']
    left = min(max(left, S.AREA_L), S.AREA_R - target_w)
    scale = target_w / float(sum(cols))
    cols = [int(c * scale) for c in cols]
    for g, c in zip(grid, cols):
        g.set('w', str(c))

    avail_h = S.AREA_B - (area['y0'] + (T - area['bt']) * area['s'])
    top = area['y0'] + (T - area['bt']) * area['s']
    # choose font size so the (estimated) table fits
    dense = nrows > 9 or ncols >= 7
    pt = 16 if nrows <= 6 else 14 if nrows <= 9 else 12 if nrows <= 13 else 10.5
    if ncols >= 6:
        pt -= 1
    pt = max(pt, 10.5)

    # collect cell texts
    def cell_texts():
        for ri, tr in enumerate(rows):
            for ci, tc in enumerate(tr.findall(qn('a:tc'))):
                yield ri, ci, tc

    def table_height(ptsize):
        tot = 0
        marv = (36576 if dense else 73152) * 2
        marh = (91440 if dense else 137160) * 2
        for ri, tr in enumerate(rows):
            rh = 0
            ci = 0
            for tc in tr.findall(qn('a:tc')):
                span = int(tc.get('gridSpan', 1))
                if tc.get('hMerge') == '1' or tc.get('vMerge') == '1':
                    ci += 1
                    continue
                w = sum(cols[ci:ci + span]) - marh
                tx = tc.find(qn('a:txBody'))
                paras = [(''.join(t.text or '' for t in p.iter(qn('a:t'))), ptsize, 0, 0) for p in tx.findall(qn('a:p'))]
                rh = max(rh, S.est_height(paras, w + marh) + marv)
                ci += span
            tot += max(rh, 300000 if not dense else 250000)
        return tot

    while pt > 10.5 and table_height(pt) > avail_h:
        pt -= 1
    pt = max(pt, 10.5)
    row_h = max(int(table_height(pt) / max(nrows, 1)), 280000)

    # one alignment per column: centred when every body cell is short, else left
    col_short = {}
    for ri, ci, tc in cell_texts():
        if ri == 0:
            continue
        tx = tc.find(qn('a:txBody'))
        txt = ''.join(t.text or '' for t in tx.iter(qn('a:t'))).strip()
        ok = len(txt) <= 16 and len(tx.findall(qn('a:p'))) == 1
        col_short[ci] = col_short.get(ci, True) and ok
    for ri, ci, tc in cell_texts():
        tx = tc.find(qn('a:txBody'))
        header = ri == 0
        algn = 'ctr' if (header or col_short.get(ci, True)) else 'l'
        restyle_txbody(tx, fill_new=None, def_color='000000', f=1.0, mode='cell', theme=theme,
                       force_pt=pt, align=algn, header=header)
        S.set_cell_borders(tc, ri, nrows, dense)
    for tr in rows:
        tr.set('h', str(row_h))

    set_xfrm(new, left, top, target_w, row_h * nrows)
    return new, (left, top, target_w, row_h * nrows)


# ============================================================ slide conversion
class Ctx:
    pass


def classify(sh):
    """-> kind string"""
    el = sh._element
    tag = etree.QName(el).localname
    if sh.is_placeholder:
        pt = sh.placeholder_format.type
        if pt in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE):
            return 'title'
        if pt in (PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE):
            return 'skip'
        if tag == 'graphicFrame':
            return 'table' if sh.has_table else ('chart' if getattr(sh, 'has_chart', False) and sh.has_chart else 'unsupported')
        if tag == 'pic' or sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return 'pic'
        if hasattr(sh, 'image') and not sh.has_text_frame:
            return 'pic'
        if has_visible_text(el):
            return 'phbody'
        return 'skip'
    if tag == 'pic':
        return 'pic'
    if tag == 'graphicFrame':
        if sh.has_table:
            return 'table'
        if getattr(sh, 'has_chart', False) and sh.has_chart:
            return 'chart'
        return 'unsupported'
    if tag in ('sp', 'cxnSp', 'grpSp'):
        return 'shape'
    return 'unsupported'


def fill_title(ph, text, size=28, bold=True):
    tf = ph.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    rpr = S.run_props(r._r)
    n = len(text)
    sz = size if n <= 42 else 24 if n <= 62 else 20
    S.style_rpr(rpr, size_pt=sz, color=S.TEXT, bold=bold)


def add_footer_and_number(slide, layout):
    for ph in layout.placeholders:
        t = ph.placeholder_format.type
        if t in (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER):
            el = copy.deepcopy(ph._element)
            for ext in el.iter(qn('a:extLst')):
                ext.getparent().remove(ext)
                break
            slide.shapes._spTree.append(el)


def renumber(slide):
    nid = 2
    for el in slide.shapes._spTree.iter(qn('p:cNvPr')):
        if el.getparent().getparent() is slide.shapes._spTree and etree.QName(el.getparent()).localname == 'nvGrpSpPr':
            continue
        el.set('id', str(nid)); nid += 1


def _avoid_text_picture_overlap(ds, report, sno, safety=1.3):
    """Pictures/charts sitting below a text box must start under the text's *real* height.
    Text height is estimated conservatively (renderers/fonts differ); if the picture would
    collide, push it down and, when it would then leave the content area, shrink it
    (aspect kept, centred horizontally)."""
    shapes = list(ds.shapes)
    texts = []
    for sh in shapes:
        if sh.is_placeholder or not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        tx = sh._element.find(qn('p:txBody'))
        bp = tx.find(qn('a:bodyPr'))
        li = int(bp.get('lIns', 91440)) if bp is not None else 91440
        ri = int(bp.get('rIns', 91440)) if bp is not None else 91440
        ti = int(bp.get('tIns', 45720)) if bp is not None else 45720
        bi = int(bp.get('bIns', 45720)) if bp is not None else 45720
        need = S.est_height(tx_paras_est(tx), sh.width - li - ri, line_spacing=1.2 * safety) + ti + bi
        texts.append((sh, max(need, sh.height)))
    for pic in shapes:
        tag = etree.QName(pic._element).localname
        if tag not in ('pic', 'graphicFrame') or pic.is_placeholder:
            continue
        if tag == 'graphicFrame' and pic._element.find('.//' + qn('a:tbl')) is not None:
            continue
        need_top = pic.top
        for sh, need in texts:
            # only text that lies above the picture (picture starts in the lower half of the text)
            if pic.top < sh.top + sh.height * 0.5:
                continue
            if pic.left >= sh.left + sh.width or pic.left + pic.width <= sh.left:
                continue
            need_top = max(need_top, int(sh.top + need + 60000))
        if need_top <= pic.top:
            continue
        bottom = pic.top + pic.height
        limit = S.AREA_B if bottom <= S.AREA_B + 5000 else bottom
        avail = limit - need_top
        if avail < pic.height:
            k = max(avail / pic.height, 0.4)
            cx = pic.left + pic.width // 2
            pic.width, pic.height = int(pic.width * k), int(pic.height * k)
            pic.left = cx - pic.width // 2
            if k <= 0.4:
                report.append('slide %d: picture shrunk to 40%% to clear the text - check it' % sno)
        pic.top = need_top


def build_textbox(slide, l, t, w, h, name='TextBox'):
    from pptx.util import Emu
    tb = slide.shapes.add_textbox(Emu(l), Emu(t), Emu(w), Emu(h))
    tb.name = name
    tb.text_frame.word_wrap = True
    return tb


def convert_deck(src_path, out_path, template_path, footer_text=None):
    src = Presentation(src_path)
    tpl = Presentation(template_path)
    theme = S.theme_colors(src)
    report = []

    # drop the template's sample slides
    lst = tpl.slides._sldIdLst
    for sid in list(lst):
        tpl.part.drop_rel(sid.rId)
        lst.remove(sid)

    layouts = {l.name: l for l in tpl.slide_layouts}
    L_TITLE, L_BODY, L_SEC = layouts['Title Slide'], layouts['Title and Content'], layouts['Section Header']
    rels = Rels(tpl.part.package)
    sw, sh_ = src.slide_width, src.slide_height
    n_slides = len(src.slides)

    for sno, ss in enumerate(src.slides, 1):
        shapes = list(ss.shapes)
        kinds = [(sh, classify(sh)) for sh in shapes]

        # -- find the title
        title_sh = next((sh for sh, k in kinds if k == 'title'), None)
        if title_sh is None:
            cands = [sh for sh, k in kinds if k in ('shape', 'phbody') and sh.has_text_frame and text_of(sh)
                     and (geom_of(sh) or (0, 10 ** 9, 0, 0))[1] < 0.22 * sh_ and len(text_of(sh)) < 90
                     and etree.QName(sh._element).localname == 'sp']
            if cands:
                title_sh = max(cands, key=lambda c: (max_font_pt(c), -(geom_of(c) or (0, 0, 0, 0))[1]))
        title_text = text_of(title_sh) if title_sh is not None else ''
        content = [(sh, k) for sh, k in kinds if k not in ('title', 'skip') and sh is not title_sh]
        content = [(sh, k) for sh, k in content if not (k in ('shape', 'phbody') and etree.QName(sh._element).localname != 'cxnSp'
                                                         and not has_visible_text(sh._element)
                                                         and not _has_fill_or_line(sh._element) and
                                                         etree.QName(sh._element).localname == 'sp')]
        content = [(sh, k) for sh, k in content if not _is_decoration(sh, sh_)]
        text_items = [(sh, k) for sh, k in content if k in ('shape', 'phbody') and has_visible_text(sh._element)
                      and etree.QName(sh._element).localname == 'sp']
        rich = [(sh, k) for sh, k in content if k in ('table', 'pic', 'chart', 'unsupported')
                or (k == 'shape' and etree.QName(sh._element).localname in ('grpSp', 'cxnSp'))
                or (k == 'shape' and _has_fill_or_line(sh._element))]

        is_first = sno == 1
        layout_name = (ss.slide_layout.name or '').lower()
        title_slide = is_first and (not rich and len(text_items) <= 3 and
                                    ('title' in layout_name and 'only' not in layout_name or not rich))
        section_slide = (not is_first) and not rich and len(text_items) <= 1 and (
            'section' in layout_name or len(text_items) == 0 or
            (len(text_items) == 1 and len(text_of(text_items[0][0])) < 80 and 'content' not in layout_name
             and 'section' in layout_name))
        if not is_first and not rich and len(text_items) == 0 and title_text:
            section_slide = True

        # ------------------------------------------------ title slide
        if title_slide:
            ds = tpl.slides.add_slide(L_TITLE)
            from pptx.util import Emu
            t = ds.shapes.title
            t.left, t.top, t.width, t.height = Emu(1088573), Emu(1500000), Emu(10505124), Emu(1750000)
            # no real title shape -> the biggest-font paragraph of the text boxes is the title
            all_paras = []
            for shx, kx in text_items:
                for p_ in shx.text_frame.paragraphs:
                    tx_ = p_.text.replace('\x0b', ' ').strip()
                    if tx_:
                        szs = [int(r_.get('sz')) / 100 for r_ in p_._p.iter(qn('a:rPr')) if r_.get('sz')]
                        all_paras.append((tx_, max(szs) if szs else 0))
            if title_sh is not None and title_text:
                paras_t = [x for x in title_sh.text_frame.paragraphs if x.text.strip()]
                if len(paras_t) > 1:   # multi-line title box: first line = title, rest = subtitle
                    title_text, extra = paras_t[0].text.replace('\x0b', ' ').strip(), \
                        [x.text.replace('\x0b', ' ').strip() for x in paras_t[1:]]
                    all_paras = [(e_, 0) for e_ in extra] + all_paras
            elif all_paras:
                best = max(range(len(all_paras)), key=lambda i_: (all_paras[i_][1], -i_))
                title_text = all_paras.pop(best)[0]
            fill_title(t, title_text, size=48)
            extra_lines = [x[0] for x in all_paras]
            sub = [ph for ph in ds.placeholders if ph.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE][0]
            sub.left, sub.top, sub.width, sub.height = Emu(1088573), Emu(3400000), Emu(10505124), Emu(1500000)
            lines = [l_ for l_ in extra_lines if l_ and l_ != title_text]
            tf = sub.text_frame
            tf.clear()
            first = True
            for ln in lines[:4]:
                p = tf.paragraphs[0] if first else tf.add_paragraph()
                first = False
                r = p.add_run(); r.text = ln
                S.style_rpr(S.run_props(r._r), size_pt=18, color=S.TEXT, bold=False)
                ppr = p._p.get_or_add_pPr()
                sa = S.sub(ppr, 'a:spcAft'); S.sub(sa, 'a:spcPts', val=600)
                S.sub(ppr, 'a:buNone')
                ppr.set('marL', '0'); ppr.set('indent', '0')
            if not lines:
                sub._element.getparent().remove(sub._element)
            _notes(ss, ds)
            renumber(ds)
            continue

        # ------------------------------------------------ section / divider slide
        if section_slide:
            ds = tpl.slides.add_slide(L_SEC)
            fill_title(ds.shapes.title, title_text, size=36)
            body = [ph for ph in ds.placeholders if ph.placeholder_format.idx == 1]
            sec_lines = []
            for sh, k in text_items:
                sec_lines += [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip() and p.text.strip() != title_text]
            if body:
                if sec_lines:
                    tf = body[0].text_frame; tf.clear()
                    r = tf.paragraphs[0].add_run(); r.text = ' '.join(sec_lines)
                    S.style_rpr(S.run_props(r._r), size_pt=20, color=S.GRAY, bold=False)
                else:
                    body[0]._element.getparent().remove(body[0]._element)
            add_footer_and_number(ds, L_SEC)
            _notes(ss, ds)
            renumber(ds)
            continue

        # ------------------------------------------------ regular content slide
        ds = tpl.slides.add_slide(L_BODY)
        for ph in list(ds.placeholders):
            if ph.placeholder_format.type not in (PP_PLACEHOLDER.TITLE,):
                ph._element.getparent().remove(ph._element)
        t = ds.shapes.title
        if title_text:
            fill_title(t, title_text)
            from pptx.util import Emu
            t.left, t.top, t.width, t.height = Emu(202096), Emu(9939), Emu(11895308), Emu(617839)
        else:
            t._element.getparent().remove(t._element)
        add_footer_and_number(ds, L_BODY)

        # geometry fit
        boxes = []
        for sh, k in content:
            g = geom_of(sh)
            if g:
                boxes.append(g)
        single_text = (len(content) == 1 and content[0][1] == 'phbody') or \
                      (len(content) == 1 and content[0][1] == 'shape' and not _has_fill_or_line(content[0][0]._element))
        if boxes:
            bl = min(b[0] for b in boxes); bt = min(b[1] for b in boxes)
            br = max(b[0] + b[2] for b in boxes); bb = max(b[1] + b[3] for b in boxes)
            bw, bh = max(br - bl, 1), max(bb - bt, 1)
        else:
            bl = bt = 0; bw = bh = 1
        if single_text:
            s = 1.0
            area = dict(l=S.AREA_L, w=S.AREA_W, x0=S.AREA_L, y0=S.AREA_T + 60000, s=1.0, bl=bl, bt=bt,
                        src_w=sw)
            override = (S.AREA_L + 60000, S.AREA_T + 60000, S.AREA_W - 120000, S.AREA_H - 60000)
        else:
            cap = 1.0 if (sw == S.SLIDE_W) else 1.2
            # if the source slide is not 16:9-sized, scale by slide width ratio first
            s = min(S.AREA_W / bw, S.AREA_H / bh, cap)
            s = max(s, 0.3)
            x0 = S.AREA_L + (S.AREA_W - bw * s) / 2
            area = dict(l=S.AREA_L, w=S.AREA_W, x0=x0, y0=S.AREA_T, s=s, bl=bl, bt=bt, src_w=sw)
            override = None
        fscale = clamp(s, 0.75, 1.15)

        def T(g):
            if override:
                return override
            l, t_, w, h = g
            return (area['x0'] + (l - bl) * s, area['y0'] + (t_ - bt) * s, w * s, h * s)

        notes_unsupported = []
        for sh, k in content:
            g = geom_of(sh)
            el = sh._element
            try:
                if k == 'table' and g:
                    new, _ = convert_table(el, g, area, report, sno, theme)
                    ds.shapes._spTree.append(new)
                elif k == 'pic' and g:
                    new = copy.deepcopy(el)
                    # video/audio: keep only the poster frame (media parts are not carried over)
                    media = list(new.iter(qn('a:videoFile'), qn('a:audioFile'), qn('a:wavAudioFile'), qn('a:quickTimeFile')))
                    if media:
                        report.append('slide %d: video/audio kept as poster image only' % sno)
                        for m_ in media:
                            m_.getparent().remove(m_)
                        for nvpr in new.iter(qn('p:nvPr')):
                            for ext_ in nvpr.findall(qn('p:extLst')):
                                nvpr.remove(ext_)
                    remap_embeds(new, ss.part, ds.part, rels, report, sno)
                    set_xfrm(new, *T(g))
                    _strip_ph(new)
                    ds.shapes._spTree.append(new)
                elif k == 'chart' and g:
                    new = copy.deepcopy(el)
                    cid = new.find('.//' + qn('c:chart')) if False else None
                    for node in new.iter():
                        if node.tag.endswith('}chart') and node.get(qn('r:id')):
                            node.set(qn('r:id'), rels.chart(ss.part, node.get(qn('r:id')), ds.part))
                    set_xfrm(new, *T(g))
                    ds.shapes._spTree.append(new)
                elif k == 'phbody' and g:
                    l, t_, w, h = T(g)
                    tb = build_textbox(ds, l, t_, w, h, 'Body Text')
                    tx_new = tb._element.find(qn('p:txBody'))
                    tx_src = el.find(qn('p:txBody'))
                    for p in tx_new.findall(qn('a:p')):
                        tx_new.remove(p)
                    for p in tx_src.findall(qn('a:p')):
                        tx_new.append(copy.deepcopy(p))
                    sc = fontscale_of(tx_src)
                    restyle_txbody(tx_new, fill_new=None, def_color='000000', f=fscale * sc, mode='body', theme=theme)
                    fit_text(tx_new, w, h, 1.25)
                elif k == 'shape' and g:
                    new = copy.deepcopy(el)
                    remap_embeds(new, ss.part, ds.part, rels, report, sno)
                    tag = etree.QName(new).localname
                    l, t_, w, h = T(g)
                    set_xfrm(new, l, t_, w, h)
                    for cn in list(new.iter(qn('a:stCxn'), qn('a:endCxn'))):   # ids are renumbered
                        cn.getparent().remove(cn)
                    targets = [new] if tag in ('sp', 'cxnSp') else \
                        [e for e in new.iter(qn('p:sp'), qn('p:cxnSp'))]
                    for e in targets:
                        restyle_sp(e, fscale, theme, report, sno)
                    ds.shapes._spTree.append(new)
                elif k == 'unsupported':
                    notes_unsupported.append(etree.QName(el).localname)
                    report.append('slide %d: unsupported object (SmartArt/OLE/media) was not converted' % sno)
            except Exception as e:  # noqa
                report.append('slide %d: %s failed (%s: %s)' % (sno, k, type(e).__name__, e))
        _avoid_text_picture_overlap(ds, report, sno)
        if notes_unsupported:
            tb = build_textbox(ds, S.AREA_L, S.AREA_B - 300000, S.AREA_W, 300000, 'Conversion Note')
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = '(원본 슬라이드 %d의 SmartArt/OLE 개체는 자동 변환되지 않았습니다 — 직접 다시 그려 주세요)' % sno
            S.style_rpr(S.run_props(r._r), size_pt=12, color=S.RED, bold=False)
        _notes(ss, ds)
        renumber(ds)

    # co-authoring history / stale thumbnail of the template: drop them (they describe slides that no longer exist)
    for rid, rel in list(tpl.part.rels.items()):
        if rel.reltype.endswith(('/changesInfo', '/revisionInfo')) or 'changesInfo' in rel.reltype or 'revisionInfo' in rel.reltype:
            tpl.part.drop_rel(rid)
    pkg = tpl.part.package
    for rid, rel in list(pkg._rels.items()) if hasattr(pkg, '_rels') else []:
        if rel.reltype.endswith('/thumbnail'):
            pkg._rels.pop(rid)

    tpl.save(out_path)
    return report


def _has_fill_or_line(el):
    sp = el.find(qn('p:spPr')) if etree.QName(el).localname != 'grpSp' else None
    if etree.QName(el).localname == 'grpSp':
        return True
    if sp is None:
        return False
    if any(sp.find(qn(t)) is not None for t in ('a:solidFill', 'a:gradFill', 'a:pattFill', 'a:blipFill')):
        return True
    ln = sp.find(qn('a:ln'))
    if ln is not None and ln.find(qn('a:noFill')) is None and len(ln):
        return True
    st = el.find(qn('p:style'))
    if st is not None and sp.find(qn('a:noFill')) is None:
        fr = st.find(qn('a:fillRef'))
        if fr is not None and fr.get('idx', '0') != '0' and not has_visible_text(el) is False:
            return True
        if fr is not None and fr.get('idx', '0') != '0':
            return True
    return False


def _is_decoration(sh, slide_h):
    """Thin lines / bars near the top (title underlines, accent bars) that the template already provides."""
    el = sh._element
    tag = etree.QName(el).localname
    if tag not in ('sp', 'cxnSp') or has_visible_text(el):
        return False
    g = geom_of(sh)
    if not g:
        return False
    l, t, w, h = g
    return h <= 130000 and w > 0.12 * 12192000 and t < 0.24 * slide_h


def _wants_bullet_layout(tx, sp):
    """Plain text box (no fill/line) whose paragraphs are bullets or multi-level -> guide bullet layout."""
    paras = tx.findall(qn('a:p'))
    n_text = 0
    bullets = False
    lv = False
    for p in paras:
        if not ''.join(t.text or '' for t in p.iter(qn('a:t'))).strip():
            continue
        n_text += 1
        ppr = p.find(qn('a:pPr'))
        if ppr is not None:
            if ppr.find(qn('a:buChar')) is not None or ppr.find(qn('a:buAutoNum')) is not None:
                bullets = True
            if int(ppr.get('lvl', 0)) > 0:
                lv = True
    return n_text >= 2 and (bullets or lv)


def _strip_ph(el):
    nv = el.find(qn('p:nvPicPr'))
    if nv is not None:
        nvpr = nv.find(qn('p:nvPr'))
        if nvpr is not None:
            for ph in nvpr.findall(qn('p:ph')):
                nvpr.remove(ph)


def _notes(ss, ds):
    try:
        if ss.has_notes_slide and ss.notes_slide.notes_text_frame is not None:
            txt = ss.notes_slide.notes_text_frame.text
            if txt.strip():
                ds.notes_slide.notes_text_frame.text = txt
    except Exception:
        pass


def main():
    ap = argparse.ArgumentParser(description='Convert any PPTX to the BizFlow style.')
    ap.add_argument('input')
    ap.add_argument('-o', '--output')
    ap.add_argument('--template', default=DEFAULT_TEMPLATE)
    a = ap.parse_args()
    out = a.output or os.path.splitext(a.input)[0] + '_BizFlow.pptx'
    rep = convert_deck(a.input, out, a.template)
    print('saved:', out)
    for r in rep:
        print('WARN', r)
    print(json.dumps({'warnings': len(rep)}))


if __name__ == '__main__':
    main()
