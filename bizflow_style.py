# -*- coding: utf-8 -*-
"""BizFlow PPT style kit — palette, text/table/shape XML helpers.

Style source: "Claude 업무 활용 가이드_Final.pptx" (look & feel) on top of
"2025 PPT Template - Innovation & QM New.pptx" (master/layouts).
Used by restyle.py, and importable for building new slides by hand.
"""
import colorsys
import copy
import math
import re

from lxml import etree
from pptx.oxml.ns import qn

# ---------------------------------------------------------------- palette
NAVY = '1B2A4A'      # headings, step names, table "#" column
TEXT = '1A1A1A'      # body text, titles
GRAY = '595F6B'      # footnotes / sources / secondary text
ACCENT = '2E5A9C'    # step numbers, emphasis, dark chips
CARD = 'F4F6F9'      # card / callout fill (no outline)
ARROW = 'C3CAD5'     # block arrows between cards
RULE = 'BFBFBF'      # thin horizontal table rules
BLACK = '000000'     # table frame + header underline + vertical rules
RED = 'C0392B'       # warnings / "don't" emphasis (use sparingly)
WHITE = 'FFFFFF'
BULLET_BLUE = '0082FF'   # bullet colour used by the template layouts

FONT = '맑은 고딕'      # every latin/ea/cs run
MONO = ('consolas', 'courier', 'menlo', 'monaco', 'd2coding', 'source code', 'lucida console')

TABLE_STYLE_ID = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'  # "No Style, No Grid"

# content area (EMU) under the template's title bar (bar = 0..617838)
AREA_L, AREA_R = 320040, 11871960
AREA_T, AREA_B = 822960, 6217920
AREA_W, AREA_H = AREA_R - AREA_L, AREA_B - AREA_T
SLIDE_W, SLIDE_H = 12192000, 6858000

NSMAP = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
A = '{%s}' % NSMAP['a']


def sub(parent, tag, **attrs):
    el = etree.SubElement(parent, qn(tag))
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


# ---------------------------------------------------------------- colours
def hex2hls(h):
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    hh, l, s = colorsys.rgb_to_hls(r, g, b)
    return hh * 360, l, s


def hls2hex(h, l, s):
    r, g, b = colorsys.hls_to_rgb((h % 360) / 360, max(0, min(1, l)), max(0, min(1, s)))
    return '%02X%02X%02X' % (round(r * 255), round(g * 255), round(b * 255))


def is_reddish(h):
    hh, l, s = hex2hls(h)
    return s > 0.35 and (hh < 22 or hh > 338) and 0.2 < l < 0.75


def is_bluish(h):
    hh, l, s = hex2hls(h)
    return s > 0.25 and 190 <= hh <= 260


def map_fill(h):
    """Source fill colour -> guide palette fill."""
    if h is None:
        return None
    hh, l, s = hex2hls(h)
    if l > 0.80 or s < 0.08 and l > 0.6:
        return CARD
    if l < 0.22:
        return NAVY
    if is_reddish(h):
        return RED
    return ACCENT


def is_dark(h):
    return h in (NAVY, ACCENT, RED)


def map_text(h, on_fill=None):
    """Source text colour -> guide palette text colour."""
    if on_fill and is_dark(on_fill):
        return WHITE
    if h is None:
        return TEXT
    hh, l, s = hex2hls(h)
    if l > 0.85:
        return TEXT          # white text on a (now light/no) fill
    if is_reddish(h):
        return RED
    if l < 0.30 and s < 0.5:
        return TEXT
    if s < 0.18:
        return GRAY if l > 0.30 else TEXT
    if is_bluish(h) or s >= 0.18:
        return ACCENT if l < 0.6 else GRAY
    return TEXT


# ---------------------------------------------------------------- run / paragraph helpers
def solid(parent_tag_el, hexval):
    sf = etree.Element(qn('a:solidFill'))
    sub(sf, 'a:srgbClr', val=hexval)
    return sf


def style_rpr(rpr, *, size_pt=None, color=None, bold=None, font=FONT, keep_mono=True):
    """Rewrite an a:rPr/a:endParaRPr/a:defRPr so it follows the guide font+colour."""
    mono = False
    lat = rpr.find(qn('a:latin'))
    if keep_mono and lat is not None and any(m in (lat.get('typeface') or '').lower() for m in MONO):
        mono = True
    for tag in ('a:ln', 'a:solidFill', 'a:gradFill', 'a:noFill', 'a:pattFill', 'a:blipFill', 'a:grpFill',
                'a:effectLst', 'a:effectDag', 'a:highlight', 'a:latin', 'a:ea', 'a:cs', 'a:sym'):
        for el in rpr.findall(qn(tag)):
            if mono and tag == 'a:latin':
                continue
            rpr.remove(el)
    if size_pt is not None:
        rpr.set('sz', str(int(round(size_pt * 100))))
    if bold is not None:
        rpr.set('b', '1' if bold else '0')
    for a in ('kern', 'spc', 'baseline'):
        if a in rpr.attrib:
            del rpr.attrib[a]
    idx = 0
    if color:
        rpr.insert(idx, solid(rpr, color)); idx += 1
    if mono:
        lat = rpr.find(qn('a:latin'))
        # keep latin, move after fill
        rpr.remove(lat); rpr.insert(idx, lat); idx += 1
    else:
        e = etree.Element(qn('a:latin')); e.set('typeface', font); rpr.insert(idx, e); idx += 1
    e = etree.Element(qn('a:ea')); e.set('typeface', font); rpr.insert(idx, e); idx += 1
    e = etree.Element(qn('a:cs')); e.set('typeface', font); rpr.insert(idx, e)
    sort_rpr_children(rpr)


_RPR_ORDER = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag',
              'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick',
              'hlinkMouseOver', 'rtl', 'extLst']


def sort_rpr_children(rpr):
    """Schema order of CT_TextCharacterProperties children (PowerPoint 'repairs' files that break it)."""
    kids = list(rpr)
    key = lambda e: _RPR_ORDER.index(etree.QName(e).localname) if etree.QName(e).localname in _RPR_ORDER else 99
    kids_sorted = sorted(kids, key=key)
    if kids_sorted != kids:
        for k in kids:
            rpr.remove(k)
        for k in kids_sorted:
            rpr.append(k)


def run_props(r):
    """Return (rPr, created) for an a:r / a:fld."""
    rpr = r.find(qn('a:rPr'))
    if rpr is None:
        rpr = etree.Element(qn('a:rPr'))
        r.insert(0, rpr)
    return rpr


def solid_hex(parent, theme=None):
    """First solid colour (hex) inside parent (a:solidFill etc.) or None."""
    if parent is None:
        return None
    sf = parent.find(qn('a:solidFill'))
    if sf is None:
        gf = parent.find(qn('a:gradFill'))
        if gf is not None:
            gs = gf.find('.//' + qn('a:gs'))
            if gs is not None:
                return clr_hex(gs, theme)
        return None
    return clr_hex(sf, theme)


def clr_hex(holder, theme=None):
    """Resolve a:srgbClr / a:schemeClr / a:sysClr child of holder to hex (lumMod/lumOff applied)."""
    c = holder.find(qn('a:srgbClr'))
    base = None
    if c is not None:
        base = c.get('val').upper()
    else:
        c = holder.find(qn('a:schemeClr'))
        if c is not None:
            v = c.get('val')
            base = (theme or DEFAULT_THEME).get(v)
            if base is None:
                base = {'tx1': '000000', 'bg1': 'FFFFFF', 'dk1': '000000', 'lt1': 'FFFFFF'}.get(v, '808080')
        else:
            c = holder.find(qn('a:sysClr'))
            if c is not None:
                base = (c.get('lastClr') or '000000').upper()
    if base is None or len(base) != 6:
        return None
    hh, l, s = hex2hls(base)
    for m in c:
        t = etree.QName(m).localname
        v = int(m.get('val', '0')) / 100000
        if t == 'lumMod':
            l *= v
        elif t == 'lumOff':
            l += v
        elif t == 'tint':
            l = l + (1 - l) * (1 - v)
        elif t == 'shade':
            l *= v
    return hls2hex(hh, l, s)


DEFAULT_THEME = {
    'dk1': '000000', 'lt1': 'FFFFFF', 'tx1': '000000', 'bg1': 'FFFFFF',
    'dk2': '0E2841', 'lt2': 'E8E8E8', 'tx2': '0E2841', 'bg2': 'E8E8E8',
    'accent1': '156082', 'accent2': 'E97132', 'accent3': '196B24', 'accent4': '0F9ED5',
    'accent5': 'A02B93', 'accent6': '4EA72E', 'hlink': '467886', 'folHlink': '96607D',
}


def theme_colors(prs):
    """Colour scheme of the first master of a Presentation -> dict."""
    out = dict(DEFAULT_THEME)
    try:
        master = prs.slide_masters[0]
        for rel in master.part.rels.values():
            if rel.reltype.endswith('/theme'):
                x = etree.fromstring(rel.target_part.blob)
                cs = x.find('.//' + A + 'clrScheme')
                for el in cs:
                    name = etree.QName(el).localname
                    ch = el[0]
                    val = ch.get('val') if etree.QName(ch).localname == 'srgbClr' else ch.get('lastClr')
                    if val:
                        out[name] = val.upper()
                out['tx1'], out['bg1'] = out['dk1'], out['lt1']
                out['tx2'], out['bg2'] = out['dk2'], out['lt2']
    except Exception:
        pass
    return out


# ---------------------------------------------------------------- text measurement (rough)
def char_w(ch, sz):
    o = ord(ch)
    if o >= 0x1100 and (o <= 0x11FF or 0x2E80 <= o <= 0xD7FF or 0xF900 <= o <= 0xFAFF or 0xFF00 <= o <= 0xFFEF):
        return sz * 1.0
    if ch == ' ':
        return sz * 0.32
    if ch.isupper() or ch.isdigit():
        return sz * 0.62
    return sz * 0.55


def est_height(paras, width_emu, default_sz=14, line_spacing=1.2):
    """paras: [(text, size_pt, marL_emu, spc_before_pt)] -> EMU height needed."""
    h = 0.0
    for text, sz, marl, spc in paras:
        usable = max(width_emu - marl, 200000) / 12700.0   # pt
        total = sum(char_w(c, sz) for c in text) or sz
        # wrap is word-ish: add 6% slack
        lines = max(1, math.ceil(total * 1.06 / usable))
        h += lines * sz * line_spacing + spc
    return h * 12700


def para_info(p, default_sz):
    text = ''.join(t.text or '' for t in p.iter(qn('a:t')))
    sz = default_sz
    for rp in p.iter(qn('a:rPr')):
        if rp.get('sz'):
            sz = int(rp.get('sz')) / 100
            break
    ppr = p.find(qn('a:pPr'))
    marl = int(ppr.get('marL', 0)) if ppr is not None else 0
    return text, sz, marl


# ---------------------------------------------------------------- table borders
def _ln(tag, w, color):
    ln = etree.Element(qn(tag))
    ln.set('w', str(w)); ln.set('cap', 'flat'); ln.set('cmpd', 'sng'); ln.set('algn', 'ctr')
    sf = sub(ln, 'a:solidFill'); sub(sf, 'a:srgbClr', val=color)
    sub(ln, 'a:prstDash', val='solid')
    sub(ln, 'a:round')
    sub(ln, 'a:headEnd', type='none', w='med', len='med')
    sub(ln, 'a:tailEnd', type='none', w='med', len='med')
    return ln


def set_cell_borders(tc, row, nrows, dense=False):
    """Guide rule: black 1pt frame + black 1pt vertical rules + black line under header row,
    0.5pt BFBFBF rules between body rows."""
    tcpr = tc.find(qn('a:tcPr'))
    if tcpr is None:
        tcpr = etree.SubElement(tc, qn('a:tcPr'))
    for ch in list(tcpr):
        tcpr.remove(ch)
    tcpr.set('marL', '91440' if dense else '137160')
    tcpr.set('marR', '91440' if dense else '137160')
    tcpr.set('marT', '36576' if dense else '73152')
    tcpr.set('marB', '36576' if dense else '73152')
    tcpr.set('anchor', 'ctr')
    top = (BLACK, 12700) if row <= 1 else (RULE, 6350)
    bot = (BLACK, 12700) if row == 0 or row == nrows - 1 else (RULE, 6350)
    tcpr.append(_ln('a:lnL', 12700, BLACK))
    tcpr.append(_ln('a:lnR', 12700, BLACK))
    tcpr.append(_ln('a:lnT', top[1], top[0]))
    tcpr.append(_ln('a:lnB', bot[1], bot[0]))
    sub(tcpr, 'a:noFill')


# ---------------------------------------------------------------- shape builders (for hand-made slides)
def add_card(slide, x, y, w, h, paras, *, fill=CARD, anchor='t', adj=6000):
    """Rounded card as in the guide. paras: list of (text, size_pt, bold, color, align, spc_before_pt)."""
    from pptx.util import Emu
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(x), Emu(y), Emu(w), Emu(h))
    shp.adjustments[0] = adj / 100000.0
    sp = shp._element
    st = sp.find(qn('p:style'))
    if st is not None:
        sp.remove(st)
    sppr = sp.find(qn('p:spPr'))
    for tag in ('a:solidFill', 'a:noFill', 'a:ln', 'a:effectLst'):
        for el in sppr.findall(qn(tag)):
            sppr.remove(el)
    sppr.append(solid(sppr, fill))
    ln = sub(sppr, 'a:ln'); sub(ln, 'a:noFill')
    sub(sppr, 'a:effectLst')
    tx = sp.find(qn('p:txBody'))
    bp = tx.find(qn('a:bodyPr'))
    for k, v in dict(wrap='square', lIns=137160, tIns=73152, rIns=137160, bIns=73152, anchor=anchor).items():
        bp.set(k, str(v))
    for p in tx.findall(qn('a:p')):
        tx.remove(p)
    for text, size, bold, color, align, spc in paras:
        p = sub(tx, 'a:p')
        ppr = sub(p, 'a:pPr', algn=align)
        sb = sub(ppr, 'a:spcBef'); sub(sb, 'a:spcPts', val=int(spc * 100))
        r = sub(p, 'a:r')
        rpr = sub(r, 'a:rPr', lang='ko-KR')
        style_rpr(rpr, size_pt=size, color=color, bold=bold)
        t = sub(r, 'a:t'); t.text = text
    return shp


def add_arrow(slide, x, y, w=320040, h=274320, color=ARROW):
    from pptx.util import Emu
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Emu(x), Emu(y), Emu(w), Emu(h))
    sp = shp._element
    st = sp.find(qn('p:style'))
    if st is not None:
        sp.remove(st)
    sppr = sp.find(qn('p:spPr'))
    sppr.append(solid(sppr, color))
    ln = sub(sppr, 'a:ln'); sub(ln, 'a:noFill')
    sub(sppr, 'a:effectLst')
    return shp
