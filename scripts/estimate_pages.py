# -*- coding: utf-8 -*-
"""Approximate page count for the docx by stacking XML heights (B5, 182x257mm).

Method: walk the document body in order, measure every paragraph/table/figure
height from the WordprocessingML properties (font size, line spacing, indents,
spacing before/after, table cell wrapping, image extent), add the footnote area
(from word/footnotes.xml), then divide by the text block height (217mm).
A 5% allowance for page-break slack is added at the end (same convention as
the v3 estimate). Calibrated so v3 gives the centre estimate 38.1 pages.
"""
import sys, math, re, zipfile, os
from xml.etree import ElementTree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS = {'w': W, 'wp': WP, 'a': A}

TEXT_W_MM = 122.0
TEXT_H_MM = 217.0
PT_PER_MM = 2.834645669
TWIP_PER_MM = 56.69291339

# Calibration constant: Word "auto" line spacing multiplies the font's single
# line height (~1.2em for Kopub바탕). Tuned to reproduce the v3 centre estimate.
LINE_FACTOR = 1.158
PAGE_SLACK = 1.05


def q(tag):
    return '{%s}%s' % (W, tag)


def para_text(p):
    out = []
    for t in p.iter(q('t')):
        out.append(t.text or '')
    return ''.join(out)


def char_em(ch):
    """Width of a character in em units."""
    o = ord(ch)
    if ch == ' ':
        return 0.3
    if o < 128:
        return 0.52
    if 0x2000 <= o <= 0x206F:  # general punctuation (dashes, quotes, ellipsis)
        return 0.6
    if ch in '·':
        return 0.5
    return 1.0  # Hangul, CJK, fullwidth


def text_em(s):
    return sum(char_em(c) for c in s)


def wrap_lines(s, first_cap, rest_cap):
    if not s:
        return 1
    lines = 1
    cap = first_cap
    used = 0.0
    for ch in s:
        w = char_em(ch)
        if used + w > cap + 1e-6:
            # break before this char; skip leading spaces on new line
            lines += 1
            cap = rest_cap
            used = 0.0
            if ch == ' ':
                continue
        used += w
    return lines


def get_spacing(p):
    pPr = p.find(q('pPr'))
    line = 240.0
    before = after = 0.0
    if pPr is not None:
        sp = pPr.find(q('spacing'))
        if sp is not None:
            if sp.get(q('line')) is not None:
                line = float(sp.get(q('line')))
            if sp.get(q('before')) is not None:
                before = float(sp.get(q('before')))
            if sp.get(q('after')) is not None:
                after = float(sp.get(q('after')))
    return line, before, after


def get_ind(p):
    pPr = p.find(q('pPr'))
    first = left = hanging = 0.0
    if pPr is not None:
        ind = pPr.find(q('ind'))
        if ind is not None:
            if ind.get(q('firstLine')) is not None:
                first = float(ind.get(q('firstLine')))
            if ind.get(q('left')) is not None:
                left = float(ind.get(q('left')))
            if ind.get(q('hanging')) is not None:
                hanging = float(ind.get(q('hanging')))
    return first, left, hanging


def para_font_pt(p, default=10.0):
    mx = 0.0
    for r in p.findall(q('r')):
        rPr = r.find(q('rPr'))
        if rPr is not None:
            sz = rPr.find(q('sz'))
            if sz is not None and sz.get(q('val')):
                mx = max(mx, float(sz.get(q('val'))) / 2.0)
    return mx if mx > 0 else default


def image_height_mm(p):
    h = 0.0
    for ext in p.iter('{%s}extent' % WP):
        cy = ext.get('cy')
        if cy:
            h = max(h, float(cy) / 36000.0)
    return h


def has_page_break(p):
    for br in p.iter(q('br')):
        if br.get(q('type')) == 'page':
            return True
    return False


def para_height_mm(p, default_font=10.0):
    """Return (height_mm, lines, font_pt)."""
    line, before, after = get_spacing(p)
    first, left, hanging = get_ind(p)
    fsz = para_font_pt(p, default_font)
    txt = para_text(p)
    img = image_height_mm(p)
    # width available in em
    avail_pt = TEXT_W_MM * PT_PER_MM
    left_pt = left / 20.0
    hanging_pt = hanging / 20.0
    first_pt = first / 20.0
    rest_cap = max(1.0, (avail_pt - (left_pt if left_pt else hanging_pt)) / fsz)
    if hanging_pt:
        first_cap = rest_cap + hanging_pt / fsz
    else:
        first_cap = rest_cap - first_pt / fsz
    lines = wrap_lines(txt, first_cap, rest_cap)
    line_pt = fsz * (line / 240.0) * LINE_FACTOR
    h = lines * line_pt + before / 20.0 + after / 20.0
    h += img
    return h / PT_PER_MM, lines, fsz


def cell_widths_twips(tbl):
    grid = tbl.find(q('tblGrid'))
    cols = []
    if grid is not None:
        for gc in grid.findall(q('gridCol')):
            w = gc.get(q('w'))
            cols.append(float(w) if w else 0.0)
    if not cols or sum(cols) <= 0:
        # fallback equal widths
        rows = tbl.findall(q('tr'))
        n = max(len(r.findall(q('tc'))) for r in rows) if rows else 1
        cols = [TEXT_W_MM * TWIP_PER_MM / n] * n
    return cols


def table_height_mm(tbl):
    cols = cell_widths_twips(tbl)
    total_tw = TEXT_W_MM * TWIP_PER_MM
    # scale grid to text width if inconsistent
    s = sum(cols)
    if s > 0 and abs(s - total_tw) / total_tw > 0.05:
        cols = [c * total_tw / s for c in cols]
    # cell margins
    top = bottom = 0.0
    tblPr = tbl.find(q('tblPr'))
    if tblPr is not None:
        mar = tblPr.find(q('tblCellMar'))
        if mar is not None:
            for k, var in (('top', 'top'), ('bottom', 'bottom')):
                e = mar.find(q(k))
                if e is not None and e.get(q('w')):
                    if k == 'top':
                        top = float(e.get(q('w')))
                    else:
                        bottom = float(e.get(q('w')))
    if top == 0:
        top = bottom = 40.0
    total = 0.0
    for tr in tbl.findall(q('tr')):
        row_h = 0.0
        tcs = tr.findall(q('tc'))
        for ci, tc in enumerate(tcs):
            w_tw = cols[ci] if ci < len(cols) else cols[-1]
            w_pt = w_tw / 20.0
            cell_h = 0.0
            for p in tc.findall(q('p')):
                line, before, after = get_spacing(p)
                fsz = para_font_pt(p, 9.0)
                txt = para_text(p)
                cap = max(4.0, w_pt / fsz)
                lines = wrap_lines(txt, cap, cap)
                lh = fsz * (line / 240.0) * LINE_FACTOR
                cell_h += lines * lh + before / 20.0 + after / 20.0
            cell_h += (top + bottom) / 20.0
            row_h = max(row_h, cell_h)
        total += row_h
    return total / PT_PER_MM


def footnote_height_mm(xml_bytes):
    root = ET.fromstring(xml_bytes)
    total_pt = 0.0
    for fn in root.findall(q('footnote')):
        fid = fn.get(q('id'))
        if fid in ('-1', '0'):
            continue
        for p in fn.findall(q('p')):
            line, before, after = get_spacing(p)
            fsz = para_font_pt(p, 9.0)
            txt = para_text(p)
            ind = p.find(q('pPr')).find(q('ind')) if p.find(q('pPr')) is not None else None
            left = float(ind.get(q('left'))) if ind is not None and ind.get(q('left')) else 0.0
            cap_pt = TEXT_W_MM * PT_PER_MM - left / 20.0
            cap = max(1.0, cap_pt / fsz)
            lines = wrap_lines(txt, cap, cap)
            # separator line ~ 1 line
            total_pt += lines * fsz * (line / 240.0) * LINE_FACTOR + before / 20.0 + after / 20.0
    return total_pt / PT_PER_MM


def estimate(docx_path, verbose=False):
    z = zipfile.ZipFile(docx_path)
    root = ET.fromstring(z.read('word/document.xml'))
    body = root.find(q('body'))
    fn_xml = z.read('word/footnotes.xml') if 'word/footnotes.xml' in z.namelist() else None
    blocks = []
    for child in list(body):
        tag = child.tag.split('}')[1]
        if tag == 'p':
            h, lines, fsz = para_height_mm(child)
            blocks.append(('p', h, lines, fsz, para_text(child), child))
        elif tag == 'tbl':
            blocks.append(('tbl', table_height_mm(child), 0, 0, '', child))
        elif tag == 'sectPr':
            pass
    cover_h = 0.0
    body_h = 0.0
    seen_break = False
    for kind, h, lines, fsz, txt, el in blocks:
        if kind == 'p' and has_page_break(el) and not seen_break:
            seen_break = True
            continue
        if not seen_break:
            cover_h += h
        else:
            body_h += h
    fn_h = footnote_height_mm(fn_xml) if fn_xml else 0.0
    cover_pages = max(1, math.ceil(cover_h / TEXT_H_MM)) if cover_h > 0 else 1
    total_mm = cover_pages * TEXT_H_MM + body_h + fn_h
    pages_raw = total_mm / TEXT_H_MM
    pages = pages_raw * PAGE_SLACK
    if verbose:
        print('cover_h mm %.1f -> %d pages' % (cover_h, cover_pages))
        print('body_h mm %.1f (%.2f pages)' % (body_h, body_h / TEXT_H_MM))
        print('footnote_h mm %.1f (%.2f pages)' % (fn_h, fn_h / TEXT_H_MM))
        print('pages raw %.2f, with 5%% slack %.2f' % (pages_raw, pages))
    return pages


if __name__ == '__main__':
    for path in sys.argv[1:]:
        print(path)
        print('  pages: %.2f' % estimate(path, verbose=True))
