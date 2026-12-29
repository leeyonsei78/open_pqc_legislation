# -*- coding: utf-8 -*-
"""Build 《법제연구》 (KLRI) submission docx from the KLRI markdown master file."""
import re, sys, os
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
SRC = os.path.join(HERE, '법제연구_PQC입법_초고_v1.md')
OUT = os.path.join(HERE, '법제연구_PQC입법_초고_v1.docx')
DOCS_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(HERE))), 'documents')
FONT = 'Kopub바탕'

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def esc(s):
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


def set_run_font(run, size=10, bold=False, italic=False, color=None):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), FONT)
    rFonts.set(qn('w:hAnsi'), FONT)
    rFonts.set(qn('w:eastAsia'), FONT)
    rFonts.set(qn('w:cs'), FONT)


def set_para_fmt(p, size=10, line=432, before=0, after=0, first=200, left=0, hanging=0,
                 align='both', keep_next=False, keep_lines=False):
    pPr = p._p.get_or_add_pPr()
    for tag in ('w:keepNext', 'w:keepLines', 'w:widowControl', 'w:spacing', 'w:ind', 'w:jc'):
        for e in pPr.findall(qn(tag)):
            pPr.remove(e)
    # order per schema: keepNext, keepLines, widowControl, spacing, ind, jc
    if keep_next:
        e = OxmlElement('w:keepNext'); pPr.append(e)
    if keep_lines:
        e = OxmlElement('w:keepLines'); pPr.append(e)
    wc = OxmlElement('w:widowControl'); wc.set(qn('w:val'), '1'); pPr.append(wc)
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:line'), str(line)); sp.set(qn('w:lineRule'), 'auto')
    sp.set(qn('w:before'), str(before)); sp.set(qn('w:after'), str(after))
    sp.set(qn('w:beforeLines'), '0'); sp.set(qn('w:afterLines'), '0')
    pPr.append(sp)
    ind = OxmlElement('w:ind')
    if left or hanging:
        ind.set(qn('w:left'), str(left if left else hanging))
        if hanging:
            ind.set(qn('w:hanging'), str(hanging))
    elif first:
        ind.set(qn('w:firstLine'), str(first))
    pPr.append(ind)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'both' if align == 'both' else ('center' if align == 'center' else 'left'))
    pPr.append(jc)


def add_footnote_ref(p, fid):
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rStyle = OxmlElement('w:rStyle'); rStyle.set(qn('w:val'), 'FootnoteReference')
    rPr.append(rStyle)
    r.append(rPr)
    fr = OxmlElement('w:footnoteReference'); fr.set(qn('w:id'), str(fid))
    r.append(fr)
    p._p.append(r)


BOLD_RE = re.compile(r'\*\*(.+?)\*\*')
ITAL_RE = re.compile(r'\*(.+?)\*')
FN_RE = re.compile(r'\[\^(\d+)\]')


def split_italic(text):
    """Split a plain chunk into (text, italic) pairs on *...* markers."""
    out = []
    idx = 0
    while idx < len(text):
        m = ITAL_RE.search(text, idx)
        if m:
            if m.start() > idx:
                out.append((text[idx:m.start()], False))
            out.append((m.group(1), True))
            idx = m.end()
        else:
            out.append((text[idx:], False))
            break
    return out


def add_text_with_inline(p, text, size=10, bold=False, fn_map=None, base_bold=False):
    """Add text with **bold**, *italic* and [^n] footnote markers."""
    tokens = []
    # tokenise bold first
    idx = 0
    while idx < len(text):
        m = BOLD_RE.search(text, idx)
        if m:
            if m.start() > idx:
                tokens.append((text[idx:m.start()], base_bold or bold, False))
            tokens.append((m.group(1), True, False))
            idx = m.end()
        else:
            tokens.append((text[idx:], base_bold or bold, False))
            break
    runs = []
    for chunk, b, _ in tokens:
        for piece, it in split_italic(chunk):
            runs.append((piece, b, it))
    for chunk, b, it in runs:
        sub = 0
        for fm in FN_RE.finditer(chunk):
            if fm.start() > sub:
                run = p.add_run(chunk[sub:fm.start()]); set_run_font(run, size, b, it)
            src_id = int(fm.group(1))
            fid = fn_map[src_id] if fn_map else src_id
            add_footnote_ref(p, fid)
            sub = fm.end()
        if sub < len(chunk):
            run = p.add_run(chunk[sub:]); set_run_font(run, size, b, it)


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def set_cell_margins(table, top=20, bottom=20, left=70, right=70):
    tblPr = table._tbl.tblPr
    mar = OxmlElement('w:tblCellMar')
    for k, v in (('top', top), ('bottom', bottom), ('left', left), ('right', right)):
        e = OxmlElement(f'w:{k}'); e.set(qn('w:w'), str(v)); e.set(qn('w:type'), 'dxa'); mar.append(e)
    tblPr.append(mar)


def mark_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    th = OxmlElement('w:tblHeader'); th.set(qn('w:val'), 'true'); trPr.append(th)
    cant = OxmlElement('w:cantSplit'); cant.set(qn('w:val'), 'true'); trPr.append(cant)


def add_table(doc, rows, size=8.5, is_toc=False):
    ncols = len(rows[0])
    tbl = doc.add_table(rows=len(rows), cols=ncols)
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_cell_margins(tbl)
    for ri, row in enumerate(rows):
        for ci in range(ncols):
            cell = tbl.cell(ri, ci)
            txt = row[ci] if ci < len(row) else ''
            cell.text = ''
            parts = txt.split('<br>')
            for pi, part in enumerate(parts):
                p = cell.paragraphs[0] if pi == 0 else cell.add_paragraph()
                set_para_fmt(p, size=size, line=240, before=0, after=0, first=0,
                             align='left' if not is_toc else 'left')
                if is_toc and part.strip().startswith(('Ⅰ', 'Ⅱ', 'Ⅲ', 'Ⅳ', 'Ⅴ', 'Ⅵ', 'Ⅶ')):
                    run = p.add_run(part.strip()); set_run_font(run, size, True)
                else:
                    run = p.add_run(part); set_run_font(run, size, is_toc and pi == 0 and ri == 0)
        if ri == 0 and not is_toc:
            mark_header_row(tbl.rows[0])
            for ci in range(ncols):
                set_cell_shading(tbl.cell(0, ci), 'E7E6E6')
    if is_toc:
        for r in tbl.rows:
            for c in r.cells:
                c.width = Mm(57)
    else:
        # narrow first col slightly for 2-col tables handled by autofit
        pass
    return tbl


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    set_run_font(run, 9)
    fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' PAGE '
    fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'end')
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2)


def add_styles(doc):
    styles_el = doc.styles.element
    # Footnote character style
    xml = (
        f'<w:style xmlns:w="{W_NS}" w:type="character" w:styleId="FootnoteReference">'
        '<w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
    )
    styles_el.append(OxmlElement('x')) if False else None
    from docx.oxml import parse_xml
    styles_el.append(parse_xml(xml))
    xml2 = (
        f'<w:style xmlns:w="{W_NS}" w:type="paragraph" w:styleId="FootnoteText">'
        '<w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:link w:val="FootnoteTextChar"/>'
        '<w:pPr><w:spacing w:before="0" w:after="0" w:line="336" w:lineRule="auto"/>'
        '<w:ind w:left="200" w:hanging="200"/><w:jc w:val="both"/></w:pPr>'
        '<w:rPr><w:rFonts w:ascii="Kopub바탕" w:hAnsi="Kopub바탕" w:eastAsia="Kopub바탕" w:cs="Kopub바탕"/>'
        '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>'
    )
    styles_el.append(parse_xml(xml2))
    xml3 = (
        f'<w:style xmlns:w="{W_NS}" w:type="character" w:styleId="FootnoteTextChar">'
        '<w:name w:val="footnote text Char"/><w:basedOn w:val="DefaultParagraphFont"/>'
        '<w:rPr><w:rFonts w:ascii="Kopub바탕" w:hAnsi="Kopub바탕" w:eastAsia="Kopub바탕"/>'
        '<w:sz w:val="18"/></w:rPr></w:style>'
    )
    styles_el.append(parse_xml(xml3))


def configure_default(doc):
    st = doc.styles['Normal']
    st.font.name = FONT
    st.font.size = Pt(10)
    rPr = st.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.insert(0, rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:eastAsia', 'w:cs'):
        rFonts.set(qn(a), FONT)
    pf = st.paragraph_format
    pf.line_spacing = 1.8
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(10)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def build_footnotes_xml(footnotes):
    parts = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes xmlns:w="{W_NS}">']
    parts.append('<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>')
    parts.append('<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>')
    for fid in sorted(footnotes.keys()):
        text = footnotes[fid]
        rpr = (f'<w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:eastAsia="{FONT}" w:cs="{FONT}"/>'
               '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>')
        rpr_it = (f'<w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" w:eastAsia="{FONT}" w:cs="{FONT}"/>'
                  '<w:i/><w:iCs/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>')
        runs_xml = []
        first = True
        for piece, it in split_italic(text):
            if not piece:
                continue
            val = (' ' + piece) if first else piece
            first = False
            runs_xml.append(f'<w:r>{rpr_it if it else rpr}<w:t xml:space="preserve">{esc(val)}</w:t></w:r>')
        parts.append(
            f'<w:footnote w:id="{fid}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/>'
            '<w:spacing w:before="0" w:after="0" w:line="336" w:lineRule="auto"/>'
            '<w:ind w:left="200" w:hanging="200"/><w:jc w:val="both"/></w:pPr>'
            '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
            + ''.join(runs_xml) + '</w:p></w:footnote>'
        )
    parts.append('</w:footnotes>')
    return ''.join(parts)


def parse_md(md_text):
    body, fn_part = md_text.split('<!-- FOOTNOTES -->')
    fn_defs = {}
    for m in re.finditer(r'^\[\^(\d+)\]:\s*(.*)$', fn_part, flags=re.M):
        fn_defs[int(m.group(1))] = m.group(2).strip()
    cover, main = body.split('<!-- PAGEBREAK -->')
    return cover.strip('\n'), main.strip('\n'), fn_defs


def build_cover(doc, cover_text):
    lines = cover_text.split('\n')
    i = 0
    title_done = False
    while i < len(lines):
        ln = lines[i].rstrip()
        s = ln.strip()
        if not s or s.startswith('<!--'):
            i += 1; continue
        if s.startswith('# '):
            p = doc.add_paragraph()
            set_para_fmt(p, size=18, line=300, before=1200, after=200, first=0, align='center', keep_next=True)
            r = p.add_run(s[2:].strip()); set_run_font(r, 18, True)
            title_done = True
        elif s.startswith('## ') and not any(k in s for k in ('국문초록', 'Abstract')):
            p = doc.add_paragraph()
            set_para_fmt(p, size=11.5, line=280, before=120, after=400, first=0, align='center', keep_next=True)
            r = p.add_run(s[3:].strip()); set_run_font(r, 11.5, True)
        elif s.startswith('- '):
            # meta bullet / keyword line
            if ':' in s or '：' in s:
                p = doc.add_paragraph()
                if s.startswith('- 국문 주제어') or s.startswith('- Keywords'):
                    set_para_fmt(p, size=10, line=320, before=120, after=60, first=0, align='left')
                else:
                    set_para_fmt(p, size=10, line=320, before=0, after=0, first=0, align='center')
                txt = s[2:].strip()
                add_text_with_inline(p, txt, size=10, base_bold=(s.startswith('- 국문 주제어') or s.startswith('- Keywords')))
            i += 1; continue
        elif s.startswith('## 국문초록') or s.startswith('## Abstract'):
            p = doc.add_paragraph()
            set_para_fmt(p, size=10.5, line=300, before=360, after=120, first=0, align='left', keep_next=True)
            r = p.add_run(s[3:].strip()); set_run_font(r, 10.5, True)
        else:
            # abstract paragraph
            p = doc.add_paragraph()
            set_para_fmt(p, size=9.5, line=300, before=0, after=120, first=0, align='both')
            add_text_with_inline(p, s, size=9.5)
        i += 1


def build_main(doc, main_text, fn_defs, fn_map):
    lines = main_text.split('\n')
    i = 0
    in_refs = False
    while i < len(lines):
        raw = lines[i]
        s = raw.strip()
        if not s or s.startswith('<!--') or s == '---':
            i += 1; continue
        # table block
        if s.startswith('|'):
            rows = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                cells = [c.strip() for c in lines[i].strip().strip('|').split('|')]
                if not all(re.fullmatch(r':?-{2,}:?', c or '---') for c in cells):
                    rows.append(cells)
                i += 1
            # detect TOC table: 2 cols and contains Ⅰ and Ⅳ
            is_toc = len(rows) == 1 and len(rows[0]) == 2 and 'Ⅳ' in rows[0][1] and 'Ⅰ' in rows[0][0]
            add_table(doc, rows, size=8.5, is_toc=is_toc)
            continue
        if s.startswith('# ') and not s.startswith('## '):
            p = doc.add_paragraph()
            set_para_fmt(p, size=16, line=280, before=120, after=80, first=0, align='center', keep_next=True)
            r = p.add_run(s[2:].strip()); set_run_font(r, 16, True)
            i += 1; continue
        if s.startswith('@sub '):
            p = doc.add_paragraph()
            set_para_fmt(p, size=12, line=280, before=0, after=200, first=0, align='center', keep_next=True)
            r = p.add_run(s[5:].strip()); set_run_font(r, 12, True)
            i += 1; continue
        if s.startswith('## 《 목 차 〉') or s.startswith('## 《 목 차 〉') or '《 목 차 》' in s and s.startswith('## '):
            p = doc.add_paragraph()
            set_para_fmt(p, size=11, line=240, before=200, after=160, first=0, align='center', keep_next=True)
            r = p.add_run('《 목 차 》'); set_run_font(r, 11, True)
            i += 1; continue
        if s.startswith('## '):
            h = s[3:].strip()
            if h == '참고문헌':
                in_refs = True
            else:
                in_refs = False
            p = doc.add_paragraph()
            set_para_fmt(p, size=11.5, line=260, before=160, after=50, first=0, align='left', keep_next=True)
            r = p.add_run(h); set_run_font(r, 11.5, True)
            i += 1; continue
        if s.startswith('### '):
            h = s[4:].strip()
            p = doc.add_paragraph()
            if in_refs:
                set_para_fmt(p, size=10.5, line=260, before=100, after=20, first=0, align='left', keep_next=True)
                r = p.add_run(h); set_run_font(r, 10.5, True)
            else:
                set_para_fmt(p, size=10.5, line=300, before=100, after=20, first=0, align='left', keep_next=True)
                r = p.add_run(h); set_run_font(r, 10.5, True)
            i += 1; continue
        if s.startswith('#### '):
            h = s[5:].strip()
            p = doc.add_paragraph()
            set_para_fmt(p, size=10, line=360, before=40, after=10, first=0, align='left', keep_next=True)
            r = p.add_run(h); set_run_font(r, 10, True)
            i += 1; continue
        if s.startswith('> '):
            quote_lines = []
            while i < len(lines) and lines[i].strip().startswith('>'):
                quote_lines.append(lines[i].strip().lstrip('>').strip())
                i += 1
            p = doc.add_paragraph()
            set_para_fmt(p, size=9.5, line=320, before=120, after=120, first=0, left=400, align='both')
            add_text_with_inline(p, ' '.join(quote_lines), size=9.5)
            continue
        # figure image: ![alt](relative/path.png)
        m_img = re.match(r'^!\[.*?\]\((.+?)\)\s*$', s)
        if m_img:
            rel = m_img.group(1).strip()
            img_path = rel if os.path.isabs(rel) else os.path.join(REPO, rel)
            p = doc.add_paragraph()
            set_para_fmt(p, size=10, line=240, before=160, after=60, first=0, align='center', keep_next=True)
            run = p.add_run()
            run.add_picture(img_path, width=Mm(118))
            i += 1; continue
        if s.startswith('<표 ') or s.startswith('<그림 '):
            p = doc.add_paragraph()
            if s.startswith('<그림 '):
                set_para_fmt(p, size=9.5, line=260, before=20, after=40, first=0, align='center', keep_lines=True)
            else:
                set_para_fmt(p, size=9.5, line=260, before=80, after=20, first=0, align='center', keep_next=True)
            add_text_with_inline(p, s, size=9.5, base_bold=True)
            i += 1; continue
        if s.startswith('주:'):
            p = doc.add_paragraph()
            set_para_fmt(p, size=8.5, line=260, before=10, after=60, first=0, align='left')
            add_text_with_inline(p, s, size=8.5)
            i += 1; continue
        # reference item (inside 참고문헌 and after ### headings)
        if in_refs and not s.startswith('### '):
            p = doc.add_paragraph()
            set_para_fmt(p, size=10, line=432, before=0, after=0, first=0, left=700, hanging=700, align='both')
            add_text_with_inline(p, s, size=10)
            i += 1; continue
        # normal paragraph
        p = doc.add_paragraph()
        set_para_fmt(p, size=10, line=432, before=0, after=0, first=200, align='both')
        add_text_with_inline(p, s, size=10, fn_map=fn_map)
        i += 1


def main():
    # optional arguments: python3 build_docx.py [src.md [out.docx]]
    src = sys.argv[1] if len(sys.argv) > 1 else SRC
    out = sys.argv[2] if len(sys.argv) > 2 else OUT
    md = open(src, encoding='utf-8').read()
    cover_text, main_text, fn_defs = parse_md(md)

    # map footnote source numbers to sequential ids in order of appearance
    order = [int(x) for x in re.findall(r'\[\^(\d+)\](?!:)', main_text)]
    fn_map = {}
    next_id = 1
    for n in order:
        if n not in fn_map:
            fn_map[n] = next_id; next_id += 1
    footnotes = {}
    for n, fid in fn_map.items():
        footnotes[fid] = fn_defs[n]
    print('footnotes:', len(footnotes), 'order is identity:', all(k == v for k, v in fn_map.items()))

    doc = Document()
    configure_default(doc)
    add_styles(doc)

    sec = doc.sections[0]
    sec.page_width = Mm(182); sec.page_height = Mm(257)
    sec.top_margin = Mm(20); sec.bottom_margin = Mm(20)
    sec.left_margin = Mm(30); sec.right_margin = Mm(30)
    sec.header_distance = Mm(10); sec.footer_distance = Mm(10)
    add_page_number_footer(sec)

    # cover page
    build_cover(doc, cover_text)
    # page break
    p = doc.add_paragraph()
    run = p.add_run(); run.add_break(WD_BREAK.PAGE)

    build_main(doc, main_text, fn_defs, fn_map)

    # core properties
    cp = doc.core_properties
    cp.title = '금융권 양자내성암호 전환 의무의 입법 방안: 자율보안 원칙과의 조화를 중심으로'
    cp.author = '이종재'
    cp.subject = '《법제연구》 제72호 투고본 v1(기준일 2026-12-28, 금융위 PQC 전환 추진 방안·디지털자산 대응 방향 반영)'
    cp.keywords = '양자내성암호, 전자금융거래법, 신용정보법, 자율보안, 법률유보, 암호 민첩성'
    cp.comments = '기준일 2026-12-28 · 소속 Independent Researcher · 각주 77개·표 8개·그림 1개(118mm)'
    import datetime
    cp.created = datetime.datetime(2026, 12, 29, 10, 50)
    cp.modified = datetime.datetime(2026, 12, 29, 10, 50)
    cp.last_modified_by = '이종재'

    # footnotes part
    fn_xml = build_footnotes_xml(footnotes)
    part = Part(PackURI('/word/footnotes.xml'),
                'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                fn_xml.encode('utf-8'), doc.part.package)
    doc.part.relate_to(part, RT.FOOTNOTES)

    out = os.path.abspath(out)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    doc.save(out)
    print('saved', out)
    if os.path.isdir(DOCS_DIR):
        import shutil
        dst = os.path.join(DOCS_DIR, os.path.basename(out))
        shutil.copy2(out, dst)
        print('copied', dst)


if __name__ == '__main__':
    main()
