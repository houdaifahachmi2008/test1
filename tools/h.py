"""Helper functions for solving the Word exercises with python-docx + raw OOXML."""
import copy, os, re, shutil, subprocess
import docx
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement, parse_xml
from docx.text.paragraph import Paragraph

SCR = '/tmp/claude-0/-home-user-test1/eae850ad-3f54-5dc1-a311-e14af1301275/scratchpad'
SRC = SCR + '/src'
OUT = '/home/user/test1/oplossingen'
WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def src(name):
    return os.path.join(SRC, name)


def open_doc(name):
    return docx.Document(src(name) if not os.path.isabs(name) else name)


def save(d, rel, update_fields=False):
    path = os.path.join(OUT, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if update_fields:
        set_update_fields(d)
    d.save(path)
    return path


def el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k.replace('_', ':', 1)) if '_' in k else qn(k), str(v))
    return e


def set_update_fields(d):
    st = d.settings.element
    for x in st.findall(qn('w:updateFields')):
        st.remove(x)
    u = el('w:updateFields')
    u.set(qn('w:val'), 'true')
    # schema order is loose enough for Word; put near the end
    st.append(u)


# ---------------------------------------------------------------- styles
def style(d, name):
    return d.styles[name]


def _elm(target):
    e = getattr(target, 'element', None)
    return e if e is not None else target._element


def font(target, name=None, size=None, bold=None, italic=None, color=None,
         smallcaps=None, allcaps=None, underline=None):
    """target: style or run."""
    f = target.font
    e = _elm(target)
    if name:
        f.name = name
        rpr = e.get_or_add_rPr()
        rf = rpr.find(qn('w:rFonts'))
        for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            if rf is not None and rf.get(qn(a)) is not None:
                del rf.attrib[qn(a)]
        rf.set(qn('w:ascii'), name); rf.set(qn('w:hAnsi'), name); rf.set(qn('w:cs'), name)
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if color is not None:
        f.color.rgb = RGBColor.from_string(color)
        rpr = e.find(qn('w:rPr'))
        c = rpr.find(qn('w:color')) if rpr is not None else None
        if c is not None:
            for a in ('w:themeColor', 'w:themeShade', 'w:themeTint'):
                if c.get(qn(a)) is not None:
                    del c.attrib[qn(a)]
    if smallcaps is not None:
        f.small_caps = smallcaps
    if allcaps is not None:
        f.all_caps = allcaps
    if underline is not None:
        f.underline = underline


def para(target, before=None, after=None, line=None, align=None, left=None,
         first=None, right=None, keep_next=None, hanging=None, line_exact=None):
    """target: style or paragraph. line = multiple (e.g. 1.15)."""
    pf = target.paragraph_format
    if before is not None:
        pf.space_before = Pt(before)
    if after is not None:
        pf.space_after = Pt(after)
    if line is not None:
        pf.line_spacing = line
    if line_exact is not None:
        from docx.enum.text import WD_LINE_SPACING
        pf.line_spacing = Pt(line_exact)
    if align is not None:
        pf.alignment = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'center': WD_ALIGN_PARAGRAPH.CENTER,
                        'right': WD_ALIGN_PARAGRAPH.RIGHT, 'justify': WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
    if left is not None:
        pf.left_indent = Cm(left)
    if right is not None:
        pf.right_indent = Cm(right)
    if first is not None:
        pf.first_line_indent = Cm(first)
    if hanging is not None:
        pf.first_line_indent = Cm(-hanging)
    if keep_next is not None:
        pf.keep_with_next = keep_next


def new_style(d, name, base='Normal', next_style=None, ptype=1):
    from docx.enum.style import WD_STYLE_TYPE
    s = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH if ptype == 1 else WD_STYLE_TYPE.CHARACTER)
    s.base_style = d.styles[base]
    s.quick_style = True
    if next_style:
        s.next_paragraph_style = d.styles[next_style]
    return s


def clear_direct(p, keep_runs_bold=False):
    """Remove direct paragraph + character formatting (Ctrl+Q, Ctrl+Spatie)."""
    ppr = p._p.pPr
    if ppr is not None:
        for c in list(ppr):
            if c.tag not in (qn('w:pStyle'), qn('w:sectPr'), qn('w:numPr')):
                ppr.remove(c)
    for r in p._p.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is not None:
            for c in list(rpr):
                if c.tag not in (qn('w:rStyle'),):
                    rpr.remove(c)


def set_text(p, text):
    """Replace text of paragraph keeping first run's formatting."""
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def paragraphs(d):
    return d.paragraphs


def find_para(d, startswith=None, contains=None, after=None):
    for i, p in enumerate(d.paragraphs):
        if after is not None and i <= after:
            continue
        t = p.text.strip()
        if startswith and t.startswith(startswith):
            return p
        if contains and contains in t:
            return p
    raise KeyError(startswith or contains)


def insert_paragraph_after(p, text='', style=None):
    new_p = OxmlElement('w:p')
    p._p.addnext(new_p)
    np_ = Paragraph(new_p, p._parent)
    if text:
        np_.add_run(text)
    if style is not None:
        np_.style = style
    return np_


def insert_paragraph_before(p, text='', style=None):
    return p.insert_paragraph_before(text, style)


def delete_paragraph(p):
    p._p.getparent().remove(p._p)


def page_break_before(p):
    p.paragraph_format.page_break_before = True


def add_page_break_run(p):
    p.add_run().add_break(WD_BREAK.PAGE)


# ---------------------------------------------------------------- fields
def field_runs(instr, result='', rpr=None, dirty=False):
    """Return list of w:r elements forming a complex field."""
    def mk(child):
        r = OxmlElement('w:r')
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        r.append(child)
        return r
    b = el('w:fldChar'); b.set(qn('w:fldCharType'), 'begin')
    if dirty:
        b.set(qn('w:dirty'), 'true')
    it = el('w:instrText'); it.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); it.text = ' %s ' % instr
    s = el('w:fldChar'); s.set(qn('w:fldCharType'), 'separate')
    e = el('w:fldChar'); e.set(qn('w:fldCharType'), 'end')
    runs = [mk(b), mk(it), mk(s)]
    if isinstance(result, str):
        results = result.split('\n')
        for i, line in enumerate(results):
            if i:
                runs.append(mk(el('w:br')))
            t = el('w:t'); t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); t.text = line
            runs.append(mk(t))
    else:  # list of prepared elements (runs/paragraph-level not supported here)
        runs.extend(result)
    runs.append(mk(e))
    return runs


def add_field(p, instr, result='', rpr=None, dirty=False):
    for r in field_runs(instr, result, rpr, dirty):
        p._p.append(r)
    return p


def rpr_xml(name=None, size=None, bold=False, italic=False, smallcaps=False, color=None):
    rpr = OxmlElement('w:rPr')
    if name:
        rf = el('w:rFonts'); rf.set(qn('w:ascii'), name); rf.set(qn('w:hAnsi'), name); rf.set(qn('w:cs'), name)
        rpr.append(rf)
    if bold:
        rpr.append(el('w:b'))
    if italic:
        rpr.append(el('w:i'))
    if smallcaps:
        rpr.append(el('w:smallCaps'))
    if color:
        c = el('w:color'); c.set(qn('w:val'), color); rpr.append(c)
    if size:
        s = el('w:sz'); s.set(qn('w:val'), str(int(size * 2))); rpr.append(s)
        s = el('w:szCs'); s.set(qn('w:val'), str(int(size * 2))); rpr.append(s)
    return rpr


def toc_paragraphs(entries, instr='TOC \\o "1-3" \\h \\z \\u', styles=None, tab_pos=9062):
    """Build TOC as list of w:p elements: field begins in first, ends in last.
    entries: list of (level, text, page). Uses TOC n styles."""
    ps = []
    n = len(entries)
    for i, (lvl, text, page) in enumerate(entries):
        p = OxmlElement('w:p')
        ppr = el('w:pPr')
        ps_ = el('w:pStyle'); ps_.set(qn('w:val'), (styles or {}).get(lvl, 'TOC%d' % lvl) if isinstance(lvl, int) else lvl)
        ppr.append(ps_)
        tabs = el('w:tabs')
        if '\t' in text:
            lt = el('w:tab'); lt.set(qn('w:val'), 'left'); lt.set(qn('w:pos'), str(int(Cm(0.4 * ((lvl if isinstance(lvl, int) else 1) - 1) + 0.6 + 0.3 * text.split('\t')[0].count('.')).twips)))
            tabs.append(lt)
        tab = el('w:tab'); tab.set(qn('w:val'), 'right'); tab.set(qn('w:leader'), 'dot'); tab.set(qn('w:pos'), str(tab_pos))
        tabs.append(tab); ppr.append(tabs)
        p.append(ppr)
        if i == 0:
            b = el('w:fldChar'); b.set(qn('w:fldCharType'), 'begin')
            r = OxmlElement('w:r'); r.append(b); p.append(r)
            r = OxmlElement('w:r'); it = el('w:instrText'); it.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); it.text = ' %s ' % instr; r.append(it); p.append(r)
            r = OxmlElement('w:r'); s = el('w:fldChar'); s.set(qn('w:fldCharType'), 'separate'); r.append(s); p.append(r)
        for k, part in enumerate(text.split('\t')):
            if k:
                r = OxmlElement('w:r'); r.append(el('w:tab')); p.append(r)
            r = OxmlElement('w:r'); t = el('w:t'); t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); t.text = part; r.append(t); p.append(r)
        r = OxmlElement('w:r'); r.append(el('w:tab')); p.append(r)
        r = OxmlElement('w:r'); t = el('w:t'); t.text = str(page); r.append(t); p.append(r)
        if i == n - 1:
            r = OxmlElement('w:r'); e = el('w:fldChar'); e.set(qn('w:fldCharType'), 'end'); r.append(e); p.append(r)
        ps.append(p)
    if not entries:
        p = OxmlElement('w:p')
        for typ in ('begin',):
            r = OxmlElement('w:r'); b = el('w:fldChar'); b.set(qn('w:fldCharType'), 'begin'); r.append(b); p.append(r)
        r = OxmlElement('w:r'); it = el('w:instrText'); it.text = ' %s ' % instr; r.append(it); p.append(r)
        r = OxmlElement('w:r'); s = el('w:fldChar'); s.set(qn('w:fldCharType'), 'separate'); r.append(s); p.append(r)
        r = OxmlElement('w:r'); e = el('w:fldChar'); e.set(qn('w:fldCharType'), 'end'); r.append(e); p.append(r)
        ps.append(p)
    return ps


def ensure_toc_styles(d, levels=3, font_name=None, size=None):
    from docx.enum.style import WD_STYLE_TYPE
    for i in range(1, levels + 1):
        name = 'toc %d' % i
        try:
            s = d.styles[name]
        except KeyError:
            s = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            s.element.set(qn('w:styleId'), 'TOC%d' % i)
            s.base_style = d.styles['Normal']
            s.next_paragraph_style = d.styles['Normal']
            ui = el('w:uiPriority'); ui.set(qn('w:val'), '39'); s.element.append(ui)
            s.element.append(el('w:unhideWhenUsed'))
        s.paragraph_format.left_indent = Cm(0.4 * (i - 1))
        s.paragraph_format.space_after = Pt(4 if i > 1 else 6)
        s.paragraph_format.space_before = Pt(6 if i == 1 else 0)
        s.font.small_caps = False; s.font.all_caps = False; s.font.italic = False
        s.font.bold = (i == 1)
        if font_name:
            font(s, name=font_name)
        if size:
            s.font.size = Pt(size)


def heading_entries(d, levels=3, start_index=0):
    """List (level, text) of heading paragraphs."""
    res = []
    for i, p in enumerate(d.paragraphs):
        if i < start_index:
            continue
        nm = p.style.name if p.style is not None else ''
        m = re.match(r'(?i)heading (\d)$', nm)
        if m and int(m.group(1)) <= levels and p.text.strip():
            res.append((int(m.group(1)), p.text.strip()))
    return res


# ---------------------------------------------------------------- page computation via LibreOffice
def render_pdf(docx_path, outdir=None):
    outdir = outdir or os.path.join(SCR, 'render')
    os.makedirs(outdir, exist_ok=True)
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', outdir, docx_path],
                   check=True, capture_output=True, timeout=240)
    return os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + '.pdf')


def pdf_pages_text(pdf):
    out = subprocess.run(['pdftotext', '-layout', pdf, '-'], capture_output=True, text=True).stdout
    return out.split('\f')


def norm(s):
    return re.sub(r'\s+', ' ', s).strip().lower()


def find_pages(pdf, texts, start_page=1):
    """Return page number (1-based) of first occurrence of each text, searching in order."""
    pages = [norm(t) for t in pdf_pages_text(pdf)]
    res = []
    cur = start_page - 1
    for t in texts:
        key = norm(t)[:40]
        found = None
        for i in range(cur, len(pages)):
            if key in pages[i]:
                found = i; break
        if found is None:
            for i in range(len(pages)):
                if key in pages[i]:
                    found = i; break
        res.append((found + 1) if found is not None else '')
        if found is not None:
            cur = found
    return res


# ---------------------------------------------------------------- sections
def add_section_break_after(p, start='nextPage', copy_from=None):
    """Turn paragraph p into the last paragraph of a section (inserting sectPr in its pPr).
    The new sectPr is copied from copy_from (a sectPr element) or from the body sectPr."""
    body = p._p.getparent()
    src_sect = copy_from if copy_from is not None else body.find(qn('w:sectPr'))
    sp = copy.deepcopy(src_sect)
    # headers/footers references are inherited if absent; keep them as is
    ppr = p._p.get_or_add_pPr()
    old = ppr.find(qn('w:sectPr'))
    if old is not None:
        ppr.remove(old)
    ppr.append(sp)
    return sp


def set_sect_type(sectPr, val):
    t = sectPr.find(qn('w:type'))
    if t is None:
        t = el('w:type')
        # type must come after footnotePr/endnotePr, before pgSz
        pgsz = sectPr.find(qn('w:pgSz'))
        if pgsz is not None:
            pgsz.addprevious(t)
        else:
            sectPr.insert(0, t)
    t.set(qn('w:val'), val)


def sect_pgnum(sectPr, fmt=None, start=None):
    pn = sectPr.find(qn('w:pgNumType'))
    if pn is None:
        pn = el('w:pgNumType')
        anchor = None
        for tag in ('w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid'):
            anchor = sectPr.find(qn(tag))
            if anchor is not None:
                break
        if anchor is not None:
            anchor.addprevious(pn)
        else:
            sectPr.append(pn)
    if fmt:
        pn.set(qn('w:fmt'), fmt)
    if start is not None:
        pn.set(qn('w:start'), str(start))
    return pn


SECT_ORDER = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar',
              'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote',
              'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange']


def sect_insert(sectPr, child):
    """Insert child into sectPr respecting schema order (replacing same tag)."""
    tag = child.tag.split('}')[1]
    for old in sectPr.findall(child.tag):
        if tag not in ('headerReference', 'footerReference'):
            sectPr.remove(old)
    idx = SECT_ORDER.index(tag)
    for i, c in enumerate(list(sectPr)):
        ctag = c.tag.split('}')[1]
        if ctag in SECT_ORDER and SECT_ORDER.index(ctag) > idx:
            c.addprevious(child)
            return child
    sectPr.append(child)
    return child


def page_border(sectPr, val='single', sz_pt=3, color='auto', space_pt=(24, 24, 24, 24), offset='page'):
    """space_pt: (top, left, bottom, right) in points."""
    pb = el('w:pgBorders')
    pb.set(qn('w:offsetFrom'), offset)
    for side, sp in zip(('top', 'left', 'bottom', 'right'), space_pt):
        b = el('w:' + side)
        b.set(qn('w:val'), val)
        b.set(qn('w:sz'), str(int(sz_pt * 8)))
        b.set(qn('w:space'), str(sp))
        b.set(qn('w:color'), color)
        pb.append(b)
    sect_insert(sectPr, pb)


def valign(sectPr, val='center'):
    v = el('w:vAlign'); v.set(qn('w:val'), val)
    sect_insert(sectPr, v)


# ---------------------------------------------------------------- images
def add_picture_run(p, path, width_cm=None, height_cm=None):
    from PIL import Image
    w, hh = Image.open(path).size
    if width_cm and not height_cm:
        height_cm = width_cm * hh / w
    elif height_cm and not width_cm:
        width_cm = height_cm * w / hh
    elif not width_cm and not height_cm:
        width_cm, height_cm = w / 96 * 2.54, hh / 96 * 2.54
    r = p.add_run()
    r.add_picture(path, width=Cm(width_cm), height=Cm(height_cm))
    return r


# ---------------------------------------------------------------- misc
def body_paragraph_index(d, p):
    for i, q in enumerate(d.paragraphs):
        if q._p is p._p:
            return i
    return -1


def copy_file(srcname, rel):
    path = os.path.join(OUT, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    shutil.copy(src(srcname), path)
    return path


BUILTIN_IDS = {'Title': 'Title', 'Heading 1': 'Heading1', 'Heading 2': 'Heading2', 'Heading 3': 'Heading3',
               'Caption': 'Caption', 'Footer': 'Footer', 'Header': 'Header', 'footnote text': 'FootnoteText',
               'footnote reference': 'FootnoteReference', 'table of figures': 'TableofFigures',
               'Bibliography': 'Bibliography', 'Subtitle': 'Subtitle'}


def get_style(d, name, base='Normal', ptype=1):
    """Get a style, creating a built-in one if it is only latent."""
    from docx.enum.style import WD_STYLE_TYPE
    try:
        return d.styles[name]
    except KeyError:
        s = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH if ptype == 1 else WD_STYLE_TYPE.CHARACTER)
        if name in BUILTIN_IDS:
            s.element.set(qn('w:styleId'), BUILTIN_IDS[name])
        if base and ptype == 1:
            s.base_style = d.styles[base]
            s.next_paragraph_style = d.styles['Normal']
        s.quick_style = True
        if name.startswith('Heading'):
            lvl = int(name[-1])
            s.paragraph_format.keep_with_next = True
            ppr = s.element.get_or_add_pPr()
            o = el('w:outlineLvl'); o.set(qn('w:val'), str(lvl - 1)); ppr.append(o)
            s.font.bold = True
            s.font.size = Pt({1: 16, 2: 13, 3: 12}.get(lvl, 11))
            s.paragraph_format.space_before = Pt(12)
            s.paragraph_format.space_after = Pt(6)
        if name == 'Title':
            s.font.size = Pt(26)
        return s


def strip_run_font(p, size=True, fontname=True, color=False):
    for r in p._p.iter(qn('w:r')):
        rpr = r.find(qn('w:rPr'))
        if rpr is None:
            continue
        for c in list(rpr):
            if (fontname and c.tag == qn('w:rFonts')) or (size and c.tag in (qn('w:sz'), qn('w:szCs'))) or (color and c.tag == qn('w:color')):
                rpr.remove(c)


def strip_para_spacing(p):
    ppr = p._p.pPr
    if ppr is not None:
        for c in list(ppr):
            if c.tag in (qn('w:spacing'), qn('w:ind'), qn('w:jc')):
                ppr.remove(c)


def _page_labels(pdf):
    """physical page -> displayed label is assumed identical (no offset support)."""
    return None


def build_toc(d, anchor_el, entries_fn, instr='TOC \\o "1-3" \\h \\z \\u', title='Inhoudsopgave',
              title_style=None, page_offset=0, break_after=True, toc_styles=None, before=True):
    """Insert a TOC before (or after) anchor_el (an lxml element in body).
    entries_fn(d) -> list of (level, text). Page numbers are computed with a LibreOffice render.
    Returns list of inserted elements."""
    import tempfile
    entries = entries_fn(d)
    inserted = []
    if title:
        tp = OxmlElement('w:p')
        ppr = el('w:pPr'); pst = el('w:pStyle'); pst.set(qn('w:val'), title_style or sid(d, 'TOC Heading')); ppr.append(pst); tp.append(ppr)
        r = OxmlElement('w:r'); t = el('w:t'); t.text = title; r.append(t); tp.append(r)
        inserted.append(tp)
    sp = d.element.body.find(qn('w:sectPr'))
    pgw = int(sp.find(qn('w:pgSz')).get(qn('w:w'))); mar = sp.find(qn('w:pgMar'))
    tab_pos = pgw - int(mar.get(qn('w:left'))) - int(mar.get(qn('w:right')))
    tstyles = {i: sid(d, 'toc %d' % i) for i in range(1, 10) if ('toc %d' % i) in [s.name for s in d.styles]}
    placeholder = toc_paragraphs([(l, 'x' * min(len(t), 60), 0) for l, t in entries], instr, styles=tstyles, tab_pos=tab_pos)
    inserted.extend(placeholder)
    if break_after:
        bp = OxmlElement('w:p'); r = OxmlElement('w:r'); b = el('w:br'); b.set(qn('w:type'), 'page'); r.append(b); bp.append(r)
        inserted.append(bp)
    for e in inserted:
        if before:
            anchor_el.addprevious(e)
        else:
            anchor_el.addnext(e); anchor_el = e
    tmp = os.path.join(SCR, 'render', 'tocpass.docx')
    os.makedirs(os.path.dirname(tmp), exist_ok=True)
    d.save(tmp)
    pdf = render_pdf(tmp)
    pages = find_pages(pdf, [t.split('\t')[-1] for _, t in entries])
    pages = [(p + page_offset) if isinstance(p, int) else p for p in pages]
    real = toc_paragraphs([(l, t, p) for (l, t), p in zip(entries, pages)], instr, styles=tstyles, tab_pos=tab_pos)
    for old, new in zip(placeholder, real):
        old.addprevious(new); old.getparent().remove(old)
    return entries, pages


def ensure_toc_heading(d, name='TOC Heading', size=16, color=None, font_name=None):
    from docx.enum.style import WD_STYLE_TYPE
    try:
        s = d.styles[name]
    except KeyError:
        s = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.element.set(qn('w:styleId'), 'TOCHeading')
        s.base_style = d.styles['Normal']
        s.next_paragraph_style = d.styles['Normal']
        s.font.bold = True
        s.font.size = Pt(size)
        s.paragraph_format.space_after = Pt(18)
        s.paragraph_format.space_before = Pt(0)
    if color:
        font(s, color=color)
    if font_name:
        font(s, name=font_name)
    return s


def number_headings(d, levels=3, style_ids=None, fmt_lvl=None):
    """Link a multilevel list (1 / 1.1 / 1.1.1) to the heading styles."""
    numbering = d.part.numbering_part.element
    ids = [int(a.get(qn('w:abstractNumId'))) for a in numbering.findall(qn('w:abstractNum'))]
    aid = max(ids + [0]) + 10
    nids = [int(n.get(qn('w:numId'))) for n in numbering.findall(qn('w:num'))]
    nid = max(nids + [0]) + 10
    style_ids = [sid(d, x) if ' ' in x else x for x in (style_ids or ['Heading %d' % i for i in range(1, levels + 1)])]
    lv = ''
    for i in range(9):
        text = '.'.join('%%%d' % (k + 1) for k in range(i + 1))
        ps = '<w:pStyle w:val="%s"/>' % style_ids[i] if i < len(style_ids) else ''
        ind = int(Cm(0.76 + 0.25 * i).twips) if i else int(Cm(0.76).twips)
        lv += ('<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="decimal"/>%s'
               '<w:lvlText w:val="%s"/><w:lvlJc w:val="left"/>'
               '<w:pPr><w:ind w:left="%d" w:hanging="%d"/></w:pPr></w:lvl>') % (i, ps, text, ind, ind)
    a = parse_xml('<w:abstractNum xmlns:w="%s" w:abstractNumId="%d"><w:multiLevelType w:val="multilevel"/>%s</w:abstractNum>' % (WNS, aid, lv))
    first_num = numbering.find(qn('w:num'))
    if first_num is not None:
        first_num.addprevious(a)
    else:
        numbering.append(a)
    n = parse_xml('<w:num xmlns:w="%s" w:numId="%d"><w:abstractNumId w:val="%d"/></w:num>' % (WNS, nid, aid))
    numbering.append(n)
    for i, stid in enumerate(style_ids):
        st = None
        for s in d.styles:
            if s.style_id == stid:
                st = s
        if st is None:
            continue
        ppr = st.element.get_or_add_pPr()
        for old in ppr.findall(qn('w:numPr')):
            ppr.remove(old)
        npr = parse_xml('<w:numPr xmlns:w="%s"><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % (WNS, i, nid))
        # numPr goes after keepNext/keepLines/pageBreakBefore/framePr/widowControl
        anchor = None
        for tag in ('w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
                    'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd',
                    'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap',
                    'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr'):
            anchor = ppr.find(qn(tag))
            if anchor is not None:
                break
        if anchor is not None:
            anchor.addprevious(npr)
        else:
            ppr.append(npr)
        ind = ppr.find(qn('w:ind'))
        if ind is not None:
            ppr.remove(ind)
    return nid


def toc_entries_with_numbers(d, levels=3):
    """Heading entries with computed outline numbers prefix (for headings numbered via number_headings)."""
    cnt = [0] * 9
    res = []
    for lvl, text in heading_entries(d, levels=9):
        cnt[lvl - 1] += 1
        for k in range(lvl, 9):
            cnt[k] = 0
        if lvl <= levels:
            res.append((lvl, '.'.join(str(c) for c in cnt[:lvl]) + '\t' + text))
    return res


def sid(d, name):
    return get_style(d, name).style_id


VNS = 'urn:schemas-microsoft-com:vml'


def hf_reset(hf):
    """Unlink header/footer from previous and clear content; return first paragraph."""
    hf.is_linked_to_previous = False
    el_ = hf._element
    ps = el_.findall(qn('w:p'))
    for x in list(el_):
        if x.tag in (qn('w:p'), qn('w:tbl'), qn('w:sdt')):
            el_.remove(x)
    p = hf.add_paragraph()
    return p


def set_hf_style(p, style_name):
    try:
        p.style = p.part.document.styles[style_name] if hasattr(p.part, 'document') else style_name
    except Exception:
        pass


def add_page_field(p, fmt=None, rpr=None):
    instr = 'PAGE' + (' \\* %s' % fmt if fmt else '') + ' \\* MERGEFORMAT'
    add_field(p, instr, '1', rpr)


def add_text(p, text, **kw):
    r = p.add_run(text)
    if kw:
        font(r, **kw)
    return r


def circle_page_number(p, color='4472C4', size_pt=36, offset_top_pt=20, halign='right'):
    """VML circle with PAGE field inside (like the 'Cirkel' gallery page number)."""
    flds = ''.join(x.xml if hasattr(x, 'xml') else '' for x in [])
    xml = ('<w:r xmlns:w="%s" xmlns:v="%s" xmlns:o="urn:schemas-microsoft-com:office:office">'
           '<w:pict><v:oval id="_x0000_s%d" style="position:absolute;margin-left:0;margin-top:%dpt;width:%dpt;height:%dpt;z-index:251659264;'
           'mso-position-horizontal:%s;mso-position-horizontal-relative:margin;mso-position-vertical-relative:page" fillcolor="#%s" stroked="f">'
           '<v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:pPr><w:spacing w:before="160" w:after="0"/><w:jc w:val="center"/></w:pPr>'
           '<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
           '<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
           '<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
           '<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:t>1</w:t></w:r>'
           '<w:r><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
           '</w:p></w:txbxContent></v:textbox></v:oval></w:pict></w:r>') % (WNS, VNS, 2049 + id(p) % 1000, offset_top_pt, size_pt, size_pt, halign, color)
    p._p.append(parse_xml(xml))


def inline_to_anchor(run, x_cm, y_cm, relh='page', relv='page', behind=False, wrap='square'):
    """Convert the inline picture in run to a floating (anchored) picture at given position."""
    inline = run._r.find('.//' + qn('wp:inline'))
    WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
    extent = inline.find(qn('wp:extent'))
    docpr = inline.find(qn('wp:docPr'))
    graphic = inline.find('{http://schemas.openxmlformats.org/drawingml/2006/main}graphic')
    anchor = parse_xml(
        '<wp:anchor xmlns:wp="%s" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" '
        'behindDoc="%d" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="%s"><wp:posOffset>%d</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="%s"><wp:posOffset>%d</wp:posOffset></wp:positionV>'
        '</wp:anchor>' % (WP, 1 if behind else 0, relh, int(Cm(x_cm)), relv, int(Cm(y_cm))))
    anchor.append(copy.deepcopy(extent))
    anchor.append(parse_xml('<wp:effectExtent xmlns:wp="%s" l="0" t="0" r="0" b="0"/>' % WP))
    anchor.append(parse_xml('<wp:wrapNone xmlns:wp="%s"/>' % WP) if wrap == 'none' else
                  parse_xml('<wp:wrapSquare xmlns:wp="%s" wrapText="bothSides"/>' % WP))
    anchor.append(copy.deepcopy(docpr))
    anchor.append(parse_xml('<wp:cNvGraphicFramePr xmlns:wp="%s"/>' % WP))
    anchor.append(copy.deepcopy(graphic))
    inline.addprevious(anchor)
    inline.getparent().remove(inline)
    return anchor


def set_header_distance(sec, cm):
    sec.header_distance = Cm(cm)


def content_control(p, alias, tag, text, binding_xpath=None, store_item=None, prefix_mappings=None, rpr=None):
    """Plain text content control (sdt) optionally bound to a document property."""
    rp = rpr.xml if rpr is not None else ''
    db = ''
    if binding_xpath:
        db = '<w:dataBinding w:prefixMappings="%s" w:xpath="%s" w:storeItemID="%s"/>' % (prefix_mappings, binding_xpath, store_item)
    xml = ('<w:sdt xmlns:w="%s"><w:sdtPr>%s<w:alias w:val="%s"/><w:tag w:val="%s"/><w:id w:val="%d"/>%s<w:text/></w:sdtPr>'
           '<w:sdtContent><w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:sdtContent></w:sdt>') % (
        WNS, rp, alias, tag, 100000 + abs(hash(alias + text)) % 800000, db, rp, text)
    p._p.append(parse_xml(xml))


CORE_STORE = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}'
CORE_PREFIX = ("xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='http://schemas.openxmlformats.org/package/2006/metadata/core-properties' ")


def style_tabs(st, tabs):
    """Replace tab stops of a paragraph style. tabs: list of (val, cm)."""
    ppr = st.element.get_or_add_pPr()
    for t in ppr.findall(qn('w:tabs')):
        ppr.remove(t)
    for val, cm in tabs:
        st.paragraph_format.tab_stops.add_tab_stop(Cm(cm), {'left': 0, 'center': 1, 'right': 2}[val])


# ---------------------------------------------------------------- footnotes
from lxml import etree
RT_FOOT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'
CT_FOOT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'


class NotesPart:
    def __init__(self, d, kind='footnotes'):
        self.d = d
        self.kind = kind
        self.part = None
        rt = RT_FOOT if kind == 'footnotes' else RT_FOOT.replace('footnotes', 'endnotes')
        for r in d.part.rels.values():
            if r.reltype == rt:
                self.part = r.target_part
        if self.part is None:
            from docx.opc.part import Part
            from docx.opc.packuri import PackURI
            tag = 'footnote' if kind == 'footnotes' else 'endnote'
            xml = ('<w:%s xmlns:w="%s" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                   '<w:%s w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:%s>'
                   '<w:%s w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:%s>'
                   '</w:%s>') % (kind, WNS, tag, tag, tag, tag, kind)
            self.part = Part(PackURI('/word/%s.xml' % kind), CT_FOOT if kind == 'footnotes' else CT_FOOT.replace('footnotes', 'endnotes'),
                             xml.encode('utf-8'), d.part.package)
            d.part.relate_to(self.part, rt)
            ensure_footnote_styles(d)
        if hasattr(self.part, '_element'):
            self.root = self.part._element
            self.xmlpart = True
        else:
            self.root = etree.fromstring(self.part.blob)
            self.xmlpart = False
        self.tag = 'footnote' if kind == 'footnotes' else 'endnote'

    def notes(self):
        return self.root.findall(qn('w:' + self.tag))

    def get(self, nid):
        for n in self.notes():
            if n.get(qn('w:id')) == str(nid):
                return n

    def flush(self):
        if not self.xmlpart:
            self.part._blob = etree.tostring(self.root, xml_declaration=True, encoding='UTF-8', standalone=True)

    def next_id(self):
        return max([int(n.get(qn('w:id'))) for n in self.notes()] + [0]) + 1

    def new_note(self, texts, text_style=None, ref_style=None, rpr=None):
        """texts: list of paragraph strings. returns id."""
        d = self.d
        text_style = text_style or sid(d, 'footnote text' if self.tag == 'footnote' else 'endnote text')
        ref_style = ref_style or sid(d, 'footnote reference' if self.tag == 'footnote' else 'endnote reference')
        nid = self.next_id()
        n = etree.SubElement(self.root, qn('w:' + self.tag)); n.set(qn('w:id'), str(nid))
        for i, t in enumerate(texts):
            p = etree.SubElement(n, qn('w:p'))
            ppr = etree.SubElement(p, qn('w:pPr')); ps = etree.SubElement(ppr, qn('w:pStyle')); ps.set(qn('w:val'), text_style)
            if i == 0:
                r = etree.SubElement(p, qn('w:r')); rp = etree.SubElement(r, qn('w:rPr')); rs = etree.SubElement(rp, qn('w:rStyle')); rs.set(qn('w:val'), ref_style)
                if rpr is not None:
                    for c in rpr:
                        rp.append(copy.deepcopy(c))
                etree.SubElement(r, qn('w:%sRef' % self.tag))
                t = ' ' + t
            r = etree.SubElement(p, qn('w:r'))
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            te = etree.SubElement(r, qn('w:t')); te.text = t; te.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        return nid


def ensure_footnote_styles(d):
    from docx.enum.style import WD_STYLE_TYPE
    names = [s.name for s in d.styles]
    if 'footnote text' not in names:
        s = d.styles.add_style('footnote text', WD_STYLE_TYPE.PARAGRAPH); s.element.set(qn('w:styleId'), 'FootnoteText')
        s.base_style = d.styles['Normal']; s.font.size = Pt(10); s.paragraph_format.space_after = Pt(0)
        s.paragraph_format.line_spacing = 1.0
        s.element.append(el('w:unhideWhenUsed'))
    if 'footnote reference' not in names:
        s = d.styles.add_style('footnote reference', WD_STYLE_TYPE.CHARACTER); s.element.set(qn('w:styleId'), 'FootnoteReference')
        s.font.superscript = True
        s.element.append(el('w:unhideWhenUsed'))


def note_reference_run(d, nid, kind='footnote', rpr=None):
    r = OxmlElement('w:r')
    rp = OxmlElement('w:rPr')
    rs = el('w:rStyle'); rs.set(qn('w:val'), sid(d, '%s reference' % kind)); rp.append(rs)
    if rpr is not None:
        for c in rpr:
            if c.tag != qn('w:rStyle'):
                rp.append(copy.deepcopy(c))
    r.append(rp)
    fr = el('w:%sReference' % kind); fr.set(qn('w:id'), str(nid)); r.append(fr)
    return r


def split_run_at(p, needle, after=True, occurrence=0):
    """Find needle in paragraph text, split the run so that a position right after (or before) it is a run boundary.
    Returns the run element after which (after=True) the insertion should happen."""
    runs = [r for r in p._p.iter(qn('w:r')) if r.find(qn('w:t')) is not None]
    full = ''.join(''.join(t.text or '' for t in r.findall(qn('w:t'))) for r in runs)
    idx = -1
    start = 0
    for _ in range(occurrence + 1):
        idx = full.find(needle, start)
        start = idx + 1
    if idx < 0:
        raise KeyError(needle)
    pos = idx + len(needle) if after else idx
    acc = 0
    for r in runs:
        ts = r.findall(qn('w:t'))
        txt = ''.join(t.text or '' for t in ts)
        if acc + len(txt) >= pos and (after or acc + len(txt) > pos):
            k = pos - acc
            if k == len(txt):
                return r
            if k == 0:
                return r.getprevious()
            # split
            for t in ts[1:]:
                r.remove(t)
            ts[0].text = txt[:k]; ts[0].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            r2 = copy.deepcopy(r)
            r2.findall(qn('w:t'))[0].text = txt[k:]
            r.addnext(r2)
            return r
        acc += len(txt)
    return runs[-1]


def insert_footnote(d, notes, p, needle, texts, kind='footnote', occurrence=0, rpr=None):
    nid = notes.new_note(texts, rpr=rpr)
    r = split_run_at(p, needle, True, occurrence)
    rpr_src = r.find(qn('w:rPr'))
    r.addnext(note_reference_run(d, nid, kind, rpr_src))
    return nid
