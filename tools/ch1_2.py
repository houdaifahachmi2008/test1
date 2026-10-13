import sys; sys.path.insert(0, '/tmp/claude-0/-home-user-test1/eae850ad-3f54-5dc1-a311-e14af1301275/scratchpad/tools')
from h import *
D = '1 Basiskennis/1.2 Automatische inhoudsopgave/'


def prep(d, color=None, font_name=None):
    ensure_toc_styles(d, 3)
    ensure_toc_heading(d, color=color, font_name=font_name)


def is_empty(p):
    x = p._p
    return (not p.text.strip() and x.find('.//' + qn('w:drawing')) is None and x.find('.//' + qn('w:pict')) is None
            and x.find('.//' + qn('w:sectPr')) is None and x.find('.//' + qn('w:object')) is None
            and x.find('.//' + qn('w:fldChar')) is None)

# Oefening 01: België 22 ---------------------------------------------------
d = open_doc('België 22.docx')
prep(d)
anchor = d.paragraphs[1]._p           # eerste Kop 1, na de titel
build_toc(d, anchor, lambda d: heading_entries(d, 3))
# titel blijft bovenaan, inhoudsopgave volgt, en de tekst start op een nieuwe pagina
save(d, D + '01 België 22.docx', update_fields=True)

# Oefening 02: PHKjaarverslag ------------------------------------------------
d = open_doc('PHKjaarverslag.docx')
# 1. bestaande koppen een niveau lager, Romeinse deeltitels worden Kop 1
for s in ('Heading 1', 'Heading 2', 'Heading 3', 'Heading 4'):
    get_style(d, s)
shift = {'Heading 3': 'Heading 4', 'Heading 2': 'Heading 3', 'Heading 1': 'Heading 2'}
paras = d.paragraphs
deel2 = False
for i, p in enumerate(paras):
    sid_ = p.style.name
    t = p.text.strip()
    if i >= 40 and sid_ in shift:
        if t:
            p.style = d.styles[shift[sid_]]
        else:
            p.style = d.styles['Normal']
    if re.match(r'^(I|II)\.\s', t):
        clear_direct(p); p.style = d.styles['Heading 1']
        if t.startswith('II'):
            deel2 = True; p.paragraph_format.page_break_before = True
        continue
    if deel2 and sid_ == 'Normal':
        if re.match(r'^\d\.\s', t):
            clear_direct(p); p.style = d.styles['Heading 2']
        elif re.match(r'^\d\.\d\s', t):
            clear_direct(p); p.style = d.styles['Heading 3']
        elif t in ('ANALOOG', 'DAISY', 'DIGITAAL'):
            clear_direct(p); p.style = d.styles['Heading 4']
# 2. foutief gebruik van lege alinea's wegwerken (niet op de titelpagina en niet in tabellen)
paras = d.paragraphs
for i, p in enumerate(paras):
    if i > 40 and p._p.getparent() is d.element.body and is_empty(p):
        if p._p.find('.//' + qn('w:br')) is not None:
            # een lege alinea met enkel een pagina-einde: vervang door 'pagina-einde voor' op volgende alinea
            nxt = p._p.getnext()
            if nxt is not None and nxt.tag == qn('w:p'):
                Paragraph(nxt, p._parent).paragraph_format.page_break_before = True
        delete_paragraph(p)
# lege-regel functie van de lege alinea's overnemen door alinea-afstand
for sname, (b, a) in {'Heading 1': (0, 18), 'Heading 2': (18, 6), 'Heading 3': (12, 6), 'Heading 4': (12, 3)}.items():
    para(d.styles[sname], before=b, after=a)
for i, p in enumerate(d.paragraphs):
    if i > 40 and p.style.name in ('Normal', 'Body Text', 'Body Text 2', 'Body Text 3') and p._p.getparent() is d.element.body:
        p.paragraph_format.space_after = Pt(6)
for sname in ('Heading 1', 'Heading 2', 'Heading 3', 'Heading 4'):
    ppr = d.styles[sname].element.get_or_add_pPr()
    for npr in ppr.findall(qn('w:numPr')):
        ppr.remove(npr)
for p in d.paragraphs:
    if p.style.name == 'Heading 1':
        for r in p.runs:
            for br in r._r.findall(qn('w:br')):
                r._r.remove(br)
        p.paragraph_format.page_break_before = True
# Heading 7 op titelpagina blijft
ensure_toc_styles(d, 3, font_name='Arial', size=10); ensure_toc_heading(d, font_name='Arial')
first = [p for p in d.paragraphs if p.text.strip().startswith('I.')][0]
# inhoudsopgave op een nieuwe pagina na de titelpagina
build_toc(d, first._p, lambda d: heading_entries(d, 3), break_after=False)
tp = [p for p in d.paragraphs if p.text == 'Inhoudsopgave'][0]
tp.paragraph_format.page_break_before = True
save(d, D + '02 PHKJaarverslag 22.docx', update_fields=True)

# Oefening 03: Blessures 22 -------------------------------------------------
# Probleem: de koppen zijn opgemaakt met eigen stijlen (TitNiv1, TitNiv2) zonder overzichtsniveau,
# daardoor vindt de inhoudsopgave (\o "1-3") niets. Oplossing: overzichtsniveau 1 en 2 toekennen
# en de stijlen expliciet in de inhoudsopgave opnemen (\t "TitNiv1;1;TitNiv2;2").
d = open_doc('Blessures 22.docx')
for stid, lvl in (('TitNiv1', 0), ('TitNiv2', 1)):
    st = [s for s in d.styles if s.style_id == stid][0]
    ppr = st.element.get_or_add_pPr()
    for o in ppr.findall(qn('w:outlineLvl')):
        ppr.remove(o)
    ppr.append(parse_xml('<w:outlineLvl xmlns:w="%s" w:val="%d"/>' % (WNS, lvl)))
prep(d)
anchor = d.paragraphs[1]._p


def bl_entries(d):
    res = []
    for p in d.paragraphs:
        if p.style.style_id == 'TitNiv1':
            res.append((1, p.text.strip()))
        elif p.style.style_id == 'TitNiv2':
            res.append((2, p.text.strip()))
    return res
build_toc(d, anchor, bl_entries, instr='TOC \\o "1-3" \\h \\z \\t "TitNiv1;1;TitNiv2;2"', title=None)
save(d, D + '03 Blessures 22A.docx', update_fields=True)

# Oefening 04: Reizen met de trein --------------------------------------------
d = open_doc('Reizen met de trein 19.docx')
for p in d.paragraphs:
    if p.style.name.startswith('Heading') and not p.text.strip():
        p.style = d.styles['Normal']
for p in d.paragraphs[6:21]:
    if p.style.name == 'Heading 3':
        p.style = d.styles['Heading 2']
number_headings(d, 4, ['Heading 1', 'Heading 2', 'Heading 3', 'Heading 4'])
prep(d)
first = [p for p in d.paragraphs if p.text.strip() == 'Enkele nuttige tips vooraf'][0]
build_toc(d, first._p, lambda d: toc_entries_with_numbers(d, 2), instr='TOC \\o "1-2" \\h \\z \\u')
save(d, D + '04 Reizen met de trein 22.docx', update_fields=True)
print('ok')
