import sys; sys.path.insert(0, '/tmp/claude-0/-home-user-test1/eae850ad-3f54-5dc1-a311-e14af1301275/scratchpad/tools')
from h import *
D = '1 Basiskennis/1.4 Kop- en voetteksten/'
ACC = '4472C4'

# Oefening 01: Melk ------------------------------------------------------------
d = open_doc('melk.docx')
d.core_properties.title = 'Kwaliteit van de melk'
sec = d.sections[0]
p = hf_reset(sec.header); p.style = get_style(d, 'Header')
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
content_control(p, 'Titel', 'Titel', 'Kwaliteit van de melk', 'ns1:coreProperties[1]/ns0:title[1]'.replace('ns1:coreProperties', '/ns1:coreProperties'),
                CORE_STORE, CORE_PREFIX, rpr_xml(color=ACC, size=12))
# voettekst 'Spriet': paginanummer in een gekleurd balkje rechts
p = hf_reset(sec.footer); p.style = get_style(d, 'Footer'); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
pPr = p._p.get_or_add_pPr()
pPr.append(parse_xml('<w:pBdr xmlns:w="%s"><w:top w:val="single" w:sz="12" w:space="4" w:color="%s"/></w:pBdr>' % (WNS, ACC)))
add_page_field(p, rpr=rpr_xml(color=ACC, bold=True))
save(d, D + '01 Melk 19.docx')

# Oefening 02: Tennis ----------------------------------------------------------
d = open_doc('tennis.docx')
d.core_properties.content_status = 'Concept'
d.core_properties.title = 'Tennis'
sec = d.sections[0]
p = hf_reset(sec.header); p.style = get_style(d, 'Header'); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
content_control(p, 'Titel', 'Titel', 'Tennis', '/ns1:coreProperties[1]/ns0:title[1]', CORE_STORE, CORE_PREFIX,
                rpr_xml(color='7F7F7F', bold=True, size=14))
p2 = sec.header.add_paragraph(); p2.style = get_style(d, 'Header')
content_control(p2, 'Status', 'Status', 'Concept', '/ns1:coreProperties[1]/ns1:contentStatus[1]', CORE_STORE, CORE_PREFIX,
                rpr_xml(color='7F7F7F', italic=True))
p2._p.get_or_add_pPr().append(parse_xml('<w:pBdr xmlns:w="%s"><w:bottom w:val="single" w:sz="8" w:space="4" w:color="94B6D2"/></w:pBdr>' % WNS))
save(d, D + '02 Tennis 19.docx')

# Oefening 03: België 19 --------------------------------------------------------
d = open_doc('België 19.docx')
h2 = [p for p in d.paragraphs if p.text.strip() == 'België vanaf 1830'][0]
prev = Paragraph(h2._p.getprevious(), h2._parent)
sp = add_section_break_after(prev)
s1, s2 = d.sections[0], d.sections[1]
set_sect_type(d.element.body.find(qn('w:sectPr')), 'oddPage')   # sectie 2 start op een oneven pagina
for s, title in ((s1, 'België vóór 1830'), (s2, 'België vanaf 1830')):
    s.header_distance = Cm(1)
    p = hf_reset(s.header); p.style = get_style(d, 'Header'); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_text(p, title, italic=True, color='1F3864')
save(d, D + '03 België 19.docx')

# Oefening 04: Blessures ----------------------------------------------------------
d = open_doc('blessures.docx')
d.settings.odd_and_even_pages_header_footer = True
sec = d.sections[0]
# voettekst Beweging (oneven) en (even): tekstvak/paginanummer verwijderd, 'Blessures' ingetypt
p = hf_reset(sec.footer); p.style = get_style(d, 'Footer'); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p._p.get_or_add_pPr().append(parse_xml('<w:pBdr xmlns:w="%s"><w:top w:val="single" w:sz="4" w:space="4" w:color="%s"/></w:pBdr>' % (WNS, ACC)))
add_text(p, 'Blessures', color=ACC)
p = hf_reset(sec.even_page_footer); p.style = get_style(d, 'Footer'); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
p._p.get_or_add_pPr().append(parse_xml('<w:pBdr xmlns:w="%s"><w:top w:val="single" w:sz="4" w:space="4" w:color="%s"/></w:pBdr>' % (WNS, ACC)))
add_text(p, 'Blessures', color=ACC)
# paginanummer 'Cirkel' bovenaan op even en oneven pagina's
for hdr in (sec.header, sec.even_page_header):
    p = hf_reset(hdr); p.style = get_style(d, 'Header')
    circle_page_number(p, ACC, 30, 20, 'center')
save(d, D + '04 Blessures 19.docx')

# Oefening 05: Europa -----------------------------------------------------------
d = open_doc('Europa een speler van wereldformaat.docx')
d.settings.odd_and_even_pages_header_footer = True
ps = d.paragraphs
for title in ('Handel helpt', 'Onze partners elders in de wereld'):
    hp = [p for p in d.paragraphs if p.text.strip() == title and p.style.name == 'Heading 1'][0]
    prev = Paragraph(hp._p.getprevious(), hp._parent)
    add_section_break_after(prev)
style_tabs(get_style(d, 'Header'), [('right', 13)])
titles = ['Een speler van wereldformaat', 'Handel helpt', 'Onze partners elders in de wereld']
for i, s in enumerate(d.sections):
    sp = s._sectPr
    s.top_margin = s.bottom_margin = Cm(2); s.left_margin = Cm(5); s.right_margin = Cm(3)
    s.header_distance = Cm(1)
    set_sect_type(sp, 'oddPage')
    sect_pgnum(sp, start=1)
    s.different_first_page_header_footer = True
    rp = rpr_xml(size=10)
    # oneven pagina: tekst links, paginanummer tegen de buitenmarge (rechts)
    p = hf_reset(s.header); p.style = get_style(d, 'Header')
    add_text(p, titles[i], size=10); p.add_run('\t'); add_page_field(p, rpr=rp)
    # even pagina: paginanummer tegen de buitenmarge (links), tekst rechts
    p = hf_reset(s.even_page_header); p.style = get_style(d, 'Header')
    add_page_field(p, rpr=rp); p.add_run('\t'); add_text(p, titles[i], size=10)
    # eerste pagina: geen koptekst, enkel de vlag
    p = hf_reset(s.first_page_header); p.style = get_style(d, 'Header')
    for hdr in (s.header, s.even_page_header, s.first_page_header):
        fp = hdr.paragraphs[0]
        r = add_picture_run(fp, src('europa_logo.jpg'), width_cm=2.5)
        inline_to_anchor(r, 2, 4, 'page', 'page', wrap='none')
    for ftr in (s.footer, s.even_page_footer, s.first_page_footer):
        hf_reset(ftr)
save(d, D + '05 Europa 19.docx')

# Oefening 06: Reizen met de trein --------------------------------------------------
d = open_doc('Reizen met de trein 19.docx')
d.settings.odd_and_even_pages_header_footer = True    # extra opdracht
fstyle = get_style(d, 'Footer'); font(fstyle, name='Calibri', size=10, italic=True)
texts = [None, 'Passes, kaarten en biljetten', 'Passes, kaarten en biljetten', 'Passes, kaarten en biljetten',
         'Onze informatiebronnen', 'Terugbetaling vervoerbewijs']
for i, s in enumerate(d.sections):
    for ftr, align in ((s.footer, 'right'), (s.even_page_footer, 'left')):
        p = hf_reset(ftr); p.style = fstyle
        if texts[i] is None:
            continue
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if align == 'right' else WD_ALIGN_PARAGRAPH.LEFT
        p._p.get_or_add_pPr().append(parse_xml('<w:pBdr xmlns:w="%s"><w:top w:val="single" w:sz="4" w:space="4" w:color="%s"/></w:pBdr>' % (WNS, ACC)))
        p.add_run(texts[i])
        p2 = ftr.add_paragraph(); p2.style = fstyle; p2.alignment = p.alignment
        p2.add_run('Pagina '); add_field(p2, 'PAGE', '1'); p2.add_run(' van '); add_field(p2, 'NUMPAGES', '1')
    if i == 0:
        s.different_first_page_header_footer = False
save(d, D + '06 Reizen met de trein 19.docx')
print('ok')
