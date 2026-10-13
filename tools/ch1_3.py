import sys; sys.path.insert(0, '/tmp/claude-0/-home-user-test1/eae850ad-3f54-5dc1-a311-e14af1301275/scratchpad/tools')
from h import *
import pyphen
D = '1 Basiskennis/1.3 Secties/'
A4W, A4H = Cm(21), Cm(29.7)


def landscape(sec):
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = A4H, A4W


def portrait(sec):
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = A4W, A4H


def margins(sec, top, bottom, left, right):
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Cm(top), Cm(bottom), Cm(left), Cm(right)

# Oefening 01 ---------------------------------------------------------------
d = open_doc('melk.docx')
# sectie-einde 'volgende pagina' onderaan het document -> je komt in sectie 2
sec = d.add_section(WD_SECTION.NEW_PAGE)
landscape(sec); margins(sec, 1, 1, 1, 1)
# (de tekst in sectie 1 blijft staand A4 met de oorspronkelijke marges)
p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_picture_run(p, src('koe1.jpg'), height_cm=18.5)
save(d, D + '01 Melk met koe.docx')

# Oefening 02 ---------------------------------------------------------------
d = open_doc('Het klimaat in België.docx')
body = d.element.body
title = d.paragraphs[0]
# titelpagina = sectie 1
clear_direct(title)
title.style = d.styles['Normal']
for r in title.runs:
    font(r, name='Cambria', size=36, bold=True)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.space_before = Pt(0); title.paragraph_format.space_after = Pt(0)
sp1 = add_section_break_after(title)
# blauwelucht = sectie 2 (liggend)
bl = open_doc('blauwelucht.docx')
anchor = title._p
new_ps = []
for i, bp in enumerate(bl.paragraphs):
    np_ = copy.deepcopy(bp._p)
    anchor.addnext(np_); anchor = np_
    P = Paragraph(np_, title._parent)
    clear_direct(P)
    P.style = d.styles['Normal']
    for r in P.runs:
        if i == 0:
            font(r, name='Cambria', size=48, bold=True)
        else:
            font(r, name='Calibri', size=24)
    new_ps.append(P)
new_ps[0].paragraph_format.space_after = Pt(24)
sp2 = add_section_break_after(new_ps[-1])
secs = d.sections
s1, s2, s3 = secs[0], secs[1], secs[2]
portrait(s1); valign(sp1, 'center')
page_border(sp1, 'dotted', 6, 'FFC000', (24, 24, 24, 24))
landscape(s2)
page_border(sp2, 'single', 6, '0070C0', (24, 24, 24, 24))
portrait(s3); margins(s3, 2, 2, 3, 3)
for s in (s1, s2):
    pass
save(d, D + '02 Het klimaat in België 17-05.docx')

# Oefening 03 ---------------------------------------------------------------
d = open_doc(os.path.join(OUT, D + '02 Het klimaat in België 17-05.docx'))
# sectie-einden verwijderen: de laatste sectie (rest van de tekst) blijft over
for p in d.paragraphs:
    ppr = p._p.pPr
    if ppr is not None and ppr.find(qn('w:sectPr')) is not None:
        ppr.remove(ppr.find(qn('w:sectPr')))
ps = d.paragraphs
for p in ps:
    if p.text.strip() in ('Het klimaat in België', 'Waarom is de lucht blauw?'):
        clear_direct(p)
        p.style = get_style(d, 'Heading 1' if p.text.strip().startswith('Het') else 'Heading 2')
    elif p.style.name == 'Normal':
        # de opmaak Calibri 24 van de blauwelucht-tekst hoort niet meer bij het document
        strip_run_font(p)
# kop 'Ons klimaat' onder de tekst over de blauwe lucht
first_klimaat = [p for p in d.paragraphs if p.text.startswith('Ons land ligt')][0]
first_klimaat.insert_paragraph_before('Ons klimaat', get_style(d, 'Heading 2'))
# woorden handmatig splitsen: zachte (optionele) afbreekstreepjes in lange woorden
dic = pyphen.Pyphen(lang='nl_NL')
for p in d.paragraphs:
    if p.style.name.startswith('Heading'):
        continue
    for r in p.runs:
        t = r.text
        if not t:
            continue
        parts = re.split(r'(\w{9,})', t)
        rel = r._r
        # rebuild run content with w:softHyphen elements
        for c in list(rel):
            if c.tag in (qn('w:t'),):
                rel.remove(c)
        for part in parts:
            if re.fullmatch(r'\w{9,}', part):
                syl = dic.inserted(part).split('-')
                for k, s_ in enumerate(syl):
                    if k:
                        rel.append(el('w:softHyphen'))
                    tt = el('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); tt.text = s_; rel.append(tt)
            elif part:
                tt = el('w:t'); tt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); tt.text = part; rel.append(tt)
for p in d.paragraphs:
    if p.style.name == 'Normal':
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
# liggende pagina met klimaat.jpg en klimaat2.jpg naast elkaar
sec = d.add_section(WD_SECTION.NEW_PAGE)
landscape(sec); margins(sec, 2, 2, 2, 2)
p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_picture_run(p, src('klimaat.jpg'), height_cm=15)
p.add_run('    ')
add_picture_run(p, src('klimaat2.jpg'), height_cm=15)
save(d, D + '03 Het klimaat in België 17-05.docx')
print('ok')
