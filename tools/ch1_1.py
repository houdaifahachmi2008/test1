import sys; sys.path.insert(0, '/tmp/claude-0/-home-user-test1/eae850ad-3f54-5dc1-a311-e14af1301275/scratchpad/tools')
from h import *
import docx
D = '1 Basiskennis/1.1 Opmaak met stijlen/'
DARKBLUE = '002060'

# Oefening 01 -------------------------------------------------------------
d = open_doc('Ambulante handel.docx')
for p in d.paragraphs:
    t = p.text
    for marker, st in (('[hoofdtitel]', 'Heading 1'), ('[subtitel]', 'Heading 2')):
        if marker in t:
            set_text(p, t.replace(marker, '').strip())
            clear_direct(p)
            p.style = get_style(d, st)
save(d, D + '01 ambulante handel opgemaakt.docx')

# Oefening 02 -------------------------------------------------------------
d = docx.Document()
font(d.styles['Normal'], name='Calibri', size=11)
for s in ('Heading 1', 'Heading 2'):
    font(d.styles[s], name='Calibri Light')
d.add_paragraph('Gratis aardgasaansluiting tot 31 december!', 'Heading 1')
d.add_paragraph('U hebt drie goede redenen om nu meteen de stap naar aardgas te zetten.')
d.add_paragraph('Aardgas verwarmt zuinig, comfortabel en milieuvriendelijk', 'Heading 2')
d.add_paragraph('De uitstoot van schadelijke stoffen, waaronder CO2, blijft beperkt, het onderhoud is minimaal en de '
                'dagelijkse levering gebeurt op een eenvoudige manier: gewoon langs een leiding, net als water.')
d.add_paragraph('Tot 31 december betaalt u 0 euro voor uw aansluiting!', 'Heading 2')
d.add_paragraph('Aansluiten is helemaal gratis. Elke bestaande woning die op een normale afstand van het bestaande '
                'aardgasnet ligt en nu met een andere brandstof wordt verwarmd, komt in aanmerking. Waar wacht u nog op?')
d.add_paragraph('Een waardebon van 250 euro', 'Heading 2')
d.add_paragraph('Voor het verwijderen of neutraliseren van uw buiten gebruik gestelde stookolietank, kunt u een '
                'waardebon van 250 euro krijgen. Van harte aangeboden door de aardgassector.')
d.core_properties.title = 'Aardgas'
save(d, D + '02 Aardgas.docx')

# Oefening 03 -------------------------------------------------------------
d = open_doc('whisky2.docx')
k1 = get_style(d, 'Heading 1'); font(k1, name='Arial', size=16, color=DARKBLUE); para(k1, before=0, after=24, align='center')
k2 = get_style(d, 'Heading 2'); font(k2, name='Arial', size=12, italic=False, color=DARKBLUE); para(k2, before=18, after=12)
for p in d.paragraphs:
    if p.style.name in ('Heading 1', 'Heading 2'):
        clear_direct(p)
save(d, D + '03 whisky2 opgemaakt.docx')

# Oefening 04 -------------------------------------------------------------
d = open_doc('mest.docx')
s = d.styles['Kopje']; para(s, align='left', before=6, after=0); s.paragraph_format.left_indent = Cm(0); s.paragraph_format.first_line_indent = Cm(0)
font(s, name='Arial')
for p in d.paragraphs:
    if p.style.name == 'Kopje':
        clear_direct(p)
save(d, D + '04 mest opmaak.docx')

# Oefening 05 -------------------------------------------------------------
d = open_doc('schoonmaakmagazine.docx')
k2 = get_style(d, 'Heading 2'); font(k2, name='Arial', size=12, bold=True, italic=False, smallcaps=True); para(k2, before=12, after=3)
k3 = get_style(d, 'Heading 3'); font(k3, name='Times New Roman', size=12, italic=True, bold=False)
para(d.styles['Normal'], line=1.1)
for p in d.paragraphs:
    if p.style.name in ('Heading 2', 'Heading 3'):
        clear_direct(p)
    elif p.style.name == 'Normal' and p.paragraph_format.line_spacing is not None:
        p.paragraph_format.line_spacing = None
save(d, D + '05 schoonmaakmagazine opgemaakt.docx')

# Oefening 06 -------------------------------------------------------------
d = open_doc('laser.docx')
k2 = get_style(d, 'Heading 2'); font(k2, size=13, italic=False)
t = get_style(d, 'Title'); para(t, before=0, after=12, align='left')
font(d.styles['Normal'], name='Arial', size=11); para(d.styles['Normal'], after=3)
for p in d.paragraphs:
    if p.text.strip() == 'Blindmakende laserwapens':
        p.style = t; clear_direct(p)
    elif p.style.name == 'Heading 2':
        clear_direct(p)
    elif p.style.name == 'Normal':
        strip_run_font(p); p.paragraph_format.space_after = None
save(d, D + '06 laser opgemaakt.docx')

# Oefening 07 -------------------------------------------------------------
d = open_doc('internic.docx')
k1 = get_style(d, 'Heading 1'); k1.paragraph_format.left_indent = Cm(-2)
k2 = get_style(d, 'Heading 2'); k2.paragraph_format.left_indent = Cm(-2); font(k2, name='Arial', size=11, bold=True, italic=False)
font(d.styles['Normal'], name='Times New Roman', size=10)
for p in d.paragraphs:
    if p.style.name in ('Heading 1', 'Heading 2'):
        clear_direct(p)
    elif p.style.name == 'Normal':
        strip_run_font(p)
save(d, D + '07 Internic 8.docx')

# Oefening 08 -------------------------------------------------------------
d = open_doc('Aardappel.docx')
font(d.styles['Normal'], name='Arial', size=10)
ht = new_style(d, 'Hoofdtitel', next_style='Normal'); font(ht, name='Garamond', size=48, color='2E8B57'); para(ht, before=0, after=12)
ht.element.get_or_add_pPr().append(parse_xml('<w:outlineLvl xmlns:w="%s" w:val="0"/>' % WNS))
ot = new_style(d, 'Ondertitel', next_style='Normal'); font(ot, name='Garamond', size=16, color='92D050', bold=True); para(ot, before=12, after=6, keep_next=True)
ot.element.get_or_add_pPr().append(parse_xml('<w:outlineLvl xmlns:w="%s" w:val="1"/>' % WNS))
intro = new_style(d, 'Intro', next_style='Normal'); font(intro, name='Arial', size=14, italic=True); para(intro, after=12)
subs = {'Bemesting', 'Ploegen', 'Poten', 'Groei en bloei', 'Rooien', 'Bewaren', 'De handelaar / bereider-verpakker',
        'Sorteren', 'Schoonmaken', 'Verpakken'}
for i, p in enumerate(d.paragraphs):
    t = p.text.strip()
    clear_direct(p)
    if i == 0:
        p.style = ht
    elif i == 1:
        p.style = intro
    elif t in subs:
        p.style = ot
save(d, D + '08 aardappel 8.docx')

# Oefening 09 -------------------------------------------------------------
d = open_doc('Overstromingen.docx')
k1 = get_style(d, 'Heading 1'); font(k1, name='Arial', size=14, bold=True, color='000000'); para(k1, before=0, after=36)
k2 = get_style(d, 'Heading 2'); font(k2, name='Arial', size=12, bold=True, color='000000', italic=False); para(k2, before=18, after=10)
k3 = get_style(d, 'Heading 3'); font(k3, name='Arial', size=10, bold=True, color='000000', italic=False); para(k3, before=12, after=10)
n = d.styles['Normal']; font(n, name='Arial', size=10); para(n, after=10, line=1.1)
vk = new_style(d, 'Verklaring', next_style='Normal'); para(vk, left=3, line=1.0)
in_list = False
paras = d.paragraphs
for i, p in enumerate(paras):
    t = p.text.strip()
    if i == 0:
        clear_direct(p)
        for r in p.runs:
            clear_direct(p)
        p.style = k1
        continue
    if p.style.name.startswith('Heading'):
        clear_direct(p)
    if t == 'Woordenlijst':
        in_list = True; j = 0; continue
    if in_list:
        clear_direct(p)
        p.style = k3 if j % 2 == 0 else vk
        j += 1
    elif p.style.name in ('Normal', 'List Paragraph'):
        strip_run_font(p)
        if p.style.name == 'Normal':
            strip_para_spacing(p)
save(d, D + '09 overstromingen 8.docx')
print('ok')
