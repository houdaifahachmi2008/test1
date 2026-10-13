import sys; sys.path.insert(0, '/tmp/claude-0/-home-user-test1/eae850ad-3f54-5dc1-a311-e14af1301275/scratchpad/tools')
from h import *
D = '1 Basiskennis/1.5 Paginanummering/'

# Oefening 01: Vleermuizen ------------------------------------------------------
d = open_doc('vleermuizen.docx')
s = d.sections[0]
sect_pgnum(s._sectPr, fmt='decimal', start=21)
p = hf_reset(s.header)
pw = s.page_width.cm; rm = s.right_margin.cm
left_cm = pw - rm + 0.5
xml = ('<w:r xmlns:w="%s" xmlns:v="%s" xmlns:o="urn:schemas-microsoft-com:office:office">'
       '<w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
       '<v:shape id="PaginanummerRechts" type="#_x0000_t202" style="position:absolute;margin-left:%.2fcm;margin-top:0;width:1.6cm;height:1.2cm;z-index:251659264;'
       'mso-position-horizontal-relative:page;mso-position-vertical:center;mso-position-vertical-relative:page" stroked="f" filled="f">'
       '<v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="1" w:color="auto"/></w:pBdr><w:jc w:val="center"/></w:pPr>'
       '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
       '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:instrText xml:space="preserve"> PAGE \\* MERGEFORMAT </w:instrText></w:r>'
       '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r>'
       '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>21</w:t></w:r>'
       '<w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
       '</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>') % (WNS, VNS, left_cm)
p._p.append(parse_xml(xml))
save(d, D + '01 Vleermuizen 19.docx')

# Oefening 02: Europa in 12 lessen ---------------------------------------------------
d = open_doc('Europa in 12 lessen.docx')
body = d.element.body
kids = list(body)


def drop_pagebreak(e):
    for br in e.findall('.//' + qn('w:br')):
        if br.get(qn('w:type')) == 'page':
            br.getparent().remove(br)

# einde sectie 1 na de 3de pagina (inhoudstafel), einde sectie 2 vlak voor 'De Europese Grondwet'
p42 = Paragraph(kids[42], d._body)
p43 = kids[43]; drop_pagebreak(p43)
sp1 = add_section_break_after(p42)
e710 = kids[710]; drop_pagebreak(e710)
sp2 = add_section_break_after(Paragraph(e710, d._body))
last = body.find(qn('w:sectPr'))
for sp in (sp1, sp2, last):
    set_sect_type(sp, 'nextPage')
sect_pgnum(sp1, fmt='lowerRoman', start=1)
sect_pgnum(sp2, fmt='decimal', start=1)
sect_pgnum(last, fmt='upperLetter', start=1)
style_tabs(get_style(d, 'Header'), [('right', d.sections[0].page_width.cm - d.sections[0].left_margin.cm - d.sections[0].right_margin.cm)])
for s in d.sections:
    p = hf_reset(s.header); p.style = get_style(d, 'Header'); p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_page_field(p, rpr=rpr_xml(bold=True))
    hf_reset(s.footer)   # oude paginanummering onderaan verwijderen
save(d, D + '02 Europa in 12 lessen 19.docx')
print('ok')
