import sys, docx
d = docx.Document(sys.argv[1])
n = int(sys.argv[2]) if len(sys.argv) > 2 else 400
print('sections', len(d.sections), [ (s.start_type, s.orientation) for s in d.sections])
print('tables', len(d.tables), 'inline shapes', len(d.inline_shapes))
body = d.element.body
i = 0
for el in body.iterchildren():
    tag = el.tag.split('}')[1]
    if tag == 'p':
        p = docx.text.paragraph.Paragraph(el, d)
        extra = ''
        if el.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sectPr'): extra += ' [SECT]'
        if el.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing') or el.findall('.//{urn:schemas-microsoft-com:vml}shape'): extra += ' [IMG]'
        if el.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br'): extra += ' [BR]'
        if el.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldChar') or el.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldSimple'): extra += ' [FLD]'
        if el.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}footnoteReference'): extra += ' [FN]'
        print(f'{i:3} P [{p.style.name}]{extra} {p.text[:110]!r}')
    else:
        print(f'{i:3} {tag}')
    i += 1
    if i > n: break
