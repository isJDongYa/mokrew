# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
from io import BytesIO
from fixture_objects import directories
from reportlab.pdfgen import canvas
from pypdf import PdfReader, PdfWriter
from pypdf.generic import (ArrayObject, BooleanObject, DecodedStreamObject, DictionaryObject, NameObject, TextStringObject)

samples, out = directories()
fields_name='pdf-73-saved-calculated-fields.pdf'
static_name='comparison-73-xfa-static-fallback.pdf'
dynamic_name='comparison-73-xfa-dynamic-shell.pdf'

n=NameObject
s=TextStringObject

def artwork(title, explanation, fields=False):
    buffer=BytesIO()
    page=canvas.Canvas(buffer,pagesize=(460,340),invariant=True,pdfVersion=(1,7))
    page.setFillColorRGB(.94,.96,.97)
    page.rect(0,0,460,340,fill=1,stroke=0)
    page.setFillColorRGB(.08,.27,.40)
    page.rect(27,240,408,36,fill=1,stroke=0)
    page.setFont('Helvetica',20)
    page.drawString(27,308,title)
    page.setFillColorRGB(1,1,1)
    page.setFont('Helvetica',12)
    page.drawString(40,255,explanation)
    if fields:
        for key,value,y in [('quantity','3',185),('rate','7.25',130),('cachedTotal','18.30',75)]:
            page.setFillColorRGB(.09,.25,.33)
            page.drawString(27,y+10,key)
            page.acroForm.textfield(name=key,value=value,x=145,y=y,width=205,height=28,fieldFlags='readOnly' if key=='cachedTotal' else '',fontName='Helvetica',fontSize=12)
    page.showPage()
    page.save()
    return PdfWriter(clone_from=PdfReader(BytesIO(buffer.getvalue())))

writer=artwork('Harbor estimate','Saved calculation reference',True)
form=writer.root_object['/AcroForm']
calculated=form['/Fields'][2]
action=DictionaryObject({n('/S'):n('/JavaScript'),n('/JS'):s("event.value = Number(this.getField('quantity').value) * Number(this.getField('rate').value);")})
calculated.get_object()[n('/AA')]=DictionaryObject({n('/C'):action})
calculated.get_object()[n('/DV')]=s('15.00')
form[n('/CO')]=ArrayObject([calculated])
writer.write(out/fields_name)

header=b'<?xml version="1.0" encoding="UTF-8"?><xdp:xdp xmlns:xdp="http://ns.adobe.com/xdp/">'
template=b'<template xmlns="http://www.xfa.org/schema/xfa-template/3.3/"><subform name="Harbor"><field name="cargo"/></subform></template>'
datasets=b'<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><Harbor><cargo>North Pier</cargo></Harbor></xfa:data></xfa:datasets>'
trailer=b'</xdp:xdp>'

def stream(writer,data,compress=True):
    value=DecodedStreamObject()
    value.set_data(data)
    return writer._add_object(value.flate_encode() if compress else value)

static=artwork('Harbor static inspection form','Native static XFA fallback page')
static.root_object[n('/NeedsRendering')]=BooleanObject(False)
packets=[]
for name,data in [('preamble',header),('template',template),('datasets',datasets),('postamble',trailer)]:
    packets.extend((s(name),stream(static,data)))
static.root_object[n('/AcroForm')]=static._add_object(DictionaryObject({n('/Fields'):ArrayObject(),n('/XFA'):ArrayObject(packets)}))
static.write(out/static_name)

dynamic=artwork('Harbor dynamic form shell','This page is a static compatibility notice')
dynamic.root_object[n('/NeedsRendering')]=BooleanObject(True)
dynamic.root_object[n('/AcroForm')]=dynamic._add_object(DictionaryObject({n('/Fields'):ArrayObject(),n('/XFA'):stream(dynamic,header+template+datasets+trailer)}))
dynamic.write(out/dynamic_name)

fdf=b'''%FDF-1.2
%\xe2\xe3\xcf\xd3
7 0 obj
<< /FDF << /F (ignored-external-form.pdf) /Fields [8 0 R << /T (rate) /V (8.10) >>] >> >>
endobj
8 0 obj
<< /T (quantity) /V <FEFF0037> >>
endobj
trailer
<< /Root 7 0 R >>
%%EOF
'''
(out/'form-73-harbor-exchange.fdf').write_bytes(fdf)
(out/'form-73-harbor-exchange.xfdf').write_bytes(b'''<?xml version="1.0" encoding="UTF-8"?>
<xfdf xmlns="http://ns.adobe.com/xfdf/"><fields><field name="quantity"><value>11</value></field><field name="rate"><value>9.25</value></field></fields></xfdf>
''')
