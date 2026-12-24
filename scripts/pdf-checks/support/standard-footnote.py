#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Author a WTPDF 1.0 reuse fixture with a tagged footnote and reciprocal references."""

from io import BytesIO
from pathlib import Path
import sys

from pypdf import PdfReader, PdfWriter
from pypdf.generic import (
    ArrayObject, BooleanObject, DecodedStreamObject, DictionaryObject,
    NameObject, NumberObject, TextStringObject,
)
import reportlab
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas


TITLE = "Harbour gate bulletin"
BODY = "The pedestrian gate opens at 07:00."
FOOTNOTE = "On Sundays, the gate opens at 08:00."
SIZE = (480, 230)
PDF2_NAMESPACE = "http://iso.org/pdf2/ssn"
FILENAME = "pdf20-wtpdf-reuse-harbour-gate-footnote.pdf"
CLAIM = "http://pdfa.org/declarations/wtpdf#reuse1.0"


def dictionary(**entries):
    return DictionaryObject({NameObject(f"/{key}"): value for key, value in entries.items()})


def embedded_font_pdf():
    font_path = Path(reportlab.__file__).parent / "fonts" / "Vera.ttf"
    pdfmetrics.registerFont(TTFont("Vera", str(font_path)))
    memory = BytesIO()
    cover = Canvas(memory, pagesize=SIZE, invariant=True)
    cover.setFont("Vera", 12)
    cover.drawString(38, 142, f"{TITLE} {BODY} 1 {FOOTNOTE}")
    cover.save()
    return PdfReader(memory)


def xmp():
    return f'''<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"
                   xmlns:pdfd="http://pdfa.org/declarations/">
   <dc:title><rdf:Alt><rdf:li xml:lang="x-default">{TITLE}</rdf:li></rdf:Alt></dc:title>
   <pdfd:declarations><rdf:Bag><rdf:li rdf:parseType="Resource">
    <pdfd:conformsTo>{CLAIM}</pdfd:conformsTo>
   </rdf:li></rdf:Bag></pdfd:declarations>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>'''.encode()


def generate(out):
    writer = PdfWriter()
    writer.pdf_header = "%PDF-2.0"
    # pypdf allocates indirect objects here so all cyclic tree references retain identity.
    def add(**entries):
        return writer._add_object(dictionary(**entries))

    def stream(data, **entries):
        obj = DecodedStreamObject()
        obj.set_data(data)
        obj.update(dictionary(**entries))
        return writer._add_object(obj)

    donor = embedded_font_pdf()
    embedded = next(font.get_object() for font in donor.pages[0]["/Resources"]["/Font"].values()
                    if font.get_object()["/Subtype"] == "/TrueType")
    font = embedded.indirect_reference.clone(writer)
    page = writer.add_blank_page(*SIZE)
    page_ref = page.indirect_reference
    namespace = add(Type=NameObject("/Namespace"), NS=TextStringObject(PDF2_NAMESPACE))
    structure = add(Type=NameObject("/StructTreeRoot"), Namespaces=ArrayObject([namespace]))

    def element(role, parent, **entries):
        return add(Type=NameObject("/StructElem"), S=NameObject(f"/{role}"), NS=namespace,
                   P=parent, **entries)

    document = element("Document", structure, Pg=page_ref)
    title = element("Title", document, K=NumberObject(0))
    paragraph = element("P", document)
    citation = element("Span", paragraph, K=NumberObject(2))
    note = element("FENote", document, Ref=ArrayObject([citation]),
                   A=dictionary(O=NameObject("/FENote"), NoteType=NameObject("/Footnote")))
    label = element("Lbl", note, K=NumberObject(3))
    note_body = element("P", note, K=NumberObject(4))
    document.get_object().update(dictionary(K=ArrayObject([title, paragraph, note])))
    paragraph.get_object().update(dictionary(K=ArrayObject([NumberObject(1), citation])))
    citation.get_object().update(dictionary(Ref=ArrayObject([note])))
    note.get_object().update(dictionary(K=ArrayObject([label, note_body])))
    structure.get_object().update(dictionary(K=document, ParentTree=add(
        Nums=ArrayObject([NumberObject(0), ArrayObject([title, paragraph, citation, label, note_body])])),
        ParentTreeNextKey=NumberObject(1)))

    def text(role, mcid, content, size, x, y):
        return (f"/{role} <</MCID {mcid}>> BDC BT /F1 {size} Tf {x} {y} Td "
                f"({content}) Tj ET EMC\n")

    content = (
        "0.08 0.15 0.23 rg\n"
        + text("Title", 0, TITLE, 25, 38, 172)
        + text("P", 1, BODY, 15, 38, 121)
        + text("Span", 2, "1", 9, 317, 128)
        + "/Artifact <</Type /Layout>> BDC 0.48 0.57 0.65 RG 0.5 w 38 69 m 410 69 l S EMC\n"
        + text("Lbl", 3, "1", 10, 38, 44)
        + text("P", 4, FOOTNOTE, 12, 56, 44)
    )
    page.update(dictionary(Contents=stream(content.encode("ascii")), StructParents=NumberObject(0),
                           Resources=dictionary(Font=dictionary(F1=font))))
    writer.root_object.update(dictionary(
        Lang=TextStringObject("en-GB"), StructTreeRoot=structure,
        MarkInfo=dictionary(Marked=BooleanObject(True)),
        ViewerPreferences=dictionary(DisplayDocTitle=BooleanObject(True)),
        Metadata=stream(xmp(), Type=NameObject("/Metadata"), Subtype=NameObject("/XML"))))
    writer.add_metadata({"/Title": TITLE})
    writer.generate_file_identifiers()
    writer.write(out / FILENAME)


if __name__ == "__main__":
    folder = Path(sys.argv[1])
    folder.mkdir(parents=True, exist_ok=True)
    generate(folder)
