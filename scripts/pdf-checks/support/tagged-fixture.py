#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Build a tagged destination, fallback and printer mark atlas."""
from fixture_objects import Pdf, directories, link

samples, out = directories()
pdf=Pdf()
catalog,pages,front,second,target,root,document,heading,outline,outline_entry=(pdf.reserve() for _ in range(10))
font=pdf.put('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')

def body(title, color, tag=False):
    text=f'BT /F1 23 Tf 48 286 Td ({title}) Tj ET'
    if tag:
        text='/H1 <</MCID 0>> BDC '+text+' EMC'
    return pdf.stream('',f'0.96 0.97 0.98 rg 0 0 480 380 re f {color} rg 55 68 367 160 re f 0.10 0.20 0.24 rg {text}\n'.encode())

front_stream=body('Harbor tagged link and crop marks','0.28 0.64 0.72')
second_stream=body('Explicit physical fallback','0.63 0.29 0.43')
target_stream=body('Tagged harbor destination','0.25 0.55 0.37',True)
mark_form=pdf.stream('/Type /XObject /Subtype /Form /BBox [0 0 15 15] /Resources << >> /MarkStyle (Crop marks) /Colorants << /Black [/Separation /Black /DeviceGray << /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [0] /N 1 >>] >>',
    b'/Artifact BMC 0 g 0 8 11 1.5 re f 6 4 1.5 11 re f EMC\n')
print_mark=pdf.put(f'<< /Type /Annot /Subtype /PrinterMark /P {link(front)} /F 4 /Rect [28 338 43 353] /MN /CropMarks /AP << /N {link(mark_form)} >> >>')
direct=pdf.put(f'<< /Type /Annot /Subtype /Link /P {link(front)} /Rect [56 130 150 183] /Dest [{link(heading)} /Fit] /Border [0 0 0] >>')
paired=pdf.put(f'<< /Type /Annot /Subtype /Link /P {link(front)} /Rect [195 130 288 183] /Border [0 0 0] /A << /S /GoTo /D [{link(second)} /Fit] /SD [{link(heading)} /XYZ null 303 1] >> >>')
remote=pdf.put(f'<< /Type /Annot /Subtype /Link /P {link(front)} /Rect [299 130 394 183] /Border [0 0 0] /A << /S /GoToR /F (remote-test.pdf) /D [2 /Fit] /SD [(remote-harbor) /FitH 294] >> >>')
resources=f'/Resources << /Font << /F1 {link(font)} >> >>'
common=f'/Type /Page /Parent {link(pages)} /MediaBox [0 0 480 380] /CropBox [8 8 472 372] {resources}'
pdf.put(f'<< {common} /TrimBox [35 40 445 340] /BleedBox [24 27 453 350] /ArtBox [52 54 431 318] /Contents {link(front_stream)} /Annots [{link(print_mark)} {link(direct)} {link(paired)} {link(remote)}] >>',front)
pdf.put(f'<< {common} /Contents {link(second_stream)} >>',second)
pdf.put(f'<< {common} /Contents {link(target_stream)} /StructParents 0 >>',target)
pdf.put(f'<< /Type /Pages /Count 3 /Kids [{link(front)} {link(second)} {link(target)}] >>',pages)
pdf.put(f'<< /Type /StructElem /S /Document /P {link(root)} /K {link(heading)} >>',document)
pdf.put(f'<< /Type /StructElem /S /H1 /P {link(document)} /K << /Type /MCR /Pg {link(target)} /MCID 0 >> /ID (harbor-target) >>',heading)
pdf.put(f'<< /Type /StructTreeRoot /K {link(document)} /ParentTree << /Nums [0 [{link(heading)}]] >> /IDTree << /Names [(harbor-target) {link(heading)}] >> >>',root)
pdf.put(f'<< /Type /Outlines /First {link(outline_entry)} /Last {link(outline_entry)} /Count 1 >>',outline)
pdf.put(f'<< /Title (Tagged harbor bookmark) /Parent {link(outline)} /SE {link(heading)} /Dest [{link(heading)} /Fit] >>',outline_entry)
pdf.put(f'<< /Type /Catalog /Pages {link(pages)} /Outlines {link(outline)} /StructTreeRoot {link(root)} /MarkInfo << /Marked true >> /Lang (en) /Names << /Dests << /Names [(Harbor direct) [{link(heading)} /Fit] (Harbor dual) << /D [{link(second)} /Fit] /SD [(harbor-target) /FitH 303] >>] >> >> >>',catalog)
pdf.write(out/'pdf-76-print-marks-and-tagged-destinations.pdf',catalog)
