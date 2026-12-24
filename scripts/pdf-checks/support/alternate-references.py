# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Resolve expected image choices in disposable references for independent raster checks."""
import sys

import pikepdf


def stencil(pdf, page, saved, printing):
    assert len(pdf.Root.Pages.Kids) == 2 and page.objgen == (3, 0)
    images = page.Resources.XObject
    base = images.Stencil
    assert base.objgen == (5, 0) and base.ImageMask and "/ColorSpace" not in base
    options = base.Alternates
    assert options.is_indirect
    for option in options:
        image = option.Image
        assert image.ImageMask and int(image.BitsPerComponent) == 1
        assert "/ColorSpace" not in image and "/Alternates" not in image
    assert [option.OC.objgen for option in (options[0], options[1])] == [(10, 0), (11, 0)]
    assert options[2].DefaultForPrinting
    assert base.read_bytes() == b"\x0f" * 8
    assert options[0].Image.read_bytes() == b"\x00" * 4 + b"\xff" * 4
    assert list(options[1].Image.Decode) == [1, 0]
    assert options[2].Image.read_bytes() == b"\x0f" * 4 + b"\xf0" * 4
    images.Stencil = options[2 if printing else int(saved)].Image
    del base.Alternates


def images(pdf, page, saved, printing):
    objects = page.Resources.XObject
    options = objects.A.Alternates
    assert [options[i].OC.objgen for i in (1, 2)] == [(13, 0), (14, 0)]
    assert options[3].DefaultForPrinting
    assert objects.B.OC.objgen == (15, 0) and objects.C.OC.objgen == (14, 0)
    assert ((13, 0) in [ref.objgen for ref in pdf.Root.OCProperties.D.OFF]) == saved
    selected = options[2 if saved else 1].Image
    if pdf.pdf_version == "2.0":
        assert options[1].Image.OC.objgen == (15, 0)
        first, second = selected, None
    else:
        assert pdf.pdf_version == "1.7"
        first, second = objects.A, selected
    if printing:
        first = options[3].Image
    for key, image in zip(("/A", "/B", "/C", "/D"), (first, second, objects.C, objects.D)):
        if image is None:
            del objects[key]
            command = b"q 52 0 0 58 74 12 cm /B Do Q\n"
            data = page.Contents.read_bytes()
            assert data.count(command) == 1
            page.Contents.write(data.replace(command, b""))
        else:
            for entry in ("/Alternates", "/OC"):
                if entry in image:
                    del image[entry]
            objects[key] = image


source, output, kind, page_number, stage, mode = sys.argv[1:]
with pikepdf.open(source, attempt_recovery=False) as document:
    expand = {"images": images, "stencil": stencil}[kind]
    expand(document, document.pages[int(page_number) - 1], stage == "saved", mode == "print")
    del document.Root.OCProperties
    document.save(output, min_version=document.pdf_version)
