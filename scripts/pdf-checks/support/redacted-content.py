# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Inspect files reopened by the native PDF session with independent PDF engines."""
from io import BytesIO
from pathlib import Path
import re
import sys

from pdfminer.high_level import extract_text
from pdfminer.layout import LAParams
import pikepdf
import pymupdf

fixtures, output = (Path(arg) for arg in sys.argv[1:3])
review = fixtures / 'pdf-26-native-removal-and-revisions.pdf'
ocr = fixtures / 'pdf-27-rotated-text-and-native-ocr-redaction.pdf'
paths = fixtures / 'pdf-28-native-path-difference.pdf'
photo = fixtures / 'pdf-29-shared-image-and-soft-mask.pdf'
packed = fixtures / 'comparison-29-shared-form-jpeg-and-packed-samples.pdf'


def extracted(path):
    with pymupdf.open(path) as document:
        yield ' '.join(page.get_text() for page in document)
    yield extract_text(path, laparams=LAParams(detect_vertical=True))


def paints(path, page, name):
    with pymupdf.open(path) as document:
        pixmap = document[page].get_pixmap(matrix=pymupdf.Matrix(1.25, 1.25), alpha=False)
        pixmap.save(output / (name + '.png'))
        return pixmap.samples


for source, destination, forbidden, keep in [
    (review, 'selected-text.pdf', ('SECRET MID-26', 'ARRAY SENSITIVE-26', 'TAGGED ALIAS SENSITIVE-26',
     'STRUCTURE ONLY SENSITIVE-26'), ('LEFT SURVIVES', 'RIGHT SURVIVES', 'PUBLIC A', 'PUBLIC B')),
    (ocr, 'selected-ocr.pdf', ('ROTATE SECRET-27', 'SECOND TOKEN-27', 'HIDDEN OCR TOKEN-27', 'EDITABLE OCR TOKEN-27'),
     ('LEFT QUOTE', 'RIGHT QUOTE', 'LEFT SPACED', 'RIGHT SPACED', 'PUBLIC OCR LINE RETAINED-27')),
]:
    target = output / destination
    before, after = list(extracted(source)), list(extracted(target))
    for token in forbidden:
        assert not any(token in text for text in after), (destination, token)
    assert any(any(token in text for token in forbidden) for text in before), source
    assert all(all(token in text for token in keep) for text in after), destination
    for page in range(2 if source == ocr else 1):
        assert paints(source, page, f'{source.stem}-page-{page+1}') != paints(target, page, f'{target.stem}-page-{page+1}')
print('PDF-V021 PDF-E226 PDF-E229 PDF-E230 independent PDFMiner and MuPDF extraction, rendering, and structure reopen')


def only_image(document, page):
    return next(iter(document.pages[page].Resources.XObject.values()))


def equal_outside_zero_inside(before, after, channels, rect):
    left, top, right, bottom = rect
    assert before.objgen != (0, 0) and after.objgen != (0, 0)
    width, height = int(before.Width), int(before.Height)
    assert (int(after.Width), int(after.Height)) == (width, height)
    original = before.read_bytes()
    expected = bytearray(original)
    assert len(expected) == width * height * channels
    assert any(original[(top * width + left) * channels:(top * width + right) * channels])
    for row in range(top, bottom):
        start = (row * width + left) * channels
        end = (row * width + right) * channels
        expected[start:end] = bytes(end-start)
    assert after.read_bytes() == expected


reopened_images = output / 'selected-shared-images.pdf'
with pikepdf.Pdf.open(photo) as before, pikepdf.Pdf.open(reopened_images) as after:
    for page1, page2 in [(0, 1), (2, 3)]:
        assert only_image(after, page1).objgen == only_image(after, page2).objgen
    before_main, after_main = only_image(before, 0), only_image(after, 0)
    equal_outside_zero_inside(before_main, after_main, 3, (15, 22, 190, 154))
    equal_outside_zero_inside(before_main.SMask, after_main.SMask, 1, (15, 22, 190, 154))
    equal_outside_zero_inside(only_image(before, 2), only_image(after, 2), 3, (31, 18, 145, 141))
    assert only_image(before, 4).read_bytes() == only_image(after, 4).read_bytes()
for page in [0, 2]:
    assert paints(photo, page, f'photo-before-{page+1}') != paints(reopened_images, page, f'photo-after-{page+1}')
with pikepdf.Pdf.open(output / 'selected-packed.pdf',attempt_recovery=False) as after:
    photo_stream = only_image(after, 0).Resources.XObject.InnerPhoto
    assert photo_stream.Filter == pikepdf.Name.FlateDecode
    assert photo_stream.read_bytes()[(35*320+30)*3:(35*320+31)*3] == bytes(3)
    assert [int(only_image(after, page).BitsPerComponent) for page in [2, 3, 4]] == [4, 1, 16]
assert paints(packed, 0, 'packed-before') != paints(output / 'selected-packed.pdf', 0, 'packed-after')
print('PDF-V022 PDF-E228 independent qpdf stream decoding verifies original RGB and alpha bytes are erased, clipped aliases stay shared and unrelated samples stay unchanged')

for destination, page in [('selected-paths.pdf', 0), ('curved-paths.pdf', 2)]:
    assert paints(paths, page, destination[:-4] + '-before') != paints(output / destination, page, destination[:-4] + '-after')
    with pikepdf.Pdf.open(output / destination) as after:
        assert not after.check_pdf_syntax()
print('PDF-E227 MuPDF renders the surviving analytic paths after the native rewrite and qpdf reopens the result')


def revisions(path):
    data = path.read_bytes()
    footers = re.finditer(rb'(?:\r\n|\n|\r)startxref\s+(\d+)\s+%%EOF(?:\r\n|\n|\r|$)', data)
    for index, match in enumerate(footers):
        prefix = data[:match.end()]
        with pikepdf.Pdf.open(BytesIO(prefix), attempt_recovery=False) as revision:
            assert revision.get_xref_table()
            warnings = revision.check_pdf_syntax()
            if path == review and index == 1:
                # The historical corpus input lacks a self-entry in its latest xref stream.
                warnings = [message for message in warnings if 'xref entry for the xref stream itself is missing' not in message]
            assert not warnings, warnings
            yield str(revision.docinfo.get('/PrivateMemo', ''))


original_revisions = list(revisions(review))
assert len(original_revisions) == 2
assert original_revisions == ['REVISION ONE ONLY DRAFT-260', 'CURRENT PRIVATE METADATA-260']
for path in [output / 'selected-text.pdf', output / 'selective-clean-copy.pdf']:
    assert len(list(revisions(path))) == 1
    with pikepdf.Pdf.open(path, attempt_recovery=False) as after:
        assert '/Prev' not in after.trailer
    assert b'REVISION ONE ONLY DRAFT' not in path.read_bytes()
print('PDF-V023 independent qpdf reopens both source revisions and confirms no historical revision or old bytes survive either output')

cleanup = output / 'selective-clean-copy.pdf'
with pymupdf.open(review) as before, pymupdf.open(cleanup) as after:
    assert sorted(before.embfile_names()) == ['inspection-private.txt', 'release-checklist.txt']
    assert after.embfile_names() == ['release-checklist.txt']
    assert before.embfile_get('release-checklist.txt') == after.embfile_get('release-checklist.txt')
    assert b'ATTACHMENT ONLY RECORD' in before.embfile_get('inspection-private.txt')
with pikepdf.Pdf.open(review) as before, pikepdf.Pdf.open(cleanup) as after:
    assert before.pages[1].get('/AF')
    assert '/AF' not in after.pages[1]
    assert list(after.attachments) == ['release-checklist.txt']
    embedded = [obj for obj in after.objects if isinstance(obj, pikepdf.Stream)
                and obj.get('/Type') == pikepdf.Name.EmbeddedFile]
    assert len(embedded) == 1
    assert b'PUBLIC ATTACHMENT REVIEW' in embedded[0].read_bytes()
    assert b'ATTACHMENT ONLY RECORD' not in cleanup.read_bytes()
print('PDF-V024 independently browsed attachments show only the retained payload, with the selected embedded stream and associations removed')
