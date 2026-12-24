# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Build the synthetic ISO 32000 lexical and revision fixtures used in test1."""
from base64 import a85encode
from fixture_objects import directories
import re
from subprocess import run
from zlib import compress

samples, ROOT = directories()
HEADER = b'%PDF-1.7\n%\xe2\xe3\xcf\xd3\n'
IDENTITY = b'/ID [<0123456789ABCDEF1032547698BADCFE><ABCDEF0123456789547698BADCFE1032>]'


def stream(data, entries=b'', length=None):
    value = str(len(data)).encode() if length is None else length
    return b'<< /Length ' + value + b' ' + entries + b' >>\nstream\n' + data + b'\nendstream'


def object_bytes(number, generation, body):
    return f'{number} {generation} obj\n'.encode() + body + b'\nendobj\n'


def append_objects(data, objects):
    rows = {}
    for number, generation, body in objects:
        rows[number] = (len(data), generation, b'n')
        data.extend(object_bytes(number, generation, body))
    return rows


def xref_rows(data, rows):
    data.extend(b'xref\n')
    keys = sorted(rows)
    groups = []
    for key in keys:
        if not groups or key != groups[-1][-1] + 1:
            groups.append([])
        groups[-1].append(key)
    for group in groups:
        data.extend(f'{group[0]} {len(group)}\n'.encode())
        for key in group:
            offset, generation, status = rows[key]
            data.extend(f'{offset:010d} {generation:05d} '.encode() + status + b' \n')


def classic(data, rows, trailer):
    offset = len(data)
    xref_rows(data, rows)
    data.extend(b'trailer\n<< ' + trailer + b' >>\n')
    data.extend(f'startxref\n{offset}\n%%EOF\n'.encode())
    return offset


def tiff_difference(data):
    return bytes((item - data[index - 1]) % 256 if index else item for index, item in enumerate(data))


def lzw_short(data):
    table = {bytes([value]): value for value in range(256)}
    output = [256]
    current = b''
    for item in data:
        extended = current + bytes([item])
        if extended in table:
            current = extended
            continue
        output.append(table[current])
        table[extended] = len(table) + 2
        current = bytes([item])
    if current:
        output.append(table[current])
    output.append(257)
    assert len(table) < 510, 'This fixture intentionally fits a nine-bit LZW word.'
    bits = ''.join(f'{word:09b}' for word in output)
    bits += '0' * (-len(bits) % 8)
    return int(bits, 2).to_bytes(len(bits) // 8, 'big')


def write_lexical(page_cycle=False):
    data = bytearray(HEADER)
    contents = b'0.08 0.38 0.42 rg 35 38 168 52 re f\n0 g BT /F1 20 Tf 34 224 Td (Harbor syntax reference) Tj ET'
    private_raw = b'harbor\x00stream\xff\r\nraw'
    private_dict = (
        b'<< % dictionary note begins here\r\n'
        b'/Numbers [ +00017 -.625 40.0 -3 ]\n'
        b'/Harbor#20Call#23 (one (nested) \\050octal\\051)\n'
        b'/OddHex <61\t62 6> /Newlines (first\r\nsecond\rthird)\n'
        b'/DocEncoding (Deck\200\240)\n'
        b'/Unicode16 <FEFF6E2F53E30020D83DDEA2>\n'
        b'/Unicode8 <EFBBBF' + '潮位 ¥'.encode('utf-8').hex().encode() + b'>\n'
        b'/Array [ true\x00false\x0cnull /Pilot 7 3 R ]\n'
        b'/Ordered << /First 9 /Second (mapped) >> /Opaque 9 0 R >>'
    )
    catalog = (
        b'<< /Type /Catalog /Pages 2 0 R /Version /2.0 /HarborProbe 8 0 R /Extensions << /Type /Extensions '
        b'/ISO_ [ << /Type /DeveloperExtensions /BaseVersion /2.0 /ExtensionLevel 32004 '
        b'/URL (https://www.iso.org/standard/45877.html) /ExtensionRevision (:2024) >> '
        b'<< /Type /DeveloperExtensions /BaseVersion /2.0 /ExtensionLevel 24064 '
        b'/URL (https://www.iso.org/standard/77686.html) /ExtensionRevision (:2023) >> ] '
        b'/HRBR << /Type /DeveloperExtensions /BaseVersion /1.7 /ExtensionLevel 9 /URL (https://example.invalid/harbor) >> >> >>'
    )
    rows = append_objects(data, [
        (1, 0, catalog),
        (2, 0, b'<< /Type /Pages /Kids [3 0 R 2 0 R] /Count 2 >>' if page_cycle
            else b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>'),
        (3, 0, b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 280] /Resources 7 3 R /Contents 4 0 R >>'),
        (4, 0, stream(contents, length=b'5 0 R')),
        (5, 0, str(len(contents)).encode()),
        (6, 0, b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'),
        (7, 3, b'<< /Font << /F1 6 0 R >> >>'),
        (8, 0, private_dict),
        (9, 0, stream(private_raw, b'/Filter /HarborPrivate')),
        (10, 0, b'<< /Title (Harbor\200 syntax source) /Author <FEFF6E2F53E3> >>'),
    ])
    rows[0] = (0, 65535, b'f')
    classic(data, rows, b'/Size 11 /Root 1 0 R /Info 10 0 R ' + IDENTITY)
    name = 'comparison-38-page-tree-cycle.pdf' if page_cycle else 'pdf-36-lexical-objects-and-extensions.pdf'
    (ROOT / name).write_bytes(data)


def write_hybrid():
    data = bytearray(HEADER)
    text_first = b'0 g BT /F1 20 Tf 34 222 Td (Historical revision) Tj ET'
    text_new = b'0 g BT /F1 20 Tf 34 222 Td (Harbor hybrid final) Tj ET'
    plain = b'0.10 0.34 0.65 rg 36 145 108 37 re f'
    lzw = b'0.75 0.25 0.12 rg 153 145 108 37 re f'
    rl = b'0.31 0.58 0.15 rg 270 145 108 37 re f'
    more = b'0.45 0.19 0.58 rg 36 93 108 37 re f'
    filter_streams = [
        (6, 0, stream(plain.hex().encode() + b'>', b'/Filter /ASCIIHexDecode')),
        (7, 0, stream(a85encode(lzw_short(tiff_difference(lzw))) + b'~>',
            b'/Filter [/ASCII85Decode /LZWDecode] /DecodeParms [null << /Predictor 2 /Columns ' + str(len(lzw)).encode() + b' /EarlyChange 0 >>]')),
        (8, 0, stream(bytes([len(rl) - 1]) + rl + b'\x80', b'/Filter /RunLengthDecode')),
        (9, 0, stream(compress(b'\x01' + tiff_difference(more)),
            b'/Filter /FlateDecode /DecodeParms << /Predictor 15 /Columns ' + str(len(more)).encode() + b' >>')),
    ]
    rows = append_objects(data, [
        (1, 0, b'<< /Type /Catalog /Pages 2 0 R /HarborObjStreamWitness 12 0 R /RetiredWitness 22 0 R /RevisionWitness 23 1 R >>'),
        (2, 0, b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>'),
        (3, 0, b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 280] /Resources << /Font << /F1 21 0 R >> >> /Contents [5 0 R 6 0 R 7 0 R 8 0 R 9 0 R] >>'),
        (4, 0, b'<< /Title (Harbor xref inspection) >>'),
        (5, 0, stream(text_first)),
        *filter_streams,
        (12, 0, b'(Uncompressed first witness)'),
        (21, 0, b'<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>'),
        (22, 0, b'(Historical object now retired)'),
        (23, 0, b'(Historical generation)'),
    ])
    rows[0] = (0, 65535, b'f')
    first = classic(data, rows, b'/Size 24 /Root 1 0 R /Info 4 0 R ' + IDENTITY)
    first_object = b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'
    header = b'21 0 12 ' + str(len(first_object) + 1).encode() + b' '
    compressed_objects = compress(header + first_object + b'\n(Compressed second)\n')
    newest = append_objects(data, [
        (5, 0, stream(text_new)),
        (23, 1, b'(Current generation)'),
        (25, 0, stream(compressed_objects,
         b'/Type /ObjStm /Filter /FlateDecode /N 2 /First ' + str(len(header)).encode())),
    ])
    hybrid_offset = len(data)
    xref_entry = lambda kind, number, flag: bytes([kind]) + number.to_bytes(5, 'big') + flag.to_bytes(2, 'big')
    xref = xref_entry(2, 25, 1) + xref_entry(2, 25, 0) + xref_entry(1, hybrid_offset, 0)
    newest.update(append_objects(data, [(26, 0, stream(xref,
        b'/Type /XRef /Size 27 /Root 1 0 R /W [1 5 2] /Index [12 1 21 1 26 1]'))]))
    newest[0] = (22, 65535, b'f')
    newest[22] = (0, 1, b'f')
    classic(data, newest, b'/Size 27 /Root 1 0 R /Info 4 0 R ' + IDENTITY
        + f' /Prev {first} /XRefStm {hybrid_offset}'.encode())
    (ROOT / 'pdf-37-hybrid-reference-and-filter-pipeline.pdf').write_bytes(data)


def write_drift():
    source = (ROOT / 'pdf-36-lexical-objects-and-extensions.pdf').read_bytes()
    amended, count = re.subn(rb'(startxref\n)(\d+)(\n%%EOF\n)\Z',
        lambda match: match[1] + str(int(match[2]) + 1).encode() + match[3], source)
    assert count == 1
    (ROOT / 'comparison-38-startxref-drift.pdf').write_bytes(amended)


def write_brotli():
    def compressed(content):
        return run(['brotli', '--quality=5', '--stdout'], input=content, check=True, capture_output=True, timeout=30).stdout

    data = bytearray(HEADER.replace(b'1.7', b'2.0'))
    content = b'0.11 0.43 0.51 rg 35 38 168 52 re f 0 g BT /F1 20 Tf 34 224 Td (Brotli canal registry) Tj ET'
    extension = lambda version, number, rev=None: b'<< /Type /DeveloperExtensions /BaseVersion /' + version.encode() + (
        b' /ExtensionLevel ' + str(number).encode() + (b' /ExtensionRevision (' + rev.encode() + b')' if rev else b'') + b' >>')
    iso = [(32001, ':2022'), (32002, ':2022'), (32003, ':2023'), (32004, ':2024'), (24064, '1:2023'), (32007, '1:2024')]
    catalog = (b'<< /Type /Catalog /Pages 2 0 R /Extensions << /Type /Extensions /ISO_ ['
        + b' '.join(extension('2.0', num, rev) for num, rev in iso) + b'] /ESIC ['
        + b' '.join(extension('1.7', num) for num in [1, 2]) + b'] /ESIX ' + extension('1.7', 1) + b' /ADBE ['
        + b' '.join(extension('1.7', num) for num in [1, 3, 5, 8]) + b'] /PDFa << /Type /DeveloperExtensions /BaseVersion /2.0 '
        + b'/ExtensionLevel 1 /ExtensionRevision (2026) /URL (https://pdfa.org/resource/extension-brotli) >> >> >>')
    rows = append_objects(data, [
        (1, 0, catalog),
        (2, 0, b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>'),
        (3, 0, b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 280] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>'),
        (4, 0, b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'),
        (5, 0, stream(compressed(tiff_difference(content)), b'/Filter /BrotliDecode /DecodeParms << /Predictor 2 /Columns ' + str(len(content)).encode() + b' >>')),
        (6, 0, b'<< /Title (Brotli canal registry) >>'),
    ])
    xref_offset = len(data)
    rows[7] = (xref_offset,0,b'n')
    xref = bytes([0]) + bytes(4) + (65535).to_bytes(2,'big')
    for index in range(1,len(rows)+1):
        xref += bytes([1]) + rows[index][0].to_bytes(4,'big') + bytes(2)
    data.extend(object_bytes(7,0,stream(compressed(xref),b'/Type /XRef /W [1 4 2] /Size 8 /Root 1 0 R /Info 6 0 R /Filter /BrotliDecode ' + IDENTITY)))
    data.extend(f'startxref\n{xref_offset}\n%%EOF\n'.encode())
    (ROOT / 'comparison-38-brotli-extension-registry.pdf').write_bytes(data)


def write_standard_encodings():
    data = bytearray(HEADER)
    font = lambda base, encoding=b'': b'<< /Type /Font /Subtype /Type1 /BaseFont /' + base + b' ' + encoding + b' >>'
    content = b'0.08 0.38 0.42 rg 35 28 168 36 re f 0 g BT /H 20 Tf 34 241 Td (Canal font registry) Tj ET\n'
    for y, key, label, codes in [
        (204, b'S', b'Standard', b'2760'), (176, b'M', b'MacRoman', b'41808E'),
        (148, b'W', b'WinAnsi', b'808E96'), (120, b'E', b'MacExpert', b'474849'),
        (92, b'Y', b'Symbol', b'414257'), (64, b'Z', b'Dingbats', b'2122'),
    ]:
        content += b'BT /H 16 Tf 34 ' + str(y).encode() + b' Td (' + label + b') Tj ET BT /' + key + b' 19 Tf 168 ' + str(y).encode() + b' Td <' + codes + b'> Tj ET\n'
    rows = append_objects(data, [
        (1,0,b'<< /Type /Catalog /Pages 2 0 R >>'),
        (2,0,b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>'),
        (3,0,b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 280] /Resources << /Font << /H 5 0 R /S 5 0 R /M 6 0 R /W 7 0 R /E 8 0 R /Y 9 0 R /Z 10 0 R >> >> /Contents 4 0 R >>'),
        (4,0,stream(content)),
        (5,0,font(b'Helvetica')),
        (6,0,font(b'Helvetica',b'/Encoding << /BaseEncoding /MacRomanEncoding /Differences [65 /eacute] >>')),
        (7,0,font(b'Helvetica',b'/Encoding /WinAnsiEncoding')),
        (8,0,font(b'Helvetica',b'/Encoding /MacExpertEncoding')),
        (9,0,font(b'Symbol')),
        (10,0,font(b'ZapfDingbats')),
        (11,0,b'<< /Title (Annex D text reference) >>'),
    ])
    rows[0] = (0,65535,b'f')
    classic(data,rows,b'/Size 12 /Root 1 0 R /Info 11 0 R')
    (ROOT / 'comparison-38-predefined-font-encodings.pdf').write_bytes(data)


write_lexical()
write_lexical(page_cycle=True)
write_hybrid()
write_drift()
write_brotli()
write_standard_encodings()
