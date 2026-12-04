"""Author PDF 1.4 samples using pypdf 6.21.4 (BSD-3-Clause) for native reorder tests."""
from argparse import ArgumentParser
from hashlib import md5, sha256
from pathlib import Path

from pypdf import PdfWriter, _encryption as security
from pypdf._crypt_providers import _fallback
from pypdf.generic import (
    ArrayObject, ByteStringObject, DecodedStreamObject, DictionaryObject, NameObject,
    NumberObject, TextStringObject,
)

READ_PASSWORD = 'fixture-reorder-reader'
OWNER_PASSWORD = 'fixture-reorder-owner'
PERMISSIONS = 0xfffff0c0 | (1 << 9) | (1 << 2) | (1 << 8)
NAME = NameObject
STANDARD_OWNER_KEY = security.AlgV4.compute_O_value_key

# The pure Python provider supports all PDF key lengths, including object-derived lengths
# omitted by OpenSSL. Scope this switch to the standalone fixture generator.
security.CryptRC4 = _fallback.CryptRC4
security.rc4_encrypt = _fallback.rc4_encrypt
security.rc4_decrypt = _fallback.rc4_decrypt


def compatibility_owner_key(password, revision, bits):
    """Generate fixtures matching qpdf's current older-owner-key derivation."""
    digest = md5(security._padding(password)).digest()
    if revision >= 3:
        for _ in range(50):
            digest = md5(digest[:bits // 8]).digest()
    return digest[:bits // 8]


def dictionary(**entries):
    return DictionaryObject({NAME('/' + key): value for key, value in entries.items()})


def synthesize(directory, family, bits, negative=None):
    variant = '-' + negative if negative else ''
    filename = f'{family}-rc4-{bits}{variant}.pdf'
    writer = PdfWriter()
    writer.pdf_header = '%PDF-1.4'
    font = writer._add_object(dictionary(Type=NAME('/Font'), Subtype=NAME('/Type1'), BaseFont=NAME('/Courier')))
    for text, color in [('Owner authorization exhibit', b'0.2 0.35 0.53'), ('Second page exhibit', b'0.65 0.28 0.22')]:
        page = writer.add_blank_page(320, 150)
        page[NAME('/Resources')] = dictionary(Font=dictionary(F1=font))
        content = DecodedStreamObject()
        content.set_data(b'1 g 0 0 320 150 re f 0 g BT /F1 13 Tf 24 108 Td (' + text.encode('ascii')
                         + b') Tj ET ' + color + b' rg 25 32 210 44 re f\n')
        page[NAME('/Contents')] = writer._add_object(content)
    writer.add_metadata({'/Title': 'Original protected order'})
    if negative == 'labels':
        label = dictionary(P=TextStringObject('Confidential page label'))
        writer._root_object[NAME('/PageLabels')] = dictionary(Nums=ArrayObject([NumberObject(0), label]))
    if negative == 'signature-dictionary':
        # Exercise recognition of a signature dictionary. This is an unsigned test sentinel.
        # Signed PDF integrity is also covered by the main signed and certified regressions.
        signature = writer._add_object(dictionary(
            Type=NAME('/Sig'), Filter=NAME('/Adobe.PPKLite'), SubFilter=NAME('/adbe.pkcs7.detached'),
            ByteRange=ArrayObject([NumberObject(0), NumberObject(0), NumberObject(0), NumberObject(0)]),
            Contents=ByteStringObject(bytes(128)),
        ))
        writer._root_object[NAME('/Perms')] = dictionary(DocMDP=signature)
    first = ByteStringObject(sha256(filename.encode('ascii')).digest()[:16])
    writer._ID = ArrayObject([first, ByteStringObject(sha256(bytes(first)).digest()[:16])])
    derivation = STANDARD_OWNER_KEY if family == 'standard' else compatibility_owner_key
    security.AlgV4.compute_O_value_key = staticmethod(derivation)
    writer._encryption = security.Encryption.make((2, 3, bits), PERMISSIONS, first)
    writer._encrypt_entry = writer._encryption.write_entry(READ_PASSWORD, OWNER_PASSWORD, strict=True)
    writer._add_object(writer._encrypt_entry)
    writer.write(directory / filename)


parser = ArgumentParser()
parser.add_argument('directory', type=Path)
arguments = parser.parse_args()
arguments.directory.mkdir(parents=True, exist_ok=True)
for family in ('standard', 'compatibility'):
    for bits in (56, 96, 128):
        synthesize(arguments.directory, family, bits)
for negative in ('labels', 'signature-dictionary'):
    synthesize(arguments.directory, 'standard', 96, negative)
