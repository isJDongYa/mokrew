# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent tests for registered synthetic PDF samples. Output belongs in the check directory."""
import argparse
import json
from pathlib import Path
from struct import pack
from unittest.mock import patch

from pyhanko.pdf_utils import generic, reader, writer
from pyhanko.pdf_utils.crypt.api import AuthStatus, SecurityHandlerVersion
from pyhanko.pdf_utils.crypt.permissions import PubKeyPermissions
from pyhanko.pdf_utils.crypt import pubkey
from pyhanko.pdf_utils.crypt.pubkey import (
    PubKeySecurityHandler,
    RecipientEncryptionPolicy,
    SimpleEnvelopeKeyDecrypter,
)


def dictionary(entries):
    return generic.DictionaryObject({generic.pdf_name(key): value for key, value in entries.items()})


def named(name):
    return generic.pdf_name('/' + name)


def credential(certificates, person):
    identity = SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates / f'{person}.p12', b'synthetic-only-85')
    if identity is None:
        raise ValueError(f'Could not load synthetic credential {person}')
    return identity


def page_content(page_number):
    heading = f'Harbor manifest {page_number} of 2'
    return (
        'q 1 1 1 rg 0 0 400 280 re f 0.12 0.23 0.4 rg 18 182 364 70 re f '
        '1 1 1 rg BT /F1 19 Tf 34 211 Td (' + heading + ') Tj ET '
        '.12 .23 .4 rg BT /F1 13 Tf 33 141 Td (Independent certificate sample) Tj ET '
        '.25 .52 .37 rg 34 108 265 4 re f Q'
    ).encode('ascii')


def create_fixture(certificates, path, legacy, little_endian=False):
    doc = writer.PdfFileWriter(stream_xrefs=False)
    doc.output_version = (1, 7) if legacy else (2, 0)
    doc.document_meta.title = 'Harbor public metadata'
    owner = credential(certificates, 'alina')
    restricted = credential(certificates, 'bruno')
    policy = RecipientEncryptionPolicy(prefer_oaep=True)
    handler = PubKeySecurityHandler.build_from_certs(
        [owner.cert],
        version=SecurityHandlerVersion.RC4_OR_AES128 if legacy else SecurityHandlerVersion.AES256,
        encrypt_metadata=False,
        compat_entries=legacy,
        pdf_mac=False,
        policy=policy,
    )
    guest_permissions = PubKeyPermissions.TOLERATE_MISSING_PDF_MAC
    if little_endian:
        def legacy_envelope(seed, perms, include_permissions=True):
            # The 2008 profile encoded the four-byte permissions least-significant byte first.
            return seed + pack('<I', perms.as_uint32()) if include_permissions else seed

        with patch.object(pubkey, 'construct_envelope_content', legacy_envelope):
            handler.add_recipients([restricted.cert], policy=policy, perms=guest_permissions)
    else:
        handler.add_recipients([restricted.cert], policy=policy, perms=guest_permissions)
    doc._assign_security_handler(handler)
    encryption = doc._encrypt.get_object()
    default_filter = named('DefaultCryptFilter')
    encryption['/EFF'] = default_filter
    encryption['/CF'][default_filter]['/Type'] = named('CryptFilter')
    if legacy:
        # The ISO 32000-1 compatibility field is limited to the low twelve bits.
        # CMS still contains both authoritative recipient-specific permission sets.
        encryption['/P'] = generic.NumberObject(0)

    font = dictionary({'/Type': named('Font'), '/Subtype': named('Type1'), '/BaseFont': named('Courier')})
    if not legacy:
        descriptor = dictionary({
            '/Type': named('FontDescriptor'), '/FontName': named('Courier'), '/Flags': generic.NumberObject(33),
            '/FontBBox': generic.ArrayObject(generic.NumberObject(value) for value in (-23, -250, 715, 805)),
            '/ItalicAngle': generic.NumberObject(0), '/Ascent': generic.NumberObject(629),
            '/Descent': generic.NumberObject(-157), '/CapHeight': generic.NumberObject(562),
            '/StemV': generic.NumberObject(51),
        })
        font.update(dictionary({
            '/Encoding': named('WinAnsiEncoding'), '/FirstChar': generic.NumberObject(32),
            '/LastChar': generic.NumberObject(126), '/Widths': generic.ArrayObject(generic.NumberObject(600) for _ in range(95)),
            '/FontDescriptor': doc.add_object(descriptor),
        }))
    resources = dictionary({'/Font': dictionary({'/F1': doc.add_object(font)})})
    for page in (1, 2):
        stream = generic.StreamObject(stream_data=page_content(page))
        contents = doc.add_object(stream)
        if page == 1:
            public_rail = generic.StreamObject(stream_data=(
                b'q .12 .23 .4 rg BT /F1 10 Tf 33 83 Td (Public layout rail) Tj ET Q'
            ))
            public_rail.add_crypt_filter(named('Identity'), handler=handler)
            contents = [contents, doc.add_object(public_rail)]
        doc.insert_page(writer.PageObject(contents, (0, 0, 400, 280), resources))

    attachment_name = generic.TextStringObject('delivery-manifest.txt')
    embedded = generic.StreamObject(
        dictionary({'/Type': named('EmbeddedFile')}), stream_data=b'Attachment proof: Harbor delivery manifest.\n'
    )
    filespec = dictionary({
        '/Type': named('Filespec'), '/F': attachment_name, '/UF': attachment_name,
        '/EF': dictionary({'/F': doc.add_object(embedded)}),
    })
    names = generic.ArrayObject([attachment_name, doc.add_object(filespec)])
    doc.root['/Names'] = dictionary({'/EmbeddedFiles': dictionary({'/Names': names})})
    metadata = generic.StreamObject(dictionary({'/Type': named('Metadata'), '/Subtype': named('XML')}), stream_data=(
        b'<x:xmpmeta xmlns:x="adobe:ns:meta/">'
        b'<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
        b'<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">'
        b'<dc:title><rdf:Alt><rdf:li xml:lang="x-default">Harbor public metadata</rdf:li></rdf:Alt></dc:title>'
        b'</rdf:Description></rdf:RDF></x:xmpmeta>'
    ))
    metadata.add_crypt_filter(named('Identity'), handler=handler)
    doc.root['/Metadata'] = doc.add_object(metadata)
    doc.root['/Lang'] = generic.TextStringObject('en')
    with path.open('wb') as destination:
        doc.write(destination)


def inspect_file(certificates, path, person, clear_copy):
    with path.open('rb') as stream:
        doc = reader.PdfFileReader(stream)
        identity = credential(certificates, person)
        result = doc.decrypt_pubkey(identity)
        if result.status == AuthStatus.FAILED:
            return {'authenticated': False}
        permissions = result.permission_flags
        stream_filter = doc.security_handler.get_stream_filter()
        for recipient in stream_filter.recipients:
            envelope = recipient['content']
            wrapper_key = pubkey.read_envelope_key(envelope, identity)
            if wrapper_key is None:
                continue
            encryption_info = envelope['encrypted_content_info']
            payload = pubkey.aes_cbc_decrypt(wrapper_key, encryption_info['encrypted_content'].native,
                                              encryption_info['content_encryption_algorithm'].encryption_iv)
            if len(payload) != 24:
                raise ValueError('A default crypt filter must carry the four-byte permissions word')
            permission_bytes = payload[20:]
            break
        else:
            raise ValueError('No matching recipient envelope after successful authentication')
        pages = []
        for page in doc.root['/Pages']['/Kids']:
            contents = page.get_object()['/Contents']
            if not isinstance(contents, generic.ArrayObject):
                contents = [contents]
            streams = [content.get_object() for content in contents]
            pages.append(b'\n'.join(content.data for content in streams).decode('latin1'))
            if clear_copy:
                for content in streams:
                    content.strip_filters()
        file_spec = doc.root['/Names']['/EmbeddedFiles']['/Names'][1].get_object()
        embedded = file_spec['/EF']['/F']
        attachment = embedded.data.decode('ascii')
        metadata = doc.root['/Metadata']
        metadata_text = metadata.data.decode('utf-8')
        if clear_copy:
            embedded.strip_filters()
            metadata.strip_filters()
            copy = writer.copy_into_new_writer(doc)
            copy.output_version = doc.input_version
            with clear_copy.open('wb') as output:
                copy.write(output)
        return {
            'authenticated': True, 'version': '.'.join(map(str, doc.input_version)), 'pages': pages,
            'owner': PubKeyPermissions.ALLOW_ENCRYPTION_CHANGE in permissions,
            'copy': PubKeyPermissions.ALLOW_CONTENT_EXTRACTION in permissions,
            'print': PubKeyPermissions.ALLOW_PRINTING in permissions,
            'edit': PubKeyPermissions.ALLOW_MODIFICATION_GENERIC in permissions,
            'attachment': attachment, 'metadata': metadata_text,
            'ownerBits': {order:bool(int.from_bytes(permission_bytes, order) & 2) for order in ('big', 'little')},
        }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('certificates', type=Path)
    jobs = parser.add_subparsers(dest='mode', required=True)
    generate = jobs.add_parser('generate')
    generate.add_argument('output', type=Path)
    inspect = jobs.add_parser('inspect')
    inspect.add_argument('document', type=Path)
    inspect.add_argument('person', choices=('alina', 'bruno', 'unrelated'))
    inspect.add_argument('--clear-copy', type=Path)
    args = parser.parse_args()
    if args.mode == 'generate':
        args.output.mkdir(parents=True, exist_ok=True)
        create_fixture(args.certificates, args.output / 'pdf17-certificate-aes128-harbor.pdf', legacy=True)
        create_fixture(args.certificates, args.output / 'pdf17-certificate-aes128-harbor-le.pdf', legacy=True, little_endian=True)
        create_fixture(args.certificates, args.output / 'pdf20-certificate-aes256-harbor.pdf', legacy=False)
    else:
        print(json.dumps(inspect_file(args.certificates, args.document, args.person, args.clear_copy)))


if __name__ == '__main__':
    main()
