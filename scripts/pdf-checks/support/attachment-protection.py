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

from pyhanko.pdf_utils import generic, writer
from pyhanko.pdf_utils.crypt.api import CryptFilterConfiguration
from pyhanko.pdf_utils.crypt.permissions import StandardPermissions
from pyhanko.pdf_utils.crypt.standard import StandardAESCryptFilter, StandardSecurityHandler, StandardSecuritySettingsRevision
from pypdf import PdfReader


OWNER = 'synthetic-survey-owner-96'
READER = 'synthetic-survey-reader-96'
ATTACHMENT = b'Survey office records, pier seventeen.\n'


def named(value):
    return generic.pdf_name('/' + value)


def dictionary(entries):
    return generic.DictionaryObject({named(key): value for key, value in entries.items()})


class PublicEmbeddedFile(generic.StreamObject):
    def write_to_stream(self, stream, handler=None, container_ref=None):
        # The configured EFF is Identity. This fixture's small stream dictionary has no strings.
        return super().write_to_stream(stream, handler=None, container_ref=container_ref)


def create(path, attachment_filter):
    document = writer.PdfFileWriter(stream_xrefs=False)
    document.output_version = (1, 7)
    document.document_meta.title = 'Pier survey ledger'
    default_filter = named('StdCF')
    config = CryptFilterConfiguration(
        {default_filter: StandardAESCryptFilter(keylen=16)}, default_stream_filter=default_filter,
        default_string_filter=default_filter, default_file_filter=named(attachment_filter),
    )
    handler = StandardSecurityHandler.build_from_pw_legacy(
        StandardSecuritySettingsRevision.RC4_OR_AES128,
        document.document_id[0], OWNER, READER, crypt_filter_config=config,
        perms=StandardPermissions.TOLERATE_MISSING_PDF_MAC, compat_entries=False,
    )
    document._assign_security_handler(handler)
    font = dictionary({'Type': named('Font'), 'Subtype': named('Type1'), 'BaseFont': named('Courier')})
    resources = dictionary({'Font': dictionary({'F1': document.add_object(font)})})
    for page in (1, 2):
        background = f"""q 1 g 0 0 420 300 re f .18 .28 .42 rg 30 197 360 62 re f
            1 g BT /F1 18 Tf 42 224 Td (Pier survey ledger {page} of 2) Tj ET
            .18 .28 .42 rg BT /F1 13 Tf 42 160 Td (Inspection scheduled) Tj ET
            .26 .51 .45 rg 42 120 315 5 re f Q""".encode('ascii')
        body = generic.StreamObject(stream_data=background)
        document.insert_page(writer.PageObject(document.add_object(body), (0, 0, 420, 300), resources))

    file_name = generic.TextStringObject('survey-records.txt')
    stream_type = PublicEmbeddedFile if attachment_filter == 'Identity' else generic.StreamObject
    embedded = stream_type(dictionary({'Type': named('EmbeddedFile')}), stream_data=ATTACHMENT)
    file = dictionary({'Type': named('Filespec'), 'F': file_name, 'UF': file_name,
                       'EF': dictionary({'F': document.add_object(embedded)})})
    document.root['/Names'] = dictionary({'EmbeddedFiles': dictionary({
        'Names': generic.ArrayObject([file_name, document.add_object(file)])
    })})
    with path.open('wb') as output:
        document.write(output)


def inspect(path, password):
    document = PdfReader(path, strict=True)
    role = document.decrypt(password).name
    if role == 'NOT_DECRYPTED':
        return {'role': role}
    file = document.trailer['/Root']['/Names']['/EmbeddedFiles']['/Names'][1].get_object()
    ref = file['/EF'].raw_get('/F')
    # Preserve the physical embedded stream until the declared file filter is selected.
    document._override_encryption = True
    try:
        stream = ref.get_object()
        cipher = document._encryption._make_crypt_filter(ref.idnum, ref.generation).ef_crypt
        stream._data = cipher.decrypt(stream._data, strict=True)
        attachment = stream.get_data().decode('ascii')
    finally:
        document._override_encryption = False
    return {'role': role, 'version': document.pdf_header, 'title': document.metadata.title,
            'pages': [page.extract_text() for page in document.pages], 'attachment': attachment}


def main():
    args = argparse.ArgumentParser()
    jobs = args.add_subparsers(dest='action', required=True)
    generate = jobs.add_parser('generate')
    generate.add_argument('directory', type=Path)
    verify = jobs.add_parser('inspect')
    verify.add_argument('file', type=Path)
    verify.add_argument('password')
    options = args.parse_args()
    if options.action == 'generate':
        options.directory.mkdir(parents=True, exist_ok=True)
        create(options.directory / 'pdf17-standard-aes128-embedded-encrypted.pdf', 'StdCF')
        create(options.directory / 'pdf17-standard-aes128-embedded-identity.pdf', 'Identity')
    else:
        print(json.dumps(inspect(options.file, options.password)))


if __name__ == '__main__':
    main()
