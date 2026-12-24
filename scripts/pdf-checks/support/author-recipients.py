# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
import sys
from pathlib import Path

from pyhanko.pdf_utils.crypt.api import CryptFilterConfiguration, SecurityHandlerVersion
from pyhanko.pdf_utils.crypt.permissions import PubKeyPermissions
from pyhanko.pdf_utils.crypt.pubkey import (
    PubKeyAdbeSubFilter,
    PubKeyAESCryptFilter,
    PubKeySecurityHandler,
    SimpleEnvelopeKeyDecrypter,
)
from pyhanko.pdf_utils.generic import DictionaryObject, StreamObject, pdf_name
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import PageObject, copy_into_new_writer
from pyhanko.sign.fields import SigFieldSpec
from pyhanko.sign.signers import PdfSignatureMetadata, SimpleSigner, sign_pdf


source, certificates, output = map(Path, sys.argv[1:4])
requested = sys.argv[4]
output.mkdir(parents=True, exist_ok=True)
synthetic_credential = b'synthetic-only-85'
owner = SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates / 'alina.p12', synthetic_credential)
restricted = SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates / 'bruno.p12', synthetic_credential)
password = 'synthetic-v002-signed-mac-owner'
attachment = b'station,reading\r\nNorth,42\r\nPier,17\r\n'


def copy_source(stream, version):
    writer = copy_into_new_writer(PdfFileReader(stream), {'stream_xrefs': False})
    writer.output_version = version
    writer.root.pop('/Metadata', None)
    return writer


def protect_pubkey(profile):
    if profile == 'legacy-recipients':
        handler = PubKeySecurityHandler.build_from_certs(
            [owner.cert], version=SecurityHandlerVersion.RC4_LONGER_KEYS, use_crypt_filters=False, pdf_mac=False
        )
        handler.add_recipients([restricted.cert], perms=PubKeyPermissions.ALLOW_PRINTING | PubKeyPermissions.TOLERATE_MISSING_PDF_MAC)
        return handler
    if profile == 'certificate-mac':
        return PubKeySecurityHandler.build_from_certs([owner.cert], version=SecurityHandlerVersion.AES256, pdf_mac=True)
    attachment_filter = pdf_name('/DefEmbeddedFile')
    configuration = CryptFilterConfiguration(
        {attachment_filter: PubKeyAESCryptFilter(keylen=16, acts_as_default=False)},
        default_file_filter=attachment_filter,
    )
    handler = PubKeySecurityHandler(
        SecurityHandlerVersion.RC4_OR_AES128, PubKeyAdbeSubFilter.S5, 16, crypt_filter_config=configuration,
    )
    handler.add_recipients([owner.cert])
    return handler


if requested in ('attachment-only','legacy-recipients','certificate-mac'):
    profile = requested
    version = (2, 0) if profile == 'certificate-mac' else (1, 7)
    path = output / f'{profile}.pdf'
    with source.open('rb') as stream, path.open('wb') as target:
        writer = copy_source(stream, version)
        if version == (1, 7):
            writer.root.pop('/DPartRoot', None)
            page = writer.find_page_for_modification(0)[0].get_object()
            page.pop('/DPart', None)
            for value in writer.objects.values():
                if isinstance(value, DictionaryObject):
                    for removed_key in ('/AF', '/AFRelationship', '/Mail_MediaTypeParameters'):
                        value.pop(removed_key, None)
        handler = protect_pubkey(profile)
        writer._assign_security_handler(handler)
        if profile == 'attachment-only':
            writer._encrypt.get_object()['/CF']['/DefEmbeddedFile']['/AuthEvent'] = pdf_name('/EFOpen')
            for value in writer.objects.values():
                if isinstance(value, StreamObject) and value.is_embedded_file_stream:
                    value.add_crypt_filter(pdf_name('/DefEmbeddedFile'), handler=handler)
        elif profile == 'legacy-recipients':
            rail = writer.add_object(StreamObject(stream_data=b'q .13 .32 .47 rg 0 0 450 180 re f .83 .91 .94 rg 40 87 370 22 re f Q'))
            writer.insert_page(PageObject(rail, (0, 0, 450, 180), DictionaryObject()))
        writer.write(target)
    assert attachment not in path.read_bytes()
else:
    assert requested == 'attached-mac'
    unsigned = output / 'before-attached-mac.pdf'
    with source.open('rb') as stream, unsigned.open('wb') as target:
        writer = copy_source(stream, (2, 0))
        writer.encrypt(password, pdf_mac=True)
        writer.write(target)
    signer = SimpleSigner.load_pkcs12(certificates / 'alina.p12', passphrase=synthetic_credential)
    signed = output / 'attached-mac.pdf'
    with unsigned.open('rb') as stream, signed.open('wb') as target:
        writer = IncrementalPdfFileWriter(stream)
        writer.encrypt(password)
        signature = PdfSignatureMetadata(field_name='Archive sign-off')
        sign_pdf(writer, signature, signer, new_field_spec=SigFieldSpec('Archive sign-off'), output=target)
