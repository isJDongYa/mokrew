"""Generate independent reference PDFs for protection modes outside the native editor."""

import hashlib
import json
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
from pyhanko.sign.general import load_cert_from_pemder
from pyhanko.sign.signers import PdfSignatureMetadata, SimpleSigner, sign_pdf
from pyhanko.sign.validation import validate_pdf_signature
from pyhanko_certvalidator import ValidationContext


source, certificates, output = map(Path, sys.argv[1:])
output.mkdir(parents=True, exist_ok=True)
synthetic_credential = b'synthetic-only-85'
owner = SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates / 'alina.p12', synthetic_credential)
restricted = SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates / 'bruno.p12', synthetic_credential)
unrelated = SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates / 'unrelated.p12', synthetic_credential)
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


def describe(path, source_version, plaintext, result, keys):
    return {'file': str(path), 'sha256': hashlib.sha256(path.read_bytes()).hexdigest(), 'version': source_version,
            'independentCopy': str(plaintext), 'authentication': result.status.name, 'mac': result.mac_status.name,
            'keys': keys, 'status': 'independent-reference'}


def read_clear(path, profile, keys):
    plaintext = output / (path.stem + '-independent-layout.pdf')
    with path.open('rb') as stream:
        reader = PdfFileReader(stream)
        if profile == 'attached-mac':
            outcome = reader.decrypt(password)
            assert reader.trailer['/AuthCode']['/MACLocation'] == '/AttachedToSig'
            signature = reader.trailer['/AuthCode']['/SigObjRef']
            assert signature['/Type'] == '/Sig'
            validation = validate_pdf_signature(reader.embedded_signatures[0], signer_validation_context=ValidationContext(
                trust_roots=[load_cert_from_pemder(certificates / 'alina.crt')],
            ))
            assert validation.intact and validation.valid and validation.trusted
        else:
            outcome = reader.decrypt_pubkey(owner)
            encryption = reader.encrypt_dict
            if profile == 'legacy-recipients':
                assert encryption['/SubFilter'] == '/adbe.pkcs7.s4' and len(encryption['/Recipients']) == 2
            elif profile == 'certificate-mac':
                assert len(encryption['/KDFSalt']) == 32
            else:
                assert encryption['/StmF'] == encryption['/StrF'] == '/Identity'
                assert encryption['/EFF'] == '/DefEmbeddedFile'
                assert encryption['/CF']['/DefEmbeddedFile']['/AuthEvent'] == '/EFOpen'
        assert outcome.status.name in {'USER', 'OWNER'}
        expected_mac = 'SUCCESSFUL' if profile in {'attached-mac', 'certificate-mac'} else 'NOT_APPLICABLE'
        assert outcome.mac_status.name == expected_mac
        names = reader.root['/Names']['/EmbeddedFiles']['/Names']
        saved_file = next(names[i + 1].get_object() for i in range(0, len(names), 2) if names[i] == 'signal-readings.csv')
        assert saved_file['/EF']['/F'].data == attachment
        clear = copy_into_new_writer(reader, {'stream_xrefs': False})
        with plaintext.open('wb') as target:
            clear.write(target)
        version = '.'.join(map(str, reader.input_version))
    if profile != 'attached-mac':
        with path.open('rb') as stream:
            assert PdfFileReader(stream).decrypt_pubkey(unrelated).status.name == 'FAILED'
    record = describe(path, version, plaintext, outcome, keys)
    if profile == 'attached-mac':
        record['signature'] = 'valid-trusted-synthetic-certificate'
    return record


results = []
for profile, version, key in [
    ('legacy-recipients', (1, 7), 'EncryptionPublicKey.Recipients'),
    ('attachment-only', (1, 7), 'CryptFilterPublicKeyMap.DefEmbeddedFile'),
    ('certificate-mac', (2, 0), 'EncryptionPublicKey.KDFSalt'),
]:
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
    results.append(read_clear(path, profile, [key]))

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
results.append(read_clear(signed, 'attached-mac', ['AuthCode.SigObjRef']))
print(json.dumps(results, indent=2))
