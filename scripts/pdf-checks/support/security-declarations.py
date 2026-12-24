# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Build and independently authenticate synthetic PDF 2.0 security declarations."""
from datetime import datetime, timezone
from hashlib import sha256
import json

from fixture_objects import directories
import pymupdf

from asn1crypto import keys, x509 as asn1cert
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.x509.oid import NameOID
import pikepdf
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer

samples, output = directories()
source = samples / 'pdf-38-linearized-first-window-and-hints.pdf'
fixtures = output / 'cases' / '__echoink_document_fixtures__' / 'pdf'
fixtures.mkdir(parents=True)
clear_copies = output / 'verified'
clear_copies.mkdir()


def pages(path):
    with pymupdf.open(path) as document:
        return [dict(text=page.get_text(), size=list(page.rect),
                     pixels=sha256(page.get_pixmap().samples).hexdigest()) for page in document]


control = pages(source)
assert len(control) > 0
report = {}

key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
subject = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, 'mokrew synthetic PDF recipient 38')])
certificate = x509.CertificateBuilder().subject_name(subject).issuer_name(subject).public_key(key.public_key()).serial_number(3838).not_valid_before(
    datetime(2020, 1, 1, tzinfo=timezone.utc)).not_valid_after(datetime(2040, 1, 1, tzinfo=timezone.utc)).add_extension(
    x509.KeyUsage(digital_signature=False, content_commitment=False, key_encipherment=True,
        data_encipherment=False, key_agreement=False, key_cert_sign=False, crl_sign=False,
        encipher_only=False, decipher_only=False), critical=True).sign(key, hashes.SHA256())
recipient = asn1cert.Certificate.load(certificate.public_bytes(serialization.Encoding.DER))
private = keys.PrivateKeyInfo.load(key.private_bytes(serialization.Encoding.DER, serialization.PrivateFormat.PKCS8, serialization.NoEncryption()))
credential = SimpleEnvelopeKeyDecrypter(cert=recipient, private_key=private)
password = 'synthetic-mac-software-proof-38'

for name, prepare, authenticate in [
    ('comparison-38-cms-recipient-certificate.pdf',
        lambda writer: writer.encrypt_pubkey([recipient], pdf_mac=False),
        lambda reader: reader.decrypt_pubkey(credential)),
    ('comparison-38-aes-gcm-with-pdf-mac.pdf',
        lambda writer: writer.encrypt(password, use_gcm=True, pdf_mac=True),
        lambda reader: reader.decrypt(password)),
    ('comparison-38-aes-cbc-with-pdf-mac.pdf',
        lambda writer: writer.encrypt(password, 'synthetic-mac-reader-38', use_gcm=False, pdf_mac=True),
        lambda reader: reader.decrypt(password)),
    ('comparison-38-aes-gcm-without-mac.pdf',
        lambda writer: writer.encrypt(password, 'synthetic-gcm-reader-38', use_gcm=True, pdf_mac=False),
        lambda reader: reader.decrypt(password)),
]:
    target = fixtures / name
    with source.open('rb') as original, target.open('wb') as destination:
        writer = copy_into_new_writer(PdfFileReader(original))
        prepare(writer)
        writer.write(destination)
    with target.open('rb') as original, (clear_copies / name.replace('.pdf', '-pyhanko-verified.pdf')).open('wb') as destination:
        reader = PdfFileReader(original)
        result = authenticate(reader)
        assert result.status.name in ('OWNER', 'USER'), result
        if 'with-pdf-mac' in name:
            assert result.mac_status.name == 'SUCCESSFUL', result
        copy_into_new_writer(reader).write(destination)
        report[name] = dict(role=result.status.name, mac=result.mac_status.name,
                            sha256=sha256(target.read_bytes()).hexdigest())
    assert pages(destination.name) == control

with pikepdf.open(source) as original:
    original.save(fixtures / 'comparison-38-aes-cbc-with-object-streams.pdf', force_version='2.0',
        encryption=pikepdf.Encryption(owner=password, user='synthetic-compressed-reader-38', R=6),
        object_stream_mode=pikepdf.ObjectStreamMode.generate)

name = 'comparison-38-aes-cbc-with-object-streams.pdf'
target = fixtures / name
with pikepdf.open(target, password=password, attempt_recovery=False) as opened:
    assert opened.owner_password_matched and opened.encryption.R == 6
    assert any(isinstance(item,pikepdf.Stream) and item.get('/Type') == '/ObjStm' for item in opened.objects)
    clear = clear_copies / name
    opened.save(clear, encryption=False)
assert pages(clear) == control
report[name] = dict(role='OWNER', sha256=sha256(target.read_bytes()).hexdigest())
(output / 'verified.json').write_text(json.dumps(dict(pages=control,files=report), indent=2)+'\n')
