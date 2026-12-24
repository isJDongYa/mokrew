# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Create disposable local PAdES controls; no private key is written to disk."""
import hashlib
import io
import json
import sys
from datetime import datetime, timezone, timedelta
from pathlib import Path

from asn1crypto import cms, crl, keys, x509 as asn_cert
from cryptography import x509
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding, rsa
from cryptography.hazmat.primitives.serialization import Encoding, PrivateFormat, NoEncryption
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign import fields, signers, timestamps
from pyhanko.sign.validation.dss import DocumentSecurityStore
from pyhanko_certvalidator.registry import SimpleCertificateStore

fixtures, output = [Path(x) for x in sys.argv[1:3]]
output.mkdir(parents=True, exist_ok=True)
cases = {}
now = datetime.now(timezone.utc).replace(microsecond=0)


def identity(label, parent=None, tsa=False, authority=False):
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    subject = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, 'Sandbox ' + label)])
    issuer = parent[0].subject if parent else subject
    issuer_key = parent[1] if parent else key
    build = (x509.CertificateBuilder().subject_name(subject).issuer_name(issuer)
             .public_key(key.public_key()).serial_number(x509.random_serial_number())
             .not_valid_before(now - timedelta(days=1)).not_valid_after(now + timedelta(days=90))
             .add_extension(x509.BasicConstraints(ca=authority, path_length=None), True)
             .add_extension(x509.KeyUsage(not authority, not authority and not tsa, False,
                                           False, False, authority, authority, None, None), True)
             .add_extension(x509.SubjectKeyIdentifier.from_public_key(key.public_key()), False)
             .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(issuer_key.public_key()), False))
    if tsa:
        build = build.add_extension(x509.ExtendedKeyUsage([x509.ExtendedKeyUsageOID.TIME_STAMPING]), True)
    certificate = build.sign(issuer_key, hashes.SHA256())
    return (certificate, key, asn_cert.Certificate.load(certificate.public_bytes(Encoding.DER)),
            keys.PrivateKeyInfo.load(key.private_bytes(Encoding.DER, PrivateFormat.PKCS8, NoEncryption())))


def revocations(authority):
    signed = (x509.CertificateRevocationListBuilder().issuer_name(authority[0].subject)
              .last_update(now - timedelta(hours=1)).next_update(now + timedelta(days=7))
              .add_extension(x509.CRLNumber(1), False)
              .add_extension(x509.AuthorityKeyIdentifier.from_issuer_public_key(authority[1].public_key()), False)
              .sign(authority[1], hashes.SHA256()))
    return crl.CertificateList.load(signed.public_bytes(Encoding.DER))


root = identity('Root', authority=True)
issuer = identity('Issuer', root, authority=True)
owner = identity('Author', issuer)
clock = identity('Clock', root, tsa=True)
clock2 = identity('Renewal', root, tsa=True)
root_crl, signer_crl = revocations(root), revocations(issuer)
registry = SimpleCertificateStore.from_certs([root[2], issuer[2]])
signer = signers.SimpleSigner(owner[2], owner[3], registry)
authority = timestamps.DummyTimeStamper(clock[2], clock[3], fixed_dt=now)
renewal = timestamps.DummyTimeStamper(clock2[2], clock2[3], fixed_dt=now + timedelta(seconds=5))
(output / 'test-root.pem').write_bytes(root[0].public_bytes(Encoding.PEM))
source = fixtures / 'pdf-30-signature-fields-and-appearances.pdf'
original = source.read_bytes()


def writer(raw):
    return IncrementalPdfFileWriter(io.BytesIO(raw))


def sample(name, raw):
    cases[name] = dict(length=len(raw), sha256=hashlib.sha256(raw).hexdigest())
    (output / (name + '.pdf')).write_bytes(raw)
    return raw


def sign(token=False, reason=None):
    meta = signers.PdfSignatureMetadata(field_name='OperationsApproval', md_algorithm='sha256',
                                       subfilter=fields.SigSeedSubFilter.PADES, reason=reason)
    service = signers.PdfSigner(meta, signer, timestamper=authority if token else None)
    return service.sign_pdf(writer(original), bytes_reserved=32768, existing_fields_only=True).getvalue()


def revise_cms(raw, fn, resign):
    embedded = PdfFileReader(io.BytesIO(raw)).embedded_signatures[0]
    _, lo, hi, _ = embedded.byte_range
    container = cms.ContentInfo.load(bytes.fromhex(raw[lo+1:hi-1].decode()))
    info = container['content']['signer_infos'][0]
    fn(info)
    if resign:
        signed = info['signed_attrs'].untag().dump(force=True)
        info['signature'] = owner[1].sign(signed, padding.PKCS1v15(), hashes.SHA256())
    new = container.dump(force=True).hex().upper().encode()
    assert len(new) <= hi-lo-2
    return raw[:lo+1] + new.ljust(hi-lo-2, b'0') + raw[hi-1:]


def dss(raw, lists):
    file = writer(raw)
    DocumentSecurityStore.supply_dss_in_writer(file, sig_contents=None,
        certs=[root[2], issuer[2], owner[2], clock[2], clock2[2]], crls=lists)
    result = io.BytesIO()
    file.write(result)
    return result.getvalue()


def archive(raw, service, name):
    return signers.PdfTimeStamper(service, field_name=name).timestamp_pdf(
        writer(raw), 'sha256', bytes_reserved=24576).getvalue()


def without_binding(info):
    info['signed_attrs'] = [a for a in info['signed_attrs'] if a['type'].native != 'signing_certificate_v2']


def cert_binding(info):
    return next(a['values'][0]['certs'][0] for a in info['signed_attrs'] if a['type'].native == 'signing_certificate_v2')


def add_time(info):
    info['signed_attrs'].append(cms.CMSAttribute({'type': 'signing_time', 'values': [cms.Time({'utc_time': now})]}))


bb = sample('bb', sign())
sample('bb-no-binding', revise_cms(bb, without_binding, True))
sample('bb-certificate', revise_cms(bb, lambda i: cert_binding(i).__setitem__('cert_hash', bytes(32)), True))
sample('bb-serial', revise_cms(bb, lambda i: cert_binding(i)['issuer_serial'].__setitem__('serial_number', 42), True))
sample('bb-attribute-time', revise_cms(bb, add_time, True))
bt = sample('bt', sign(True))
other = PdfFileReader(io.BytesIO(sign(True, 'Different signing input'))).embedded_signatures[0]
sample('bt-unrelated', revise_cms(bt, lambda i: i.__setitem__('unsigned_attrs', other.signer_info['unsigned_attrs']), False))
lt = sample('lt', dss(bt, [root_crl, signer_crl]))
partial = sample('lt-no-author-crl', dss(bt, [root_crl]))
sample('lt-no-issuer-crl', dss(bt, [signer_crl]))
first = sample('archive-1', archive(lt, authority, 'ProofOne'))
sample('archive-2', archive(first, renewal, 'ProofTwo'))
premature = sample('archive-incomplete', archive(partial, authority, 'ProofIncomplete'))
sample('archive-late-material', dss(premature, [root_crl, signer_crl]))
assert source.read_bytes() == original
(output / 'cases.json').write_text(json.dumps(dict(source=source.name, sourceHash=hashlib.sha256(original).hexdigest(),
    observed=(now+timedelta(minutes=1)).isoformat(), cases=cases), indent=2))
print(len(cases), 'PAdES cases', output)
