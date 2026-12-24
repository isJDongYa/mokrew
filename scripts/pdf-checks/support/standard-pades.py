# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent CMS, timestamp, ESSCertID and historical DSS checks for local controls."""
import asyncio
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
import io
import json
import os
import subprocess
import sys

from asn1crypto.cms import ContentInfo
from cryptography import x509
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation.errors import SignatureValidationError
from pyhanko.sign.validation import async_validate_pdf_signature
from pyhanko.keys import load_cert_from_pemder
from pyhanko_certvalidator import ValidationContext

folder, directory = [Path(arg) for arg in sys.argv[1:3]]
root = folder / 'test-root.pem'
with TemporaryDirectory() as temp:
    token, body = [Path(temp) / n for n in ('token.der', 'signed.bin')]

    def verify(encoded, data, timestamp=False, ok=True):
        token.write_bytes(encoded)
        body.write_bytes(data)
        args = (['ts', '-verify', '-token_in', '-in', str(token), '-data', str(body)] if timestamp else
                ['cms', '-verify', '-binary', '-inform', 'DER', '-in', str(token),
                 '-content', str(body), '-purpose', 'any', '-out', str(Path(temp) / 'verified')])
        checked = subprocess.run([os.environ.get('MOKREW_TEST_OPENSSL', 'openssl'), *args, '-CAfile', str(root)], capture_output=True)
        assert (checked.returncode == 0) == ok, checked.stderr
        if timestamp:
            info = ContentInfo.load(encoded)['content']['encap_content_info']['content'].parsed
            imprint = info['message_imprint']
            assert imprint['hash_algorithm']['algorithm'].native == 'sha256'
            assert (imprint['hashed_message'].native == sha256(data).digest()) == ok
        return dict(status=checked.returncode, output=checked.stderr.decode(), sha256=sha256(data).hexdigest())

    def historical_material(reader, revision):
        catalog = reader.get_historical_resolver(revision).root
        if '/DSS' not in catalog:
            return [], []
        dss = catalog['/DSS']
        certs = [item.get_object().data for item in dss['/Certs']]
        crls = [item.get_object().data for item in dss['/CRLs']]
        issuers = []
        certificates = [x509.load_der_x509_certificate(data) for data in certs]
        for data in crls:
            revocations = x509.load_der_x509_crl(data)
            issuer = next(cert for cert in certificates if cert.subject == revocations.issuer)
            assert revocations.is_signature_valid(issuer.public_key())
            issuers.append(issuer.subject.rfc4514_string())
        return sorted(sha256(data).hexdigest() for data in certs + crls), sorted(issuers)

    results = {}
    for file in sorted(directory.glob('S05-*.pdf')):
        report = json.loads(file.with_suffix('.json').read_text())
        case = report['label']
        raw = file.read_bytes()
        assert raw == (folder / (case + '.pdf')).read_bytes()
        doc = PdfFileReader(io.BytesIO(raw), strict=True)
        signatures = doc.embedded_signatures
        assert len(signatures) == len(report['rows'])
        evidence = []
        independent = None
        if case in ('bb','bt','lt','archive-1','archive-2'):
            trust = ValidationContext(trust_roots=[load_cert_from_pemder(str(root))],allow_fetching=False)
            status = asyncio.run(async_validate_pdf_signature(signatures[0],signer_validation_context=trust))
            assert status.bottom_line, status.summary()
            independent = status.summary()
        for index, (sig, row) in enumerate(zip(signatures, report['rows'])):
            assert row['revision'] == sig.signed_revision + 1
            assert row['byteRange'] == list(sig.byte_range)
            start, left, right, tail = sig.byte_range
            assert start == 0 and right+tail <= len(raw)
            body_bytes = raw[:left] + raw[right:right+tail]
            der = ContentInfo.load(bytes.fromhex(raw[left+1:right-1].decode())).dump()
            info = verify(der, body_bytes, timestamp=index > 0)
            if index:
                archive = report['rows'][0]['pades']['archives'][index-1]
                material, issuers = historical_material(doc, sig.signed_revision)
                assert archive['end'] == right + tail and sorted(archive['material']) == material
                info.update(material=material, issuers=issuers)
            else:
                assert str(sig.sig_object['/SubFilter']) == '/ETSI.CAdES.detached'
                attrs = {item['type'].native: item['values'][0] for item in sig.signer_info['signed_attrs']}
                assert attrs['content_type'].native == 'data'
                assert attrs['message_digest'].native == sha256(body_bytes).digest()
                assert ('signing_time' in attrs) == (case == 'bb-attribute-time')
                assert ('signing_certificate_v2' in attrs) == (case != 'bb-no-binding')
                if 'signing_certificate_v2' in attrs:
                    sid = sig.signer_info['sid'].chosen
                    leaf = next(c.chosen for c in ContentInfo.load(der)['content']['certificates']
                                if c.chosen.serial_number == sid['serial_number'].native and c.chosen.issuer == sid['issuer'])
                    try:
                        assert sig.signer_cert.dump() == leaf.dump()
                        info['certificateSelection'] = 'matched'
                    except SignatureValidationError as exc:
                        assert case in ('bb-serial', 'bb-certificate')
                        info['certificateSelection'] = str(exc)
                    binding = attrs['signing_certificate_v2']['certs'][0]
                    match = binding['cert_hash'].native == sha256(leaf.dump()).digest()
                    serial = binding['issuer_serial']['serial_number'].native == leaf.serial_number
                    issuer = binding['issuer_serial']['issuer'][0].chosen.untag() == leaf.issuer
                    assert match == (case != 'bb-certificate') and serial == (case != 'bb-serial') and issuer
                    info.update(hashMatch=match, serialMatch=serial, issuerMatch=issuer)
                info['attributes'] = list(attrs)
                for attr in sig.signer_info['unsigned_attrs']:
                    if attr['type'].native == 'signature_time_stamp_token':
                        stamp = attr['values'][0]
                        data = sig.signer_info['signature'].native
                        info['signedTime'] = verify(stamp.dump(), data, True, case != 'bt-unrelated')
                        if case != 'bt-unrelated':
                            when = stamp['content']['encap_content_info']['content'].parsed['gen_time'].native
                            assert datetime.fromisoformat(row['pades']['proofTime']['date']) == when
            evidence.append(info)
        latest, issuers = historical_material(doc, doc.total_revisions-1)
        results[case] = dict(signatures=evidence, current=latest, issuers=issuers, validation=independent)
    assert len(results) == 14
    assert len(results['archive-late-material']['current']) == 7
    assert len(results['archive-late-material']['signatures'][1]['material']) == 6
    (directory / 'pades-independent.json').write_text(json.dumps(results, indent=2))
    print(len(results), 'signed files, all required independent checks succeeded')
