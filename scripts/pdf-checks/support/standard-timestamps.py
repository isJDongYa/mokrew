# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Cross-check the actual byte ranges, token imprint and detached CMS with OpenSSL."""
from datetime import datetime
import hashlib
import json
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from pyhanko.pdf_utils.reader import PdfFileReader

root = Path(sys.argv[1]) / 'test-30-signature-root.pem'
directory = Path(sys.argv[2])
with TemporaryDirectory() as tmp:
    ranges = Path(tmp) / 'content.bin'
    der = Path(tmp) / 'token.der'
    results = {}
    for path in sorted(directory.glob('S05-*.json')):
        report = json.loads(path.read_text())
        row = report['row']
        raw = path.with_suffix('.pdf').read_bytes()
        assert raw == (directory / (path.stem + '-reopened.pdf')).read_bytes()
        with path.with_suffix('.pdf').open('rb') as file:
            sig = next(item for item in PdfFileReader(file, strict=True).embedded_signatures
                       if list(item.byte_range) == row['byteRange'])
            start, left, right, tail = sig.byte_range
            assert start == 0 and raw[left] == 60 and raw[right-1] == 62
            data = raw[:left] + raw[right:right+tail]
            ranges.write_bytes(data)
            cms = bytes.fromhex(raw[left+1:right-1].decode())
            der.write_bytes(cms[:len(sig.pkcs7_content)] if hasattr(sig, 'pkcs7_content') else cms)
            document_stamp = row['kind'] == 'timestamp'
            if document_stamp:
                from asn1crypto.cms import ContentInfo
                token = ContentInfo.load(cms)
                der.write_bytes(token.dump())
                info = token['content']['encap_content_info']['content'].parsed
                expected = info['message_imprint']['hashed_message'].native.hex()
                algorithm = info['message_imprint']['hash_algorithm']['algorithm'].native
                command = ['ts', '-verify', '-token_in', '-in', str(der), '-data', str(ranges)]
                date = info['gen_time'].native
                if row['integrity'] == 'valid':
                    assert datetime.fromisoformat(row['timestamp']['date']) == date
                    assert row['timestamp']['digest'] == algorithm
            else:
                attrs = sig.signer_info['signed_attrs']
                expected = next(item['values'][0].native.hex() for item in attrs if item['type'].native == 'message_digest')
                algorithm = sig.signer_info['digest_algorithm']['algorithm'].native
                command = ['cms', '-verify', '-inform', 'DER', '-binary', '-content', str(ranges),
                           '-in', str(der), '-purpose', 'any', '-out', str(Path(tmp) / 'verified')]
            actual = hashlib.new(algorithm, data).hexdigest()
            verified = subprocess.run(['openssl', *command, '-CAfile', str(root)], capture_output=True)
            assert (verified.returncode == 0) == (actual == expected) == (row['integrity'] == 'valid'), verified.stderr
            results[path.stem] = dict(actual=actual, expected=expected, algorithm=algorithm, range=list(sig.byte_range),
                                      openssl=verified.returncode, result=verified.stderr.decode(), root=root.name)
    assert len(results) == 11
    (directory / 'timestamp-independent.json').write_text(json.dumps(results, indent=2))
    print('Cross-checked', len(results), 'originals, comparison copies and negative controls')
