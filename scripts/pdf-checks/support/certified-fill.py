# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independently reopen each saved copy, including incremental signature ranges."""
import hashlib
import io
import json
from pathlib import Path
import os
import re
import subprocess
import sys
from tempfile import TemporaryDirectory

import pikepdf
from asn1crypto import cms as cms_format

samples, root, folder = map(Path, sys.argv[1:])
run = json.loads((folder / 'certification.json').read_text())
def digest(data):
    return hashlib.sha256(data).hexdigest()

assert len(run['rounds']) == 2
assert Path(run['name']).name == run['name'] and run['name'].endswith('.pdf')
path = (samples / run['name']).resolve(strict=True)
assert path.parent == samples.resolve(strict=True)
assert not folder.resolve().is_relative_to(samples.resolve())
original = path.read_bytes()
assert digest(original) == run['source']
previous = original
checks = []
for index, value in enumerate(('/Off', '/Yes', '/Off')):
    data = original if not index else (folder / f'filled-{index-1}.pdf').read_bytes()
    if index:
        assert digest(data) == run['rounds'][index-1]['output'] and data.startswith(previous)
        assert re.findall(rb'^(\d+ \d+) obj\s*$', data[len(previous):], re.M) == [b'10 0']
    with pikepdf.open(io.BytesIO(data), attempt_recovery=False) as pdf:
        assert not pdf.check_pdf_syntax()
        signed = pdf.Root.Perms.DocMDP
        assert signed.Reference[0].TransformParams.P == 2
        a, b, c, d = list(signed.ByteRange)
        assert a == 0 and c+d == len(original) and data[b:c] == original[b:c]
        payload = data[a:b] + data[c:c+d]
        cms = bytes(signed.Contents)
        assert cms[:2] == bytes.fromhex('3082')
        length = int.from_bytes(cms[2:4], 'big')+4
        assert not any(cms[length:])
        envelope = cms_format.ContentInfo.load(cms[:length],strict=True)
        signer, = envelope['content']['signer_infos']
        signed_at, = [attr['values'][0].native for attr in signer['signed_attrs'] if attr['type'].native == 'signing_time']
        # Validate the historical test chain at the signed time, without changing the host trust store.
        with TemporaryDirectory() as temp:
            content = Path(temp) / 'payload'
            content.write_bytes(payload)
            verified = subprocess.run([os.environ.get('MOKREW_TEST_OPENSSL','openssl'),'cms',
                '-verify','-binary','-inform','DER','-content',str(content),'-CAfile',str(root),
                '-purpose','any','-attime',str(int(signed_at.timestamp()))],
                input=cms[:length],check=True,capture_output=True,timeout=30)
        assert verified.stdout == payload
        field = pdf.Root.AcroForm.Fields[1]
        assert field.objgen == (10,0) and str(field.V) == str(field.AS) == value
        assert pdf.pages[0].Annots[1].objgen == field.objgen
        appearance = field.AP.N[value].read_bytes()
        assert (b'26 24 l S' in appearance) == (value=='/Yes')
        pages = [digest(page.Contents.read_bytes()) for page in pdf.pages]
        if index:
            assert pages == checks[0]['pages']
        checks.append(dict(digest=digest(data), length=len(data), signed=digest(payload),
            verified=digest(verified.stdout), pages=pages, value=value,
            byteRange=[a,b,c,d], appearance=digest(appearance), signingTime=signed_at.isoformat()))
    previous = data
assert len({entry['signed'] for entry in checks}) == 1
assert checks[0]['appearance'] == checks[2]['appearance'] != checks[1]['appearance']
(folder / 'independent.json').write_text(json.dumps(checks, indent=2))
print('Independent CMS verification, field states, both page streams and appearances passed')
