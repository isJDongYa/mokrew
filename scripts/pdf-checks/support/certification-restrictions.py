# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify an exported certification against the isolated test CA."""
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
import json
import os
import re
import subprocess
import sys
import pikepdf as pdf

saved, fixtures = map(Path, sys.argv[1:])
target = saved / 'certified-31.pdf'
source = (fixtures / 'pdf-31-control-room-signoff.pdf').read_bytes()
data = target.read_bytes()
assert data.startswith(source)
with pdf.open(target) as doc:
    signature = doc.Root.Perms.DocMDP
    assert signature.Reference[0].TransformParams.P == 1
    bounds = list(signature.ByteRange)
    assert bounds[0] == 0 and bounds[2] + bounds[3] == len(data)
    gap = data[bounds[1]:bounds[2]]
    assert re.fullmatch(rb'<[a-fA-F0-9]+>',gap)
    cms = bytes.fromhex(gap[1:-1].decode('ascii'))
    assert cms == bytes(signature.Contents)
payload = data[:bounds[1]] + data[bounds[2]:]
with TemporaryDirectory(dir=saved) as work:
    message = Path(work) / 'signed-bytes'
    message.write_bytes(payload)
    result = subprocess.run([
        os.environ.get('MOKREW_TEST_OPENSSL', 'openssl'),'cms','-verify','-inform','DER','-binary','-CAfile',str(saved / 'test-root.pem'),
        '-purpose','any','-content',str(message),
    ],input=cms,check=True,capture_output=True)
    assert result.stdout == payload
(saved / 'certificate-check.json').write_text(json.dumps({
    'rootCertificateSha256':sha256((saved/'test-root.pem').read_bytes()).hexdigest(),
    'original':sha256(source).hexdigest(),'copy':sha256(data).hexdigest(),'ranges':bounds,
    'verified':result.stderr.decode().strip(),'permission':1,
},indent=2))
