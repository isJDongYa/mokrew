# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Reopen the actual desktop outputs and verify revisions, coverage and removed data."""
import hashlib
import io
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

import pikepdf
import pymupdf

evidence = {}
openssl = os.environ.get('MOKREW_TEST_OPENSSL','openssl')


def sha(data):
    return hashlib.sha256(data).hexdigest()


def check_file(path):
    data = path.read_bytes()
    with pikepdf.open(path, attempt_recovery=False) as d, pymupdf.open(path) as rendered:
        warnings = d.check_pdf_syntax()
        assert not warnings, (path, warnings)
        evidence[path.name] = {
            'path':str(path), 'sha256':sha(data), 'pages':len(d.pages), 'objects':len(d.objects),
            'revisions':rendered.version_count, 'warnings':warnings,
            'rasters':[sha(p.get_pixmap().samples) for p in rendered],
            'marks':sum(1 for p in rendered for a in p.annots() if a.type[1]=='Redact'),
        }
    return evidence[path.name]


def signatures(path):
    raw = path.read_bytes()
    result = []
    with pikepdf.open(path,attempt_recovery=False) as d, TemporaryDirectory() as scratch:
        for obj in d.objects:
            if not isinstance(obj,pikepdf.Dictionary) or '/ByteRange' not in obj:
                continue
            start,left,right,length = [int(n) for n in obj.ByteRange]
            end = right+length
            assert start==0 and 0<left<right<end<=len(raw)
            assert raw[left:left+1]==b'<' and raw[right-1:right]==b'>'
            assert bytes.fromhex(raw[left+1:right-1].decode()) == bytes(obj.Contents)
            covered = raw[:left] + raw[right:end]
            filename=Path(scratch)/'data'
            filename.write_bytes(covered)
            cmd=[openssl,'cms','-verify','-binary','-inform','DER','-content',str(filename),'-noverify','-out',os.devnull]
            def verify():
                return subprocess.run(cmd,input=bytes(obj.Contents),stdout=subprocess.PIPE,stderr=subprocess.PIPE,timeout=30)
            ok=verify()
            assert ok.returncode==0,ok.stderr
            filename.write_bytes(covered[:20]+bytes([covered[20]^1])+covered[21:])
            assert verify().returncode!=0
            with pikepdf.open(io.BytesIO(raw[:end]),attempt_recovery=False) as rev:
                count=sum(1 for o in rev.objects if isinstance(o,pikepdf.Dictionary) and '/ByteRange' in o)
                field_names=[str(f.get('/T')) for f in rev.Root.AcroForm.Fields if f.get('/V')]
            result.append(dict(end=end,scope=[start,left,right,length],signedDigest=sha(raw[:end]),
                               signedFields=field_names,signatures=count,integrity=True,tamperRejected=True,
                               trust='not evaluated by -noverify'))
    result.sort(key=lambda item:item['end'])
    evidence[path.name]['signatures']=result
    return result


for given in sys.argv[1:]:
    path = Path(given)
    check_file(path)
    signatures(path)
    with pymupdf.open(path) as doc:
        evidence[path.name].update(
            fields=[(w.field_name, w.field_type_string) for p in doc for w in p.widgets()],
            notes=[a.type[1] for p in doc for a in p.annots()],
            text=doc[0].get_text(), pixels=[sha(p.get_pixmap().samples) for p in doc])
print(json.dumps(evidence))
