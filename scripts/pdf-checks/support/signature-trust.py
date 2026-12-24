# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent cold checks of actual desktop copies. No document engine imports."""
from pathlib import Path
from hashlib import sha256
import json
import os
import subprocess
import sys
from tempfile import TemporaryDirectory
import pikepdf

def sha(data):
    return sha256(data).hexdigest()

def signed_files(root, samples):
    first = (root / 'pdf-31-ui-certified.pdf').read_bytes()
    second = (root / 'pdf-31-ui-cosigned.pdf').read_bytes()
    base = (samples / 'pdf-31-control-room-signoff.pdf').read_bytes()
    trust = samples / 'test-30-signature-root.pem'
    assert first.startswith(base) and second.startswith(first)
    assert len(base) < len(first) < len(second)
    files = [root / 'pdf-31-ui-certified.pdf', root / 'pdf-31-ui-cosigned.pdf']
    command = [sys.executable, Path(__file__).with_name('signed-copies.py'), *files]
    inspected = json.loads(subprocess.check_output(command,timeout=90))
    result = {'source': sha(base), 'anchor': sha(trust.read_bytes()), 'files': []}
    for num, name in enumerate(['pdf-31-ui-certified.pdf', 'pdf-31-ui-cosigned.pdf'], 1):
        path = root / name
        raw = path.read_bytes()
        entries = []
        checked = inspected[name]
        assert checked['sha256'] == sha(raw) and checked['pages'] == 3
        sigs = checked['signatures']
        assert len(sigs) == num
        with pikepdf.open(path,attempt_recovery=False) as pdf:
            assert '/Prev' in pdf.trailer
        with TemporaryDirectory() as tmp:
            for i, sig in enumerate(sigs):
                assert sig['integrity'] and sig['tamperRejected']
                assert sig['signatures'] == i+1
                zero, end, resume, count = sig['scope']
                assert resume + count == len([first,second][i])
                assert sig['signedDigest'] == sha([first,second][i])
                covered = raw[:end] + raw[resume:resume+count]
                detached = Path(tmp)/'cms.der'
                detached.write_bytes(bytes.fromhex(raw[end+1:resume-1].decode('ascii')))
                content = Path(tmp)/'covered.bin'
                content.write_bytes(covered)
                verify = [os.environ.get('MOKREW_TEST_OPENSSL','openssl'),'cms','-verify','-binary',
                          '-inform','DER','-in',str(detached),'-content',str(content),'-out',os.devnull]
                no_roots = ['-no-CAfile','-no-CApath','-no-CAstore']
                def check(*args):
                    return subprocess.run([*verify,*args],capture_output=True,check=False,timeout=30)
                untrusted = check(*no_roots,'-purpose','any')
                assert untrusted.returncode != 0 and b'certificate verify error' in untrusted.stderr.lower(),untrusted.stderr
                trusted = check('-CAfile',str(trust),'-no-CApath','-no-CAstore','-purpose','any')
                assert trusted.returncode == 0, trusted.stderr
                # In-memory negative control. Preserve both signed files on disk.
                content.write_bytes(bytes([covered[0]^1])+covered[1:])
                assert check('-noverify').returncode != 0
                entries.append(dict(revision=sig['signedDigest'], ranges=[zero,end,resume,count],
                                    covered=sha(covered),coveredBytes=len(covered),revisionEnd=resume+count,
                                    laterBytes=len(raw)-resume-count,integrity=True,fixtureTrust=True,
                                    emptyTrust=False,changedBytesRejected=True))
        result['files'].append(dict(file=name,sha=sha(raw),size=len(raw),signatures=entries))
    a,b=result['files']
    origin=a['signatures'][0]
    one,two=b['signatures']
    assert origin['covered']==one['covered'] and one['laterBytes']==b['size']-a['size']>0
    assert two['laterBytes']==origin['laterBytes']==0 and two['ranges'][1]>a['size']
    return result

if __name__=='__main__':
    if not __debug__:
        sys.exit('Assertions required')
    samples, saved, out = map(Path,sys.argv[1:])
    report = signed_files(saved,samples)
    report['build'] = (saved/'build.sha256').read_text().strip()
    (out/'signatures.json').write_text(json.dumps(report,indent=2)+'\n')
    print('Verified both signatures, exact coverage, append-only revisions and test root.')
