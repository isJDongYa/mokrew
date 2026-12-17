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
    result = {'source': sha(base), 'anchor': sha(trust.read_bytes()), 'files': []}
    for num, name in enumerate(['pdf-31-ui-certified.pdf', 'pdf-31-ui-cosigned.pdf'], 1):
        path = root / name
        raw = path.read_bytes()
        entries = []
        with pikepdf.open(path, attempt_recovery=False) as pdf, TemporaryDirectory(dir=root) as tmp:
            assert len(pdf.pages) == 3
            assert '/Prev' in pdf.trailer
            sigs = [o for o in pdf.objects if isinstance(o,pikepdf.Dictionary) and '/ByteRange' in o]
            assert len(sigs) == num
            for i, obj in enumerate(sorted(sigs,key=lambda o:int(o.ByteRange[1]))):
                zero, end, resume, count = map(int,obj.ByteRange)
                assert zero == 0 and 0 < end < resume < len(raw)
                assert count > 0 and resume + count == len([first,second][i])
                assert raw[end:end+1] == b'<' and raw[resume-1:resume] == b'>'
                assert bytes.fromhex(raw[end+1:resume-1].decode('ascii')) == bytes(obj.Contents)
                covered = raw[:end] + raw[resume:resume+count]
                detached = Path(tmp)/'cms.der'
                detached.write_bytes(bytes(obj.Contents))
                content = Path(tmp)/'covered.bin'
                content.write_bytes(covered)
                verify = [os.environ.get('MOKREW_TEST_OPENSSL','openssl'),'cms','-verify','-binary',
                          '-inform','DER','-in',str(detached),'-content',str(content),'-out',os.devnull]
                no_roots = ['-no-CAfile','-no-CApath','-no-CAstore']
                def check(*args):
                    return subprocess.run([*verify,*args],capture_output=True,check=False)
                verified = check('-noverify')
                assert verified.returncode == 0, verified.stderr
                untrusted = check(*no_roots,'-purpose','any')
                assert untrusted.returncode != 0 and b'certificate verify error' in untrusted.stderr.lower(),untrusted.stderr
                trusted = check('-CAfile',str(trust),'-no-CApath','-no-CAstore','-purpose','any')
                assert trusted.returncode == 0, trusted.stderr
                # In-memory negative control. Preserve both signed files on disk.
                content.write_bytes(bytes([covered[0]^1])+covered[1:])
                assert check('-noverify').returncode != 0
                entries.append(dict(reference=obj.objgen, ranges=[zero,end,resume,count],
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
    path=Path(sys.argv[1])
    samples=Path(os.environ['MOKREW_TEST1_DIR'])/'__echoink_document_fixtures__'/'pdf'
    report=signed_files(path/'signing',samples)
    report['build']=(path/'signing/build.sha256').read_text().strip()
    (path/'signatures.json').write_text(json.dumps(report,indent=2)+'\n')
    print('Verified both signatures, exact coverage, append-only revisions and test root.')
