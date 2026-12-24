# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent field, historical-reference, sealed-byte and FDF import checks."""
import hashlib,json,io,sys,subprocess,os
from pathlib import Path
import pikepdf
from pypdf import PdfWriter
from pypdf.generic import read_object,IndirectObject
from asn1crypto import core,cms,tsp
from cryptography import x509
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding

d=Path(sys.argv[1])
ssl=os.environ.get('MOKREW_TEST_OPENSSL', 'openssl')
load=lambda key:json.loads((d/(key+'.json')).read_text())
sha=lambda b:hashlib.sha256(b).hexdigest()
result={}
def loadbytes(file,digest):
    raw=(d/file).read_bytes()
    assert sha(raw)==digest,file
    return raw
def pdf(file,digest):
    b=loadbytes(file+'.pdf',digest)
    pw='synthetic-protected-edit-owner' if file.startswith('F032') else ''
    return pikepdf.open(io.BytesIO(b),password=pw,attempt_recovery=False,inherit_page_attributes=False)
def covered(raw,s):
    a,b,c,e=map(int,s['/ByteRange'])
    assert a==0 and b>0 and c>b and c+e<=len(raw)
    return raw[:b]+raw[c:c+e]
def token(der,data=None):
    content=cms.ContentInfo.load(der)
    info=tsp.TSTInfo.load(content['content']['encap_content_info']['content'].contents)
    imprint=info['message_imprint']
    if data is not None:
        algorithm=imprint['hash_algorithm']['algorithm'].native
        assert hashlib.new(algorithm,data).digest()==imprint['hashed_message'].native
    return info['gen_time'].native.isoformat()
def verify(raw,s,id):
    envelope=bytes(s.Contents)
    data=covered(raw,s)
    kind=str(s.SubFilter)
    if kind=='/adbe.x509.rsa_sha1':
        key=x509.load_der_x509_certificate(bytes(s.Cert[0])).public_key()
        # The legacy subfilter name is not authoritative. Read the signed DigestInfo.
        from asn1crypto.algos import DigestInfo
        signature=core.OctetString.load(envelope).native
        algorithm=DigestInfo.load(key.recover_data_from_signature(signature,padding.PKCS1v15(),None))['digest_algorithm']['algorithm'].native
        assert algorithm=='sha256'
        key.verify(signature,data,padding.PKCS1v15(),hashes.SHA256())
    else:
        der=cms.ContentInfo.load(envelope).dump()
        args=[ssl,'cms','-verify','-binary','-noverify','-inform','DER','-out',os.devnull]
        if kind=='/ETSI.RFC3161':
            token(envelope,data)
        else:
            name=d/(id+'-covered.bin')
            name.write_bytes(data)
            args+=['-content',str(name)]
        subprocess.run(args,input=der,check=True,capture_output=True)
    return {'ref':s.objgen,'bytes':len(data),'kind':kind,'content':sha(data)}
for path in sorted(d.glob('F*.json')):
    key=path.stem
    record=load(key)
    checks=[]
    for suffix,phase in [('', 'input'),('-out','output')]:
        with pdf(key+suffix,record[phase]) as doc:
            obj=lambda n:doc.get_object(n,0)
            if key=='F182':
                assert str(obj(9).V)=='/IgnoredCurrent' and str(obj(9).DV)=='/IgnoredDefault'
                assert str(obj(9).A.S)=='/ResetForm'
                assert str(obj(8).V)==('Desk 08' if suffix else 'Desk 14')
            if key=='F032':
                assert str(obj(9).V)==('R' if suffix else 'P')
                assert str(obj(9).AA.C.JS)=='event.value = event.value;'
                assert obj(22).Lock.objgen==(23,0) and obj(23).P==2
                assert list(map(str,obj(23).Fields))==['inspection.memo','station']
            if key=='F073':
                assert obj(9).DV.objgen==(8,0) and '/V' not in obj(9)
                assert str(obj(10).V)==('Bay 72' if suffix else 'Desk 08')
            if key=='F037':
                assert str(obj(11).LockDocument)=='/false'
                assert str(obj(7).V)==('APR-117' if suffix else 'APR-042')
            if key=='F072':
                assert list(map(str,obj(17).Reference[0].TransformParams.Fields))==['Release.Seal','Release.Account']
            if key=='F156':assert obj(6).Kids[0].objgen==(13,0) and obj(13).Parent.objgen==(6,0)
            if key=='F199':
                raw=loadbytes(key+suffix+'.pdf',record[phase])
                for ref in [*obj(10).Reference,*obj(11).Reference]:
                    at,length=map(int,ref.DigestLocation)
                    assert bytes.fromhex(raw[at+1:at+length-1].decode())==bytes(ref.DigestValue)
            if key=='F008':
                assert obj(18).TS.objgen==(17,0)
                assert token(obj(17).read_bytes())
            if key=='F006':
                assert obj(6).V.objgen==(11,0)
                assert str(obj(17).TU)=='D:20261203094315Z'
            if record.get('originalSignatures'):
                assert record['input']==record['output']
                if not suffix:
                    for entry in doc.objects:
                        if isinstance(entry,pikepdf.Dictionary) and '/ByteRange' in entry:
                            checks.append(verify(loadbytes(key+'.pdf',record[phase]),entry,key+'-'+str(entry.objgen[0])))
                    assert len(checks)==sum(r['integrity']=='valid' for r in record['originalSignatures'])
    result[key]={'output':record['output'],'signed':checks}
context=PdfWriter()
def fdf(bytes_):
    assert bytes_.startswith(b'%FDF-')
    def read(n):
        header=str(n).encode()+b' 0 obj\n'
        return read_object(io.BytesIO(bytes_[bytes_.index(header)+len(header):]),context)
    assert read(7).raw_get('/Sig').idnum==9
    obj=read(9)
    return obj,obj.raw_get('/Reference')[0]
origin=load('identity')
raw=loadbytes('identity.fdf',origin['data'])
signature,ref=fdf(raw)
assert ref.raw_get('/Data').idnum==7 and str(ref['/TransformMethod'])=='/Identity'
assert bytes(signature.raw_get('/Contents').original_bytes).startswith(loadbytes('identity.cms',origin['cms']))
assert covered(raw,signature)==(d/'identity-covered.bin').read_bytes()
subprocess.run([ssl,'cms','-verify','-binary','-inform','DER','-in',str(d/'identity.cms'),'-content',
    str(d/'identity-covered.bin'),'-CAfile',str(d/'test-root.pem'),'-purpose','any','-out',os.devnull],capture_output=True,check=True)
with pdf('exchange-out',origin['output']) as doc:
    q=next(f for f in doc.Root.AcroForm.Fields if str(f.T)=='quantity')
    assert str(q.V)=='7'
result['identity']={'cms':origin['cms'],'output':origin['output']}
for path in sorted(d.glob('S15-*.json')):
    key=path.stem
    record=load(key)
    cases={}
    for c in record['cases']:
        label=c['label']
        stem=key+'-'+label
        if 'pdf' in record:
            raw=loadbytes(stem+'.fdf',c['sha'])
            _,r=fdf(raw)
            k='/'+record['key']
            if label in ('absent','omit','default'):assert k not in r,(key,label)
            else:assert k in r
            if label=='location':
                start,length=r['/DigestLocation']
                assert bytes.fromhex(raw[start+1:start+length-1].decode())==r['/DigestValue'].original_bytes
        else:
            with pdf(stem,c['sha']) as doc:
                assert len(doc.pages)>0
                if key=='S15-148' and label=='wrong-parent':assert doc.get_object(6,0).Kids[0].Parent.objgen!=(6,0)
                if key=='S15-139' and label.endswith('-empty'):
                    assert '/Fields' not in doc.get_object(17,0).Reference[0].TransformParams
                if key=='S15-176' and label.endswith('-empty'):assert '/Fields' not in doc.get_object(12,0)
                if key in ('S15-145','S15-157') and label=='parent':
                    assert doc.get_object(record['owner'],0).Parent.objgen==(108,0)
                    assert '/'+record['key'] in doc.get_object(108,0)
                if key in ('S15-289','S15-290') and label=='conflict':
                    item=doc.get_object(record['owner'],0)
                    assert '/TS' in item and '/TU' in item
        cases[label]=c['sha']
    if 'pdf' in record:
        with pdf(key+'-pdf',record['pdf']) as doc:assert str(doc.get_object(10,0).Reference[0].TransformMethod)=='/Identity'
    result[key]=cases
assert len(result)==35
(d/'independent.json').write_text(json.dumps(result,indent=2))
print(len(result),'groups and',sum(len(x) for k,x in result.items() if k.startswith('S15-')),'controls')
