# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent checks for native trailer revisions and the supplied sidecar."""
from pathlib import Path
import json,sys,hashlib,re,struct,zlib
import pikepdf
from pyhanko.pdf_utils.reader import PdfFileReader
d=Path(sys.argv[1])
sha=lambda b:hashlib.sha256(b).hexdigest()
seeds={'F011':'v001-v002-increment','F211':'storage-atlas','F032':'protected-edit'}
def check_primary(stem,path,edited,record):
    k=stem.split('-')[0]
    password='synthetic-'+seeds[k]+'-owner' if k in seeds else ''
    data=path.read_bytes()
    sample=record['after' if edited else 'before']
    expected=sample['trailer']
    with pikepdf.open(path,attempt_recovery=False,password=password,inherit_page_attributes=False) as doc:
        t=doc.trailer
        assert doc.Root.Type=='/Catalog' and len(doc.pages)==sample['pages']
        assert doc.Root.objgen==(expected['Root']['objectNumber'],expected['Root']['generationNumber'])
        assert t.Size==expected['Size'] and t.get('/Prev')==expected.get('Prev')
        assert ('/ID' in t)==('ID' in expected)
        if '/ID' in t:
            ids=[bytes(item) for item in t.ID]
            assert len(ids)==2 and all(len(item)>=16 for item in ids)
            if type(expected['ID'])==list:
                assert ids==[x.encode('latin1') for x in expected['ID']]
            if password:
                start=int(re.findall(rb'startxref\s+(\d+)',data)[-1])
                raw=re.search(rb'/ID\s*\[\s*<([a-fA-F0-9]+)>\s*<([a-fA-F0-9]+)>\s*\]',data[start:])
                assert raw and [bytes.fromhex(v.decode()) for v in raw.groups()]==ids
                assert not t.ID.is_indirect and all(not item.is_indirect for item in t.ID)
        if edited:
            assert str(t.Info.Title)=='New revision '+stem
            assert t.Info.is_indirect and b'%%EOF' in data[t.Prev:]
            if stem.endswith('-direct') and not password:
                assert str(t.Info.Author)=='Retained Author'
            if '/PieceInfo' in doc.Root and float(doc.pdf_version)>=1.4:
                assert str(t.Info.ModDate)==sample['info']['ModDate']
        if not edited and stem.endswith('-direct') and not password:
            assert not t.Info.is_indirect
        if password:
            assert doc.is_encrypted and doc.owner_password_matched
            assert t.Encrypt.R==6 and t.Encrypt.V==5
            assert t.Encrypt.is_indirect==(stem!='F032-direct')
            assert ('/AuthCode' in t)==(k!='F032')
            if edited:
                assert ('New revision '+stem).encode() not in data
        if stem=='F233':
            slot=doc.get_xref_table()[(12,0)]
            assert (slot.type,slot.obj_stream_number,slot.obj_stream_index)==(2,25,1)
            if not edited:
                assert data[t.XRefStm:].startswith(b'26 0 obj')
        if stem=='F205':
            if edited:
                assert '/DocChecksum' not in t and '/AdditionalStreams' not in t
            else:
                start=data.index(b'trailer',sample['sections'][0]['offset'])
                assert str(t.DocChecksum)[1:].lower()==hashlib.md5(data[:start]).hexdigest()
                arr=t.AdditionalStreams
                assert not arr.is_indirect and len(arr)==2 and not arr[0].is_indirect
                assert str(arr[0])=='/application/vnd.oasis.opendocument.text' and arr[1].objgen==(1,0)
            raw=doc.get_object(1,0).read_raw_bytes()
            assert sha(raw)==json.loads((d/'S11-033.json').read_text())['hash']
        if stem.endswith('-context-preserved'):
            key='/AdditionalStreams' if '115' in stem else '/DocChecksum'
            assert (key in t)==(not edited)
        warnings=doc.get_warnings()
        assert not warnings,(stem,warnings[:1])
        result={'count':len(doc.pages),'size':int(t.Size),'sha256':sha(data)}
    if k in ('F011','F211'):
        with path.open('rb') as f:
            r=PdfFileReader(f)
            check=r.decrypt(password)
            assert check.status.name=='OWNER' and check.mac_status.name=='SUCCESSFUL'
            result['integrity']=check.mac_status.name
    return result

def check_external(stem,source,output):
    # External file names in the document never determine what this verifier opens.
    side='offset-table' if stem=='F179' else stem.removeprefix('external-')
    packed=(d/(side+'.bin')).read_bytes()
    binary=packed if side=='raw' else zlib.decompress(packed)
    rows=[]
    prev=bytes(7)
    if side not in ('raw','nopredictor'):
        assert len(binary)==48
        for start in range(0,len(binary),8):
            assert binary[start]==2
            prev=bytes((a+b)%256 for a,b in zip(binary[start+1:start+8],prev))
            rows.append(prev)
    else:
        assert len(binary)==42
        rows=[binary[n:n+7] for n in range(0,42,7)]
    actual=[struct.unpack('>BIH',row) for row in rows]
    assert actual[0]==(0,0,65535)
    for i,(flag,at,gen) in enumerate(actual[1:],1):
        assert flag==1 and gen==0 and source[at:].startswith((str(i)+' 0 obj').encode())
    at=actual[-1][1]
    assert b'/Type /XRef' in source[at:] and b'/Size 6' in source[at:]
    assert b'offset-table.bin' in source[at:] or b'offset-table.bin'.hex().encode() in source[at:]
    assert (b'/FFilter' in source[at:])==(side!='raw')
    assert (b'/FDecodeParms' in source[at:])==(side not in ('raw','nopredictor'))
    assert (b'/Filespec' in source[at:])==(side=='filespec')
    delta=output[len(source):]
    assert ('/Prev '+str(at)).encode() in delta and ('New revision '+stem).encode() in delta
    assert b'/Info 6 0 R' in delta
    start=int(re.findall(rb'startxref\s+(\d+)',output)[-1])
    assert output[start:].startswith(b'xref')
    info=int(re.search(rb'6 1\s+(\d+) 00000 n',output[start:]).group(1))
    assert output[info:].startswith(b'6 0 obj')
    return {'rows':actual,'latest':start,'info':info,'companion':sha(packed),'output':sha(output)}

results={}
for changed in sorted(d.glob('*-edited.pdf')):
    stem=changed.name[:-len('-edited.pdf')]
    path=d/(stem+'.pdf')
    source=path.read_bytes()
    output=changed.read_bytes()
    record=json.loads((d/(stem+'.json')).read_text())
    assert record['history'] and record['original']==sha(source) and record['output']==sha(output)
    assert output.startswith(source) and source!=output
    if stem=='F179' or stem.startswith('external-'):
        results[stem]=check_external(stem,source,output)
    else:
        results[stem]=[check_primary(stem,path,False,record),check_primary(stem,changed,True,record)]
with pikepdf.open(d/'F005.pdf',attempt_recovery=False) as signed:
    assert len(signed.trailer.ID)==2 and signed.trailer.Info.objgen==(2359,0)
    assert not signed.get_warnings()
assert len(results)==37
(d/'independent.json').write_text(json.dumps(results,indent=2))
print('Independent cold reopen and sidecar proofs',len(results))
