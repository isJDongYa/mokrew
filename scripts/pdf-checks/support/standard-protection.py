# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent check of the encrypted test fixtures, including the physical (still locked) dictionaries."""
import io,json,sys,hashlib,re
from pathlib import Path
import pikepdf
from pypdf import PdfWriter
# References stay symbolic. The object reader requires a PDF context.
context=PdfWriter()
from pypdf.generic import read_object,NameObject,IndirectObject,ArrayObject,DictionaryObject,TextStringObject,ByteStringObject,BooleanObject
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from pyhanko.sign.general import load_cert_from_pemder
from pyhanko.sign.validation import validate_pdf_signature
from pyhanko_certvalidator import ValidationContext

d,certificates=map(Path,sys.argv[1:3])
load=lambda stem:json.loads((d/(stem+'.json')).read_text())
sha=lambda b:hashlib.sha256(b).hexdigest()
passwords=dict(F011='synthetic-v001-v002-increment-owner',F210='synthetic-storage-atlas-owner',
    F161='synthetic-survey-owner-96',F211='synthetic-storage-atlas-owner',F032='synthetic-protected-edit-owner',
    F101='fixture-reorder-owner',F190='synthetic-v002-signed-mac-owner')
result={}
def digest(value):
    if isinstance(value,NameObject):return {'kind':'name','value':str(value)[1:]}
    if isinstance(value,IndirectObject):return {'kind':'ref','objectNumber':value.idnum,'generationNumber':value.generation}
    if isinstance(value,ArrayObject):return [digest(v) for v in value]
    if isinstance(value,DictionaryObject):return {'kind':'dict','entries':{k[1:]:digest(v) for k,v in value.items()}}
    if isinstance(value,(TextStringObject,ByteStringObject)):
        b=value.original_bytes
        return {'length':len(b),'sha':sha(b)}
    if isinstance(value,BooleanObject):return value.value
    return int(value)

def at(b,n,offset):
    match=re.match(rb'(\d+)\s+0\s+obj\s*',b[offset:])
    assert match and int(match[1])==n
    return digest(read_object(io.BytesIO(b[offset+match.end():]),context))
def pages(reader):
    ids=reader.root['/Pages']['/Kids']
    return [ids.raw_get(i).idnum for i in range(len(ids))]
def case(stem,ref):
    raw=(d/(stem+'.pdf')).read_bytes()
    assert sha(raw)==ref
    return raw

for path in sorted(d.glob('F*.json')):
    stem=path.stem
    record=load(stem)
    result[stem]={}
    for suffix,key in [('', 'input'),('-out','output')]:
        raw=case(stem+suffix,record[key])
        obj=at(raw,record['encryption']['objectNumber'],record['span']['startOffset'])
        assert obj['entries']==record['entries'],stem
        legacy=stem in ('F101','F204')
        if stem in ('F210','F101','F161','F032'):
            with pikepdf.open(io.BytesIO(raw),password=passwords[stem],attempt_recovery=False) as doc:
                assert doc.owner_password_matched
                if suffix and not legacy:assert str(doc.docinfo.Title)=='Assessed '+stem
                order=[p.obj.objgen[0] for p in doc.pages]
                assert order==(record['pages'][::-1] if suffix and legacy else record['pages'])
                result[stem][key]={'pages':order,'parser':'pikepdf','sha':sha(raw)}
        else:
            reader=PdfFileReader(io.BytesIO(raw))
            if stem in passwords:
                status=reader.decrypt(passwords[stem])
            else:
                status=reader.decrypt_pubkey(SimpleEnvelopeKeyDecrypter.load_pkcs12(certificates/'alina.p12', b'synthetic-only-85'))
            assert status.status.name in ('USER','OWNER')
            if stem in ('F011','F190','F191','F211'):assert status.mac_status.name=='SUCCESSFUL'
            if stem=='F190':
                signature=validate_pdf_signature(reader.embedded_signatures[0],signer_validation_context=ValidationContext(
                    trust_roots=[load_cert_from_pemder(certificates/'alina.crt')],allow_fetching=False))
                assert signature.intact and signature.valid and signature.trusted
                assert record['input']==record['output']
            if suffix and not legacy and stem!='F190':
                assert reader.trailer['/Info']['/Title']=='Assessed '+stem
            order=pages(reader)
            assert order==(record['pages'][::-1] if suffix and legacy else record['pages']),(order,record['pages'])
            result[stem][key]={'pages':order,'parser':'pyHanko','sha':sha(raw),'mac':status.mac_status.name,'signature':stem=='F190'}

for path in sorted([*d.glob('S15-*.json'),*d.glob('S21-*.json')]):
    stem=path.stem
    record=load(stem)
    entries={}
    for probe in record['cases']:
        raw=case(probe['tag'],probe['hash'])
        node=at(raw,probe['owner']['objectNumber'],probe['objectOffset']['startOffset'])
        keys=probe['path'].split('/')
        if keys[0]=='AuthCode':
            start=raw.rindex(b'trailer')+len('trailer')
            node=digest(read_object(io.BytesIO(raw[start:].lstrip()),context))
        for k in keys:
            node=node['entries'].get(k)
        assert node==probe.get('actual'),(probe['tag'],k)
        assert probe.get('absent',False)==(node is None)
        if probe.get('expected'):assert probe['issue']['reason']==probe['expected']
        entries[probe['tag']]=sha(raw)
    result[stem]=entries

for stem in ('S05-004','S05-005'):
    record=load(stem)
    result[stem]={}
    for row in record['copies']:
        raw=case(row['stem'],row['hash'])
        for role in ('owner','reader'):
            try:pikepdf.open(io.BytesIO(raw),password='synthetic-'+role+'-34',attempt_recovery=False)
            except pikepdf.PasswordError:pass
            else:raise AssertionError('Old credential still accepted')
            with pikepdf.open(io.BytesIO(raw),password='synthetic-audit-'+role+'-34',attempt_recovery=False) as doc:
                assert bool(doc.owner_password_matched)==(role=='owner')
                assert str(doc.docinfo.Title)==record['edited']
                assert doc.trailer.Encrypt.P==row['permissionWord']==-3116
                assert doc.allow.extract and doc.allow.print_lowres and doc.allow.modify_form
                assert not(doc.allow.modify_other or doc.allow.modify_assembly or doc.allow.print_highres or doc.allow.modify_annotation)
                assert doc.trailer.Encrypt.EncryptMetadata==row['encryptMetadata']
                packet=doc.Root.Metadata.read_bytes()
                assert sha(packet)==row['metadata']
                assert (packet in raw)==(not row['encryptMetadata'])
                assert [sha(p.Contents.read_bytes()) for p in doc.pages]==record['expected']
                assert all(p.Contents.read_raw_bytes() not in raw for p in doc.pages)
        result[stem][row['stem']]=sha(raw)
assert len(result)==60
(d/'independent.json').write_text(json.dumps(result,indent=2))
print(len(result),'checks and',sum(len(v) for k,v in result.items() if k[:3] in ('S15','S21')),'field controls')
