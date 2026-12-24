# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
import hashlib
import io
import json
import re
import sys
from pathlib import Path
import pikepdf
from pypdf import PdfWriter
from pypdf.generic import read_object
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter

d,certs = map(Path,sys.argv[1:3])
def digest(b):
    return hashlib.sha256(b).hexdigest()
def load(name):
    return json.loads((d/(name+'.json')).read_text())
def read(name,expected):
    data = (d/(name+'.pdf')).read_bytes()
    assert expected==digest(data)
    return data
def password(data):
    doc = pikepdf.open(io.BytesIO(data),password='synthetic-protected-edit-owner',attempt_recovery=False)
    assert doc.owner_password_matched
    return doc

report = {}
for id in ['F034','F032','F132']:
    row=load(id)
    for suffix,key in [('', 'input'),('-out','output')]:
        tag = id+suffix
        data = read(tag,row[key])
        if id=='F132':
            pdf = PdfFileReader(io.BytesIO(data),strict=True)
            status = pdf.decrypt_pubkey(SimpleEnvelopeKeyDecrypter.load_pkcs12(certs/'alina.p12',b'synthetic-only-85'))
            assert status.status.name in ['USER','OWNER']
            if suffix:
                assert pdf.trailer['/Info']['/Title']=='Assessed F132'
            report[tag]=status.status.name
        else:
            with password(data) as pdf:
                if id=='F034':
                    req=pdf.Root.Requirements[0]
                    assert req.Penalty==(50 if suffix else 30)
                    assert req.Encrypt.objgen==pdf.trailer.Encrypt.objgen==(51,0)
                    assert str(req.Type)=='/Requirement' and str(req.S)=='/Encryption'
                    assert str(req.V)=='/2.0' and str(req.RH[0].S)=='/NoOp'
                else:
                    r=pdf.get_object(12,0).AP.R
                    assert r.AM.objgen==(45,0) and r.Off.objgen==(46,0)
                    assert str(pdf.docinfo.Trapped)=='/False'
                    if suffix:
                        assert str(pdf.docinfo.Title)=='Assessed F032'
                report[tag]=len(pdf.pages)

for key in ['Encrypt','V','RH','Type','S','Penalty','R']:
    for case in load('appearance' if key=='R' else 'req-'+key)['cases']:
        tag=case['tag']
        with password(read(tag,case['hash'])) as pdf:
            obj=pdf.get_object(12,0).AP if key=='R' else pdf.Root.Requirements[0]
            value=obj.get('/'+key)
            if tag.endswith('-omitted'):
                assert value is None
            elif tag.endswith('-type'):
                assert value is False
            elif tag.endswith('-value'):
                assert str(value)=='/Invalid'
            elif tag.endswith('-dictionary'):
                if key=='RH':
                    assert str(value.S)=='/NoOp'
                else:
                    assert value.ADBE.ExtensionLevel==3
            elif tag.endswith('-stream'):
                assert value.objgen==(45,0) and str(value.Subtype)=='/Form'
            elif tag.endswith(('-no-filter','-no-handler')):
                assert len(value)==0
            else:
                assert value=={'negative':-1,'large':101,'lower':0,'upper':100}[tag.split('-')[-1]]
            report[tag]=case['hash']
context=PdfWriter()
for key in ['Type','Name']:
    doc=load('crypt-'+key)
    start=doc['before']['source']['objectSpan']['startOffset']
    def physical(data):
        obj=data[start:].split(b'stream',1)[0]
        m=re.match(rb'6\s+0\s+obj\s*',obj)
        assert m
        return read_object(io.BytesIO(obj[m.end():]),context)['/DecodeParms']
    for suffix in ['', '-out']:
        value=physical((d/('F132'+suffix+'.pdf')).read_bytes())
        assert str(value['/Type'])=='/CryptFilterDecodeParms' and str(value['/Name'])=='/Identity'
    for case in doc['cases']:
        tag=case['tag']
        value=physical(read(tag,case['hash'])).get('/'+key)
        assert str(value)=={'omit':'None','type':'12','value':'/Unknown'}[tag.split('-')[-1]]
        report[tag]=case['hash']
(d/'checked-protected.json').write_text(json.dumps(report,indent=2))
print('verified',len(report))
