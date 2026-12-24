# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify the encrypted files and new revision with two independent parsers."""
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import sys

import pikepdf as pdf
from pyhanko.pdf_utils.reader import PdfFileReader

folder = Path(sys.argv[1])
evidence = {}
def load(name):
    return json.loads((folder / (name+'.json')).read_text())
def check(v, target):
    if isinstance(target, dict):
        kind = target['kind']
        if kind == 'name':
            assert isinstance(v, pdf.Name) and str(v) == '/' + target['value']
        elif kind == 'ref':
            assert v.is_indirect and tuple(v.objgen) == (target['objectNumber'], target['generationNumber'])
        elif kind == 'dict':
            assert isinstance(v,pdf.Dictionary) and not v.is_indirect
            items(v,target['entries'])
        else:
            raise AssertionError(kind)
    elif isinstance(target, list):
        assert isinstance(v,pdf.Array) and not v.is_indirect and len(v)==len(target)
        for elem, expected in zip(v, target):
            check(elem, expected)
    elif isinstance(target,str):
        assert isinstance(v,pdf.String) and bytes(v)==target.encode('latin-1'),(v,target)
    else:
        assert type(v) is type(target) and v==target,(v,target)
def items(owner,entries):
    assert set(owner.keys())=={'/'+key for key in entries}
    for key, expected in entries.items():
        check(owner['/'+key],expected)
def verify(name, expected, control=None):
    data=(folder/(name+'.pdf')).read_bytes()
    assert sha256(data).hexdigest()==expected
    doc_id=name[:4]
    protected=doc_id=='F011'
    password='synthetic-v001-v002-increment-owner' if protected else 'synthetic-protected-edit-owner'
    reader=PdfFileReader(BytesIO(data),strict=True)
    auth=reader.decrypt(password)
    assert auth.status.name=='OWNER'
    if protected:
        assert auth.mac_status.name=='SUCCESSFUL'
    with pdf.open(BytesIO(data),password=password,attempt_recovery=False,inherit_page_attributes=False) as doc:
        assert doc.owner_password_matched
        if control:
            node=doc.get_object(control['owner'],0)
            items(node,control['entries'])
        else:
            if name.endswith('-out'):
                assert str(doc.docinfo.Title)=='Assessed '+doc_id
                assert data.startswith((folder/(doc_id+'.pdf')).read_bytes())
            if protected:
                parts=doc.Root.DPartRoot
                assert [str(n) for n in parts.NodeNameList]==['/Packet','/Desk']
                children=parts.DPartRootNode.DParts[0]
                assert [e.objgen for e in children]==[(5,0),(6,0)]
                assert children[1].Start.objgen==doc.pages[1].obj.objgen==(7,0)
                assert doc.Root.Extensions.ISO_[0].ExtensionLevel==32004
            else:
                assert doc.docinfo.Trapped==pdf.Name('/False')
    evidence[name]={'sha256':expected, 'owner':True, 'mac':auth.mac_status.name,
        'revisions':reader.xrefs.total_revisions}
for doc_id in ('F011','F032'):
    data=load(doc_id)
    assert data['undo'] and data['redo']
    verify(doc_id,data['input'])
    verify(doc_id+'-out',data['output'])
for path in sorted(folder.glob('part-*.json')):
    for record in load(path.stem)['cases']:
        verify(record['tag'],record['hash'],record)
(folder/'authenticated.json').write_text(json.dumps(evidence,indent=2)+'\n')
print('verified',len(evidence),'MAC',sum(e['mac']=='SUCCESSFUL' for e in evidence.values()))
