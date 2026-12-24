# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Reopen each saved PDF and read raw objects with page inheritance disabled."""
from pathlib import Path
import hashlib,json,sys
import pikepdf as pdf
from pypdf import PdfReader
from pypdf.generic import IndirectObject
d=Path(sys.argv[1])
load=lambda f:json.loads(f.read_text())
sha=lambda f:hashlib.sha256(f.read_bytes()).hexdigest()
def read(path):
    return pdf.open(path,attempt_recovery=False,inherit_page_attributes=False)
def compare(value,expected):
    if isinstance(expected,dict):
        if expected['kind']=='ref':
            assert value.objgen==(expected['objectNumber'],expected['generationNumber'])
        elif expected['kind']=='name':
            assert isinstance(value,pdf.Name) and str(value)=='/'+expected['value']
        else:
            assert expected['kind']=='dict' and isinstance(value,pdf.Dictionary)
            assert set(value.keys())=={'/'+k for k in expected['entries']}
            for k,v in expected['entries'].items():
                compare(value['/'+k],v)
    elif isinstance(expected,list):
        assert len(value)==len(expected)
        for v,u in zip(value,expected):
            compare(v,u)
    elif isinstance(expected,str):
        assert isinstance(value,pdf.String) and bytes(value)==expected.encode('latin1')
    else:
        assert value==expected,(value,expected)
def raw_item(f,n):
    reader=PdfReader(f,strict=True)
    return reader.get_object(IndirectObject(n,0,reader))
reports={}
for spec in sorted(d.glob('S1*.json')):
    item=load(spec)
    name=spec.stem
    stem=item['file']
    data=load(d/(stem+'.json'))
    original=d/(stem+'.pdf')
    source=d/(stem+('-corrected' if stem=='F145' else '')+'.pdf')
    changed=d/(stem+'-out.pdf')
    assert sha(original)==data['original'] and sha(source)==data['input']
    assert sha(changed)==data['output'] and changed.read_bytes().startswith(source.read_bytes())
    owner=item['owner']
    field='/'+item['key']
    for path in dict.fromkeys([original,source,changed]):
        with read(path) as doc:
            entry=doc.get_object(owner,0)
            compare(entry[field],item['declared'])
            assert len(doc.pages)==data['pages']
            if path==changed:assert str(doc.trailer.Info.Title)=='Page scopes '+stem
            if stem=='F145':
                assert doc.get_object(26,0).P.objgen==((3,0) if path==original else (4,0))
            if field=='/AF':
                pairs=[[spec.objgen[0],str(spec.AFRelationship)[1:]] for spec in entry.AF]
                assert pairs==item['evidence']['relations']
                assert all(spec.Type=='/Filespec' and spec.EF is not None for spec in entry.AF)
            elif field=='/B':
                assert all(x.P.objgen==(owner,0) for x in entry.B)
            elif field=='/Annots':
                assert all(x.P.objgen==(owner,0) for x in entry.Annots)
            elif field=='/PieceInfo':
                assert str(entry.LastModified)==item['evidence']['date']
            elif field=='/StructParents':
                tree=doc.Root.StructTreeRoot.ParentTree.Nums
                k=list(tree).index(entry.StructParents)
                assert tree[k+1][0].Pg.objgen==(owner,0)
                assert b'MCID' in entry.Contents.read_bytes()
            elif field=='/TemplateInstantiated':
                names=doc.Root.Names.Templates.Names
                assert str(entry.TemplateInstantiated)=='/'+str(names[0])
                assert names[1].Type=='/Template' and '/Parent' not in names[1] and '/B' not in names[1]
            assert not doc.get_warnings()
    controls={}
    for case in item['cases']:
        label=case['label']
        path=d/(name+'-'+label+'.pdf')
        assert sha(path)==case['hash']
        with read(path) as doc:
            entry=doc.get_object(owner,0)
            if field=='/Parent' or label=='omit':
                obj=raw_item(path,owner)
                if label=='omit':assert field not in obj
                elif label=='wrong-owner':assert obj.raw_get(field).idnum==1
                elif label=='direct':assert obj[field]=={}
                elif label=='type':assert obj[field].value is False
            if label=='shadow':
                assert field in doc.get_object(3,0) and field in entry
            if label=='missing-date':assert '/LastModified' not in entry
            if label=='invalid-date':assert str(entry.LastModified)=='D:20260230'
            if label=='missing':assert field not in entry
            if label.startswith('extension-'):
                assert doc.Root.Extensions.ADBE.ExtensionLevel==3 and str(entry.Tabs)=='/'+label[-1]
            if label.startswith('supported-'):assert str(entry.Tabs)=='/'+label[-1]
            if label=='claim':assert b'pdfaid:part="3"' in doc.Root.Metadata.read_bytes()
            if label=='earlier':assert b'pdfaid:part="2"' in doc.Root.Metadata.read_bytes()
            if label=='wrong-page':assert entry.StructParents==1
            if label=='retired':assert doc.pdf_version=='1.3'
            if label=='template-B':assert '/B' in doc.get_object(10,0)
            if label=='template-Parent':assert '/Parent' in doc.get_object(10,0)
            if label=='negative':assert entry.Rotate==-90
            controls[label]=case['hash']
    reports[name]={'field':field,'owner':owner,'saved':sha(changed),'cases':controls}
for stem,mode,version in [('F003','W','2.0'),('F178','R','1.5')]:
    with read(d/('S11-092-order-'+stem+'.pdf')) as doc:
        assert str(doc.Root.Version)=='/'+version and str(doc.pages[0].obj.Tabs)=='/'+mode
assert len(reports)==16
(d/'independent.json').write_text(json.dumps(reports,indent=2))
print(len(reports),'field paths',sum(len(v['cases']) for v in reports.values()),'controls')
