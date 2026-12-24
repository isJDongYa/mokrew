# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Derive PK-11 relationship variants from the four verified, private package copies."""
from json import dumps
from pathlib import Path
from posixpath import dirname, basename, join, normpath, relpath
from sys import argv
from zipfile import ZipFile, ZIP_DEFLATED, ZipInfo

from lxml import etree as xml

output=Path(argv[1])
root='_rels/.rels'
rel='http://schemas.openxmlformats.org/package/2006/relationships'
opc=rel+'/metadata/thumbnail'
strict='http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/thumbnail'

def read(file):
    with ZipFile(file) as package:
        return {name:package.read(name) for name in package.namelist() if not name.endswith('/')}

def relationships(part):
    return join(dirname(part),'_rels',basename(part)+'.rels')

def links(parts,part):
    return [node for node in xml.fromstring(parts[relationships(part)]) if node.get('Type') in (opc,strict)]

def slide(parts):
    ref=next(r for r in xml.fromstring(parts[root]) if r.get('Type').endswith('/officeDocument'))
    presentation=ref.get('Target').lstrip('/')
    active=xml.fromstring(parts[presentation]).find('{*}sldIdLst')[0]
    target=next(v for k,v in active.attrib.items() if k.endswith('}id'))
    link=next(node for node in xml.fromstring(parts[relationships(presentation)]) if node.get('Id')==target)
    return normpath(join(dirname(presentation),link.get('Target'))).lstrip('/')

def write(name,data):
    path=output/(name+'.pptx')
    with ZipFile(path,'w',compression=ZIP_DEFLATED) as package:
        for part,content in data.items():
            package.writestr(ZipInfo(part),content,compress_type=ZIP_DEFLATED)
    return path

def plan(tag):
    original=read(output/(tag+'.pptx'))
    plan=[dict(tag=tag,base=tag)]
    if tag not in ('P022','P171'):
        return plan
    slide_path=slide(original)
    owner=relationships(slide_path)
    thumbnail=links(original,'')[0]
    image=thumbnail.get('Target').lstrip('/')
    role=thumbnail.get('Type')
    root_id=thumbnail.get('Id')
    for suffix,error in [('root-part',None),('part-only',None),('orphan',None),('duplicate','thumbnail-duplicate'),
                         ('external','thumbnail-external'),('missing','missing-target'),('wrong-type','thumbnail-type'),
                         ('wrong-bytes','thumbnail-signature'),('outgoing','thumbnail-outgoing')]:
        data=original.copy()
        doc=xml.fromstring(data[root])
        ref=next(node for node in doc if node.get('Id')==root_id)
        if suffix in ('root-part','part-only'):
            page=xml.fromstring(data[owner])
            xml.SubElement(page,'{'+rel+'}Relationship',Id='thumbnailOfThisSlide',Type=role,Target=relpath(image,dirname(slide_path)))
            data[owner]=xml.tostring(page)
        if suffix in ('part-only','orphan'):
            doc.remove(ref)
        if suffix=='duplicate':
            xml.SubElement(doc,'{'+rel+'}Relationship',Id='secondRootPreview',Type=role,Target='/'+image)
        if suffix=='external':
            ref.set('Target','https://example.invalid/never-fetched.jpg')
            ref.set('TargetMode','External')
        if suffix=='missing':
            ref.set('Target','/docProps/nonexistent-preview.png')
        if suffix=='wrong-type':
            ref.set('Target','/docProps/core.xml')
        if suffix=='wrong-bytes':
            data[image]=b'not-an-image'
        if suffix=='outgoing':
            new=xml.Element('{'+rel+'}Relationships',nsmap={None:rel})
            xml.SubElement(new,'{'+rel+'}Relationship',Id='rData',Type=role.rsplit('/metadata/',1)[0]+'/metadata/core-properties',
                           Target='/docProps/core.xml')
            data[relationships(image)]=xml.tostring(new)
        data[root]=xml.tostring(doc)
        name=tag+'-'+suffix
        write(name,data)
        plan.append(dict(tag=name,base=tag,error=error))
    return plan


cases=[record for tag in argv[2:] for record in plan(tag)]
assert len(cases)==22
assert sum(bool(row.get('error')) for row in cases)==12
(output/'plan.json').write_text(dumps(cases))
