#!/usr/bin/env python3
"""Compare local test copies independently of the PPTX runtime. Never edit a package.

Pass the source and the External resave as two arguments. This inspects physical
parts only. A match is not evidence of equal rendering or continued editing.
"""
from collections import Counter
from hashlib import sha256
import json
from pathlib import Path
import posixpath
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def digest(data):
    return sha256(data).hexdigest()


def relation_id(element):
    return next((value for key, value in element.attrib.items() if key.endswith('/relationships}id')), None)


def text_digest(root):
    paragraphs = []
    for paragraph in root.findall('.//{*}p'):
        runs = paragraph.findall('.//{*}t')
        if runs:
            paragraphs.append(''.join(run.text or '' for run in runs))
    return digest('\n'.join(paragraphs).encode())


def creation_ids(page):
    """Preserve both the numeric object association and extension identity."""
    numeric = '{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId'
    drawing = '{http://schemas.microsoft.com/office/drawing/2014/main}creationId'
    return dict(
        page=[node.get('val') for node in page.iter(numeric)],
        drawing=[[shape.get('id'), node.get('id')]
                 for shape in page.findall('.//{*}cNvPr') for node in shape.iter(drawing)],
    )


class Package:
    """Assemble interleaved OPC parts in memory and resolve ASCII case faithfully."""

    def __init__(self, archive):
        self.archive = archive
        self.files = {}
        fragments = {}
        for name in archive.namelist():
            if name.endswith('/'):
                continue
            piece = re.fullmatch(r'(.+)/\[(0|[1-9]\d*)\](\.last)?\.piece', name)
            if piece:
                group = fragments.setdefault(piece[1], {})
                number = int(piece[2])
                if number in group:
                    raise ValueError('Duplicate OPC piece')
                group[number] = (name, bool(piece[3]))
            else:
                self.add(name, [name])
        for name, items in fragments.items():
            if sorted(items) != list(range(len(items))) or [i for i, (_, last) in items.items() if last] != [len(items) - 1]:
                raise ValueError('Incomplete interleaved OPC part')
            self.add(name, [items[i][0] for i in range(len(items))])

    def add(self, name, files):
        if name.lower() in self.files:
            raise ValueError('Duplicate package path')
        self.files[name.lower()] = name, files

    def resolve(self, name):
        return self.files.get(name.lower(), (name, []))[0]

    def read(self, part):
        return b''.join(self.archive.read(name) for name in self.files[part.lower()][1])


def package_census(archive, parts, relations):
    # Retain a minimum loss count even if a relationship or part was renamed.
    # Payload differences with the same extension name need a separate review.
    counts = Counter()
    content = ET.fromstring(archive.read('[Content_Types].xml'))
    defaults = {e.get('Extension').lower(): e.get('ContentType') for e in content.findall('{*}Default')}
    overrides = {archive.resolve(e.get('PartName').lstrip('/')): e.get('ContentType') for e in content.findall('{*}Override')}
    no_type = []
    types = Counter()
    bindings = Counter()
    dangling = []
    for part in sorted(parts):
        if part != '[Content_Types].xml':
            mime = overrides.get(part, defaults.get(part.rsplit('.', 1)[-1].lower()))
            if mime:
                types[mime] += 1
            else:
                no_type.append(part)
        if not part.endswith('.xml') or part.startswith('docProps/'):
            continue
        xml = ET.fromstring(archive.read(part))
        for element in xml.iter():
            for attr, value in element.attrib.items():
                if not value or '/relationships}' not in attr:
                    continue
                if (part, value) in relations:
                    kind, _ = relations[part, value]
                    bindings[kind] += 1
                else:
                    dangling.append([part, attr.rsplit('}', 1)[-1], value])
        for ext in xml.findall('.//{*}ext'):
            uri = ext.get('uri')
            if uri:
                for child in ext:
                    counts[uri + ' ' + child.tag] += 1
    return dict(extensions=counts, contentTypes=types, missingTypes=no_type,
                unmatchedOverrides=sorted(set(overrides) - parts), references=bindings, danglingIds=dangling)


def inspect_parts(path):
    with ZipFile(path) as source:
        archive = Package(source)
        parts = {name for name, files in archive.files.values()}
        relations = {}
        missing = []
        external = []
        kinds = Counter()
        for part in sorted(parts):
            if not part.endswith('.rels'):
                continue
            owner = '' if part == '_rels/.rels' else part.replace('/_rels/', '/')[:-5]
            owner = archive.resolve(owner)
            for rel in ET.fromstring(archive.read(part)):
                name = rel.get('Type').rsplit('/', 1)[-1]
                key = rel.get('Id')
                if (owner, key) in relations:
                    raise ValueError(f'Duplicate relationship {owner} {key}')
                target = rel.get('Target', '')
                if rel.get('TargetMode') == 'External':
                    if not target:
                        missing.append([owner, key, 'empty external target'])
                    external.append([name, digest(target.encode())])
                else:
                    target = posixpath.normpath(posixpath.join(posixpath.dirname(owner), target)).lstrip('/')
                    target = archive.resolve(target)
                    if target not in parts:
                        missing.append([owner, key, target])
                relations[owner, key] = name, target
                kinds[name] += 1

        def destinations(owner, kind):
            return [target for (path, _), (name, target) in relations.items() if owner == path and name == kind]

        [main] = destinations('', 'officeDocument')
        presentation = ET.fromstring(archive.read(main))
        ids = presentation.findall('./{*}sldIdLst/{*}sldId')
        sequence = [(e.get('id'), relations[main, relation_id(e)][1]) for e in ids]
        lookup = {target: key for key, target in sequence}
        slides = []
        for key, part in sequence:
            page = ET.fromstring(archive.read(part))
            notes = [text_digest(ET.fromstring(archive.read(q))) for q in destinations(part, 'notesSlide')]
            counts = Counter(element.tag.rsplit('}', 1)[-1] for element in page.iter())
            slides.append(dict(
                id=key, show=page.get('show', '1') not in ('0', 'false'),
                text=text_digest(page), notes=notes, timing=[counts['cTn'], counts['spTgt']],
                objects=[counts[i] for i in ('sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame')],
                name=page.find('{*}cSld').get('name'),
                commentRefs=[counts['commentRel'], len(destinations(part, 'comments'))],
                math=counts['oMath'], alternate=counts['AlternateContent'],
                creation=creation_ids(page),
            ))
        schemes = [dict(
            name=show.get('name'), id=show.get('id'),
            slides=[lookup[relations[main, relation_id(s)][1]] for s in show.findall('./{*}sldLst/{*}sld')],
        ) for show in presentation.findall('./{*}custShowLst/{*}custShow')]
        sections = [dict(
            name=item.get('name'), id=item.get('id'),
            slides=[s.get('id') for s in item.findall('./{*}sldIdLst/{*}sldId')],
        ) for item in presentation.findall('.//{*}section')]
        linked_assets = {p for name, p in relations.values() if name in (
            'image', 'audio', 'video', 'media', 'font', 'package', 'oleObject', 'model3d', 'caption',
        ) and p in parts}
        assets = {p: digest(archive.read(p)) for p in sorted(parts)
                  if p in linked_assets or p.startswith(('ppt/media/', 'ppt/fonts/', 'ppt/embeddings/'))}
        return dict(
            sha256=digest(Path(path).read_bytes()), files=len(parts), slides=slides, schemes=schemes,
            sections=sections, assets=assets, external=sorted(external), missing=missing, relationships=kinds,
            **package_census(archive, parts, relations),
        )


def compare(a, b):
    changes = {}
    for field in a['slides'][0] if a['slides'] else ():
        pages = [i for i, (s, t) in enumerate(zip(a['slides'], b['slides']), 1) if s[field] != t[field]]
        if pages:
            changes[field] = pages
    available = Counter(b['assets'].values())
    lost = []
    for part, value in a['assets'].items():
        if available[value]:
            available[value] -= 1
        else:
            lost.append(part)
    return dict(
        count=[len(a['slides']), len(b['slides'])], byPage=changes, shows=a['schemes'] == b['schemes'],
        sections=a['sections'] == b['sections'], external=a['external'] == b['external'],
        assetsLost=lost, brokenTargets=b['missing'],
        fewerExtensions=Counter(a['extensions']) - Counter(b['extensions']),
        moreExtensions=Counter(b['extensions']) - Counter(a['extensions']),
        fewerReferences=Counter(a['references']) - Counter(b['references']),
        moreReferences=Counter(b['references']) - Counter(a['references']),
        fewerTypes=Counter(a['contentTypes']) - Counter(b['contentTypes']),
        moreTypes=Counter(b['contentTypes']) - Counter(a['contentTypes']),
    )


if __name__ == '__main__':
    original = inspect_parts(sys.argv[1])
    saved = inspect_parts(sys.argv[2])
    print(json.dumps(dict(source=original, result=saved, compare=compare(original, saved)), ensure_ascii=False, indent=2))
