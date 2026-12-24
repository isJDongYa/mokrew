# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Inspect the saved slide, notes, timing and picture edges without the application reader."""
import hashlib
import json
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZipFile

REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
ROOT = 'ppt/presentation.xml'


def sha(data):
    return hashlib.sha256(data).hexdigest()


class Package:
    def __init__(self, path):
        self.digest = sha(path.read_bytes())
        with ZipFile(path) as source:
            assert source.testzip() is None
            self.parts = {key: source.read(key) for key in source.namelist()}
            assert len(self.parts) == len(source.namelist())
        self.edges = {}
        for name, data in self.parts.items():
            if not name.endswith('.rels'):
                continue
            directory, file = posixpath.split(name)
            folder = posixpath.dirname(directory)
            owner = posixpath.join(folder, file[:-5])
            assert not owner or owner in self.parts, owner
            edges = self.edges[owner] = {}
            for node in ET.fromstring(data):
                key = node.attrib['Id']
                assert key not in edges
                target = node.attrib['Target']
                if node.get('TargetMode') != 'External':
                    target = posixpath.normpath(posixpath.join(folder, target)).lstrip('/')
                    assert target in self.parts, (name, key, target)
                edges[key] = (node.get('Type').split('/')[-1], target)
        self.root = ET.fromstring(self.parts[ROOT])
        slides = self.root.findall('./{*}sldIdLst/{*}sldId')
        self.slides = {v.get('id'): self.lookup(ROOT, v, 'slide') for v in slides}
        assert len(self.slides) == len(set(self.slides.values())) == len(slides)

    def lookup(self, owner, node, kind, attribute='id'):
        rel_type, target = self.edges[owner][node.attrib[REL+attribute]]
        assert rel_type == kind
        return target

    def one(self, owner, kind):
        target, = [path for rel_type, path in self.edges[owner].values() if rel_type == kind]
        return target

    def page(self, number='256'):
        return ET.fromstring(self.parts[self.slides[number]])

    def link(self, number):
        page = self.page(number)
        jump = page.find('.//{*}cNvPr[@id="2"]/{*}hlinkClick')
        assert jump.get('action') == 'ppaction://hlinksldjump'
        return self.lookup(self.slides[number], jump, 'slide')

    def owner(self, number):
        path = self.slides[number]
        slide = self.page(number)
        notes = self.one(path, 'notesSlide')
        assert self.one(notes, 'slide') == path
        note_text = [t.text for t in ET.fromstring(self.parts[notes]).findall('.//{*}t')]
        assert note_text
        ids = [n.get('id') for n in slide.findall('.//{*}cNvPr')]
        assert len(set(ids)) == len(ids)
        targets = [n.get('spid') for n in slide.findall('.//{*}timing//{*}spTgt')]
        assert targets == ['6', '4', '5'] and set(targets).issubset(ids)
        assert self.link(number) == self.slides['257']
        bitmap = self.lookup(path, slide.find('.//{*}pic//{*}blip'), 'image', 'embed')
        return dict(notes=notes, text=note_text, image=bitmap, media=sha(self.parts[bitmap]),
                    ids=ids, targets=targets, jump=self.link(number))

    def pictures(self):
        data = {}
        for pic in self.page().findall('.//{*}pic'):
            key = pic.find('.//{*}cNvPr').attrib['id']
            origin = self.lookup(self.slides['256'], pic.find('.//{*}blip'), 'image', 'embed')
            rect = pic.find('.//{*}srcRect')
            data[key] = dict(path=origin, sha=sha(self.parts[origin]), crop=None if rect is None else rect.attrib)
        return data


def alternate(old, new):
    path = old.slides['256']
    assert old.parts.keys() == new.parts.keys()
    assert [n for n, v in old.parts.items() if v != new.parts[n]] == [path]
    def extract(package):
        chunk, = re.findall(rb'<mc:AlternateContent\b.*?</mc:AlternateContent>', package.parts[path], re.S)
        tree = package.page()
        branch = tree.find('.//{*}AlternateContent')
        assert branch.find('./{*}Fallback') is not None
        owners = {v.get('id'): v.find('.//{*}creationId').get('id')
                  for v in branch.findall('./{*}Choice//{*}cNvPr')}
        assert set(owners) == {'5', '6'}
        shape, = [v for v in tree.findall('.//{*}sp') if v.find('.//{*}cNvPr').get('id') == '7']
        return dict(owners=owners, chunk=sha(chunk)), int(shape.find('.//{*}xfrm/{*}off').get('x'))
    prior, x = extract(old)
    after, y = extract(new)
    assert prior == after and y-x == 127000
    return dict(before=x, after=y, **prior)


def duplicate(old, new):
    assert list(new.slides) == ['256', '257', '258']
    a, b = new.owner('256'), new.owner('258')
    assert old.owner('256') == a and a['notes'] != b['notes']
    assert dict(a, notes=b['notes']) == b
    def keys(number):
        return [n.get('id') or n.get('val') for n in new.page(number).findall('.//{*}creationId')]
    ids = keys('258')
    assert ids and len(set(ids)) == len(ids) and set(ids).isdisjoint(keys('256')+keys('257'))
    return dict(original=a, copy=b, created=ids)


def remove(old, new):
    assert old.link('256') == old.slides['259']
    assert list(new.slides) == ['256', '257', '258', '260']
    assert new.link('256') == new.slides['260']
    removed = old.slides['259']
    for part in (removed, old.one(removed, 'notesSlide')):
        assert part not in new.parts and part.encode() not in new.parts['[Content_Types].xml']
    sections = [[n.get('id') for n in s.findall('.//{*}sldId')] for s in new.root.findall('.//{*}section')]
    assert sections == [['256', '257', '258'], ['260']]
    shows = [[new.lookup(ROOT, n, 'slide') for n in s.findall('.//{*}sld')] for s in new.root.findall('.//{*}custShow')]
    assert shows == [[new.slides['256'], new.slides['260']]]
    return dict(removed=removed, sections=sections, shows=shows, link=new.link('256'))


def picture(old, new, retained):
    initial, now = old.pictures(), new.pictures()
    assert len({initial[n]['path'] for n in ['5', '6', '8']}) == 1
    assert now['5'] == initial['5'] and now['5']['crop'] == dict(l='12500', t='6000', r='8000', b='4000')
    assert now['6']['sha'] == sha(old.parts['ppt/media/image5.png']) != now['5']['sha']
    assert now['6']['path'] != now['5']['path']
    if retained:
        assert '8' not in now
    else:
        assert now['8'] == initial['8']
    return now


def check(root, desktop):
    results = {}
    for case in ['alternate', 'copy', 'remove', 'picture', 'preserved']:
        source = Package(root / (case+'-input.pptx'))
        runs = results[case] = {}
        files = [root / (case+'-'+mode+'.pptx') for mode in ['incremental', 'full']]
        if case in ('picture', 'preserved'):
            files += [f.with_name(f.stem+'-retained.pptx') for f in files]
        files.append(desktop / (case+'.pptx'))
        for path in files:
            saved = Package(path)
            if case in ('picture', 'preserved'):
                proof = picture(source, saved, path.stem.endswith('-retained'))
            else:
                proof = {'copy': duplicate, 'remove': remove, 'alternate': alternate}[case](source, saved)
            runs[path.name] = dict(sha=saved.digest, proof=proof)
        print(case, len(runs), 'ok')
    (root / 'packages.json').write_text(json.dumps(results, indent=2, ensure_ascii=False)+'\n')


if __name__ == '__main__':
    check(Path(sys.argv[1]), Path(sys.argv[2]))
