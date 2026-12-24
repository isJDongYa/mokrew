# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent check of choice/fallback XML, AST projections and real binary references."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
from pathlib import Path, PurePosixPath
from posixpath import normpath
from zipfile import ZipFile
import json
import struct
import sys

from lxml import etree as X

fixtures, out = map(Path, sys.argv[1:])
ns = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'm': 'http://schemas.microsoft.com/office/drawing/2017/model3d',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006'}
r = '{' + ns['r'] + '}'
stats = Counter()


def native_display(model):
    display = {}
    for section, section_name, names in [
        ('camera', 'camera', dict(pos='position', up='up', lookAt='lookAt', perspective='perspective')),
        ('trans', 'transform', dict(meterPerModelUnit='units', preTrans='preTranslation',
                                    postTrans='postTranslation', rot='rotation'))]:
        parent = model.find('m:' + section, ns)
        display[section_name] = {names[X.QName(el).localname]: dict(el.attrib)
                                 for el in parent if X.QName(el).localname in names}
    scale = model.find('m:trans/m:scale', ns)
    if scale is not None:
        display['transform']['scale'] = {key: dict(scale.find('m:s' + key, ns).attrib) for key in 'xyz'}
    display['viewport'] = {'kind': 'objViewport', **model.find('m:objViewport', ns).attrib}
    display['lighting'] = []
    for element in model:
        tag = X.QName(element).localname
        if not tag.endswith('Light'):
            continue
        color, = element.find('m:clr', ns)
        light = {'kind': tag, **element.attrib, 'color': {'kind': X.QName(color).localname, **color.attrib}}
        for key in ['intensity', 'illuminance', 'pos', 'lookAt']:
            child = element.find('m:' + key, ns)
            if child is not None:
                light['position' if key == 'pos' else key] = dict(child.attrib)
        display['lighting'].append(light)
        stats[tag] += 1
    return display


def inspect(archive, item, locked):
    owner = PurePosixPath(item['owner'])
    slide = X.fromstring(archive.read(str(owner)))
    [frame] = slide.xpath('//p:graphicFrame[p:nvGraphicFramePr/p:cNvPr/@id=$id]',
                          id=item['primaryDrawingId'], namespaces=ns)
    data = frame.find('a:graphic/a:graphicData', ns)
    assert data.get('uri') == ns['m']
    model = data.find('m:model3d', ns)
    assert item['display'] == native_display(model)
    fallback = frame.getparent().getparent().find('mc:Fallback/p:pic', ns)
    assert fallback.find('p:nvPicPr/p:cNvPr', ns).get('id') == item['drawingId']
    assert (fallback.find('p:nvPicPr/p:cNvPicPr/a:picLocks', ns).get('noRot') == '1') == locked
    poster = model.find('m:raster', ns)
    assert poster.get('rName') == item['raster']['renderer']
    assert poster.get('rVer') == item['raster']['rendererVersion']
    assert (poster.find('m:blip', ns).get(r + 'embed') == item['raster']['relationshipId']
            == fallback.find('p:blipFill/a:blip', ns).get(r + 'embed'))
    relations = X.fromstring(archive.read(str(owner.parent / '_rels' / (owner.name + '.rels'))))
    bindings = {}
    for element, sources, media, reltype in [
        (model, item['sources'], 'model', 'http://schemas.microsoft.com/office/2017/06/relationships/model3d'),
        (poster.find('m:blip', ns), item['raster']['sources'], 'poster', ns['r'] + '/image')]:
        for key, attribute in [('embedded', 'embed'), ('linked', 'link')]:
            rid = element.get(r + attribute)
            assert (rid is not None) == (key in sources)
            if not rid:
                continue
            source = sources[key]
            assert source['relationshipId'] == rid
            [rel] = [entry for entry in relations if entry.get('Id') == rid]
            assert rel.get('Type') == reltype == source['relationshipType']
            assert rel.get('Target') == source['target']
            assert rel.get('TargetMode', 'Internal') == source['targetMode']
            if key == 'linked':
                assert source['targetMode'] == 'External' and 'resourceId' not in source
                bindings[rid] = source['target']
                stats['external'] += 1
                continue
            assert source['targetMode'] == 'Internal'
            path = normpath(str(owner.parent / source['target']))
            assert path == source['partPath'] == source['resourceId']
            payload = archive.read(path)
            assert len(payload) == source['byteLength']
            if media == 'model':
                assert struct.unpack('<4sII', payload[:12]) == (b'glTF', 2, len(payload))
            else:
                assert payload[:8] == b'\x89PNG\r\n\x1a\n'
            bindings[rid] = sha256(payload).hexdigest()
            stats[media] += 1
    stats['pairs'] += 1
    return bindings, model, slide


def verify(sample):
    entry = json.loads((out / (sample + '.json')).read_text())
    source = fixtures / entry['name']
    assert sha256(source.read_bytes()).hexdigest() == entry['sha256']
    locked = sample == 'P256'
    with ZipFile(source) as archive:
        for item in entry['prior']:
            item['bindings'], _, _ = inspect(archive, item, locked)
        for write in entry['writes']:
            path = out / write['file']
            assert write['sha256'] == sha256(path.read_bytes()).hexdigest()
            with ZipFile(path) as saved:
                assert set(saved.namelist()) == set(archive.namelist())
                for index, item in enumerate(entry['prior']):
                    expected = deepcopy(item)
                    original = X.fromstring(archive.read(item['owner']))
                    [model] = original.xpath('//p:graphicFrame[p:nvGraphicFramePr/p:cNvPr/@id=$id]//m:model3d',
                                             id=item['primaryDrawingId'], namespaces=ns)
                    if index == 0 and not locked:
                        angle = str(int(entry['command']['settings']['fieldOfView'] * 60000))
                        expected['display']['camera']['perspective']['fov'] = angle
                        model.find('m:camera/m:perspective', ns).set('fov', angle)
                    bindings, actual, slide = inspect(saved, expected, locked)
                    if locked:
                        assert slide.get('show') in ('0', 'false')
                    assert bindings == item['bindings']
                    assert X.tostring(actual, method='c14n') == X.tostring(model, method='c14n')
            stats['files'] += 1
    return entry


report = [verify(sample) for sample in ('P040', 'P126', 'P158', 'P256')]
assert stats['pairs'] == 27 and stats['files'] == 8
(out / 'standard-model-display.json').write_text(json.dumps(dict(totals=stats, records=report), indent=1) + '\n')
print(stats)
