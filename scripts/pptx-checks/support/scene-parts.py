# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent OOXML and desktop geometry checks for saved slide edits."""
import hashlib
import json
import math
from pathlib import Path
import sys
from xml.etree import ElementTree as ET
import zipfile

def sha(data):
    return hashlib.sha256(data).hexdigest()

def characters(xml):
    root = ET.fromstring(xml)
    shape = root.find(".//{*}sp")
    assert shape.find(".//{*}cNvPr").get("id") == "2"
    result = []
    for run in shape.find(".//{*}p").findall("{*}r"):
        style = run.find("{*}rPr")
        for char in run.findtext("{*}t"):
            result.append([char, style.find("{*}latin").get("typeface"), style.get("sz"),
                           style.get("b"), style.find(".//{*}srgbClr").get("val")])
    return result

def transforms(path):
    with zipfile.ZipFile(path) as z:
        src=ET.fromstring(z.read('ppt/slides/slide1.xml'))
    objects={}
    for el in src.iter():
        if el.tag.split('}')[-1] not in ['grpSp','sp']:continue
        id=el.find('./*/{*}cNvPr').get('id')
        node=el.find('./*/{*}xfrm')
        if node is None:continue
        objects[id]={'rotation':int(node.get('rot','0'))/60000,
            **{x.tag.split('}')[-1]:{k:int(v) for k,v in x.attrib.items()} for x in node}}
    formulas=[(n.get('name'),n.get('fmla'))for n in src.iterfind('.//{*}custGeom/*/{*}gd')]
    return objects,formulas

def geometry(snapshot,tag):
    canvas=snapshot['rendered']
    width,height=[snapshot['page'][k]for k in ['width','height']]
    sx,sy=canvas['width']/width,canvas['height']/height
    seen={}
    def each(shape,project,rot):
        sid=shape['id']
        assert not shape['flipH'] and not shape['flipV']
        x,y,w,h=[shape['bounds'][k] for k in ['x','y','width','height']]
        ax,ay=x+w/2,y+h/2
        angle=shape['rotation'];theta=math.radians(angle)
        c,s=math.cos(theta),math.sin(theta)
        def point(a,b):
            dx,dy=a-ax,b-ay
            return project(ax+c*dx-s*dy,ay+s*dx+c*dy)
        corners=[point(a,b) for a,b in [(x,y),(x+w,y),(x+w,y+h),(x,y+h)]]
        view=next(m for m in canvas['shapes']if m['id']==sid)
        assert abs(angle-view['local'])<0.001 and abs(angle+rot-view['absolute'])<0.001
        center=point(ax,ay)
        errors=[math.dist(u,v)for u,v in zip(corners+[center],view['corners']+[view['center']])]
        assert max(errors)<0.25,(tag,sid,errors)
        item={'corners':corners,'center':center,'maximumError':max(errors),'absolute':angle+rot,'rotation':angle}
        seen[sid]=item
        if 'children' in shape:
            cx,cy,cw,ch=[shape['childBounds'][k]for k in ['x','y','width','height']]
            for child in shape['children']:
                each(child,lambda a,b:point(x+(a-cx)*w/cw,y+(b-cy)*h/ch),rot+angle)
        if tag=='width':
            g=shape['geometry']
            formulas=[(d['name'],d['formula'])for d in g['adjustments']+g['guides']]
            assert formulas==[('adj','val 75000'),('tip','*/ w adj 100000'),('mid','*/ h 1 2'),('inset','+- w 0 tip'),('leftx','?: adj inset 0')]
            adj=75000
            tip=w*adj//100000
            mid=h//2
            inset=w-tip
            leftx=inset if adj>0 else 0
            assert g['textBounds']=={'left':leftx,'right':tip,'top':0,'bottom':h}
            path=f'M 0 0 L {tip} 0 L {w} {mid} L {tip} {h} L 0 {h} L {leftx} {mid} Z'
            assert g['paths'][0]['d']==path and path in view['paths']
            item['guides']=[adj,tip,mid,inset,leftx]
    each(snapshot['object'],lambda x,y:(x*sx,y*sy),0)
    assert len(seen)==len(canvas['shapes'])
    return seen

def compare(source, output, folder, tag, steps):
    slide = 'ppt/slides/slide1.xml'
    with zipfile.ZipFile(source) as original, zipfile.ZipFile(output) as saved:
        assert saved.testzip() is None
        assert sorted(original.namelist()) == sorted(saved.namelist())
        assert len(saved.namelist()) == len(set(saved.namelist()))
        hashes = {name: [sha(original.read(name)), sha(saved.read(name))] for name in original.namelist()}
        changes = [name for name, (a, b) in hashes.items() if a != b]
        assert changes == [slide], changes
        result = dict(changedParts=changes, parts=hashes)
        if tag == 'round2':
            assert steps["ui-transaction"]["events"][0]["command"] == steps["agent-transaction"]["events"][0]["command"]
            assert steps["reopen"]["value"] == steps["ui-live"]["value"] == steps["agent-live"]["value"] == "ALPHA 417273"
            assert all("ppt/slides/slide%d.xml" % i in saved.namelist() for i in range(1, 41))
            before = characters(original.read(slide))
            after = characters(saved.read(slide))
            assert "".join(v[0] for v in after) == "ALPHA 417273"
            assert after[:-3] == before
            assert all(v[1:] == ["Arial", "4600", "1", "006A7C"] for v in after[6:])
            return dict(**result, before=before, after=after)
    old, a = transforms(source)
    new, b = transforms(output)
    assert a == b
    check=json.loads(json.dumps(old))
    if tag=='move':check['3']['off']['x']+=254000
    if tag=='rotate':check['3']['rotation']=33
    if tag=='width':check['2']['ext']['cx']=5486400
    assert check==new,(tag,check,new)
    images=json.loads((folder/'geometry.json').read_text())
    assert len(images)==10
    checks=[geometry(img,tag) for img in images]
    maximum=max(v['maximumError'] for stage in checks for v in stage.values())
    result.update(old=old, new=new, formulas=b, checks=checks, maximumError=maximum)
    return result

if __name__ == '__main__':
    if not __debug__:
        raise RuntimeError('This check requires assertions')
    source, folder = map(Path, sys.argv[1:3])
    tag = sys.argv[3]
    assert tag in ('move', 'rotate', 'width', 'round2')
    trace = json.loads((folder/'session.json').read_text())
    steps = {row['step']: row for row in trace['steps']}
    print(json.dumps(compare(source, folder/source.name, folder, tag, steps)))
