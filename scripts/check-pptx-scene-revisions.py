"""Compare each canvas quad with the authored local and ancestor transforms."""
import json,hashlib,math,os,sys,zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
root=Path(sys.argv[1])
fixtures=Path(os.environ['MOKREW_TEST1_DIR'])/'__echoink_document_fixtures__/pptx'
def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()
def transforms(path):
    with zipfile.ZipFile(path) as z:
        src=ET.fromstring(z.read('ppt/slides/slide1.xml'))
        parts={n:hashlib.sha256(z.read(n)).hexdigest()for n in z.namelist()}
    objects={}
    for el in src.iter():
        if el.tag.split('}')[-1] not in ['grpSp','sp']:continue
        id=el.find('./*/{*}cNvPr').get('id')
        node=el.find('./*/{*}xfrm')
        if node is None:continue
        objects[id]={'rotation':int(node.get('rot','0'))/60000,
            **{x.tag.split('}')[-1]:{k:int(v) for k,v in x.attrib.items()} for x in node}}
    formulas=[(n.get('name'),n.get('fmla'))for n in src.iterfind('.//{*}custGeom/*/{*}gd')]
    return objects,formulas,parts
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
for tag in ['move','rotate','width']:
    folder=root/('sceneRevisions-'+tag)/'files'
    trace=json.loads((folder/'session.json').read_text())
    assert trace['build']==digest(Path('dist/tree/tree-lock.json'))
    name=trace['name']
    assert trace['original']==digest(fixtures/name)
    assert trace['steps'][-1]['output']==digest(folder/name)
    old,a,parts=transforms(fixtures/name)
    new,b,saved=transforms(folder/name)
    assert a==b
    changes=[key for key in parts if parts[key]!=saved.get(key)]
    assert changes==['ppt/slides/slide1.xml'] and set(parts)==set(saved),changes
    check=json.loads(json.dumps(old))
    if tag=='move':check['3']['off']['x']+=254000
    if tag=='rotate':check['3']['rotation']=33
    if tag=='width':check['2']['ext']['cx']=5486400
    assert check==new,(tag,check,new)
    images=json.loads((folder/'geometry.json').read_text())
    assert len(images)==10
    checks=[geometry(img,tag) for img in images]
    maximum=max(v['maximumError'] for stage in checks for v in stage.values())
    print(tag,maximum,checks[-1].get('2',{}).get('guides'))
    (folder/'comparison.json').write_text(json.dumps(dict(build=trace['build'],changedParts=changes,old=old,new=new,
        formulas=b,checks=checks,maximumError=maximum),indent=2))
