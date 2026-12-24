/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// The command oracle and the desktop driver share immutable field projections only.
import assert from 'node:assert/strict';
import {unzipSync,zipSync} from 'fflate';

// Repacking may change the physical representation of a part. Verify the actual
// piece sequence and bytes before comparing the logical path to the edit receipt.
export function mediaReceiptParts(code,step,before,after,physical){
  if(code!=='P085'||step!==0)return physical;
  const raw=bytes=>{
    const names=new Set();
    return unzipSync(bytes,{filter:({name})=>{
      assert.ok(!names.has(name),name);names.add(name);return true;
    }});
  };
  const original=raw(before),saved=raw(after);
  const part='package/hall/inspection.xml',first=part+'/[0].piece',last=part+'/[1].last.piece';
  const pieces=Object.keys(original).filter(name=>name.startsWith(part+'/')&&!name.endsWith('/'));
  assert.deepEqual(pieces.sort(),[first,last]);
  assert.ok(!original[part]&&saved[part]&&original[first].length&&original[last].length);
  const normalized=bytes=>Buffer.from(bytes).toString('utf8').replaceAll(' />','/>');
  const source=Buffer.concat([original[first],original[last]]);
  assert.equal(source.length,31896);
  assert.equal(saved[part].length,31715);
  assert.equal(normalized(saved[part]),normalized(source).replace('x="952500"','x="1079500"'));
  for(const name of [first,last])assert.ok(physical.includes(name)&&!saved[name]);
  assert.deepEqual(physical,[part,first,last]);
  return [part];
}

export const mediaCases={
  P053:'pptx-08-slide-transitions.pptx',P105:'pptx-59-unsupported-media-and-poster.pptx',
  P083:'pptx-36-dispatch-package.pptx',P085:'pptx-38-interleaved-dispatch.pptx',
  P108:'pptx-63-legacy-vml-static-control.pptx',P116:'pptx-71-transitional-survey-panel.pptx',
  P126:'pptx-81-reusable-survey-prism-model.pptx',P129:'pptx-84-explicit-vml-group-clip-and-drawingml-overflow.pptx',
  P136:'pptx-render-missing-picture-69.pptx',
};
export const linkedCases={P083Link:mediaCases.P083};
const linkedImage='https://assets.example.invalid/pptx/Inspection%20desk.png';
// The distributed P083 contains external hyperlinks, but both pictures are
// embedded. Build a separate linked-with-cache fixture before opening the AST.
export function linkedPictureFixture(original){
  const parts=unzipSync(original);
  const page='ppt/slides/slide2.xml',rel='ppt/slides/_rels/slide2.xml.rels';
  const from=part=>Buffer.from(parts[part]).toString('utf8');
  const picture=from(page),relations=from(rel);
  assert.equal(picture.split('<a:blip r:embed=').length,2);assert.ok(!relations.includes('rIdLinkToOriginal'));
  parts[page]=Buffer.from(picture.replace('<a:blip r:embed=','<a:blip r:link="rIdLinkToOriginal" r:embed='));
  parts[rel]=Buffer.from(relations.replace('</Relationships>',
    '<Relationship Id="rIdLinkToOriginal" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" TargetMode="External" Target="'+linkedImage+'"/></Relationships>'));
  return Buffer.from(zipSync(parts,{mtime:new Date(2026,0,1)}));
}
const object=(d,id,slide='256')=>d.slides.find(s=>s.id===slide).elements.find(o=>o.id===String(id));
function fields(o){
  const {type,id,bounds,text,title,description,relationshipId,resourceId,mimeType,posterResourceId,
    posterRelationshipId,mediaLegacyRelationshipId,mediaExtensionRelationshipId,mediaBookmarks,children}=o;
  return {type,id,bounds,text,title,description,relationshipId,resourceId,mimeType,posterResourceId,
    posterRelationshipId,mediaLegacyRelationshipId,mediaExtensionRelationshipId,mediaBookmarks,children:children?.map(fields)};
}
export function observeMedia(code,d){
  if(code==='P053')return d.slides.map(({id,transition})=>({id,transition}));
  if(code==='P083Link'){
    const picture=object(d,5,'257');
    assert.equal(picture.pictureSources.link.targetMode,'External');
    assert.equal(picture.pictureSources.link.target,linkedImage);
    assert.equal(picture.pictureSources.embedded.resourceId,picture.resourceId);
    assert.equal(picture.resourceId,'ppt/media/image2.png');
  }
  return d.slides.map(({id,elements})=>({id,elements:elements.map(fields)}));
}

export function registerMediaControls({scenario,command,at,address,text}){
  for(const [code,fixture] of Object.entries({...mediaCases,...linkedCases}))scenario(code,fixture,deck=>{
    const adjust=(shapeId,axis,delta,slideId='256')=>d=>{
      const o=shapeId===842?object(d,841).children[0]:object(d,shapeId,slideId);
      const bounds={...o.bounds,[axis]:o.bounds[axis]+delta};
      if(axis==='width'&&o.locks?.noChangeAspect)bounds.height=Math.round(o.bounds.height*bounds.width/o.bounds.width);
      return at(address(slideId,shapeId),'setShapeTransform',{bounds});
    };
    const add=(slideId,step,left,top)=>d=>{
      const {width,height}=d.slideSize;
      return command('addTextShape',{slideId,bounds:{x:Math.round(width*left),y:Math.round(height*top),width:Math.round(width/4),height:Math.round(height/4)},
        paragraphs:[{runs:[{text:'M-'+code+'-'+step}]}]});
    };
    const transition=(slideId,options)=>d=>command('setSlideTransition',{slideId,
      transition:{...d.slides.find(s=>s.id===slideId).transition,...options}});
    const actions=(()=>{
      switch(code){
        case 'P053':return [transition('257',{direction:'r'}),transition('258',{advanceAfterMs:5100}),transition('257',{durationMs:1800})];
        case 'P105':return [adjust(4,'x',127000),add('256','B',.25,.5),adjust(4,'y',63500)];
        case 'P083Link':
        case 'P083':return [
          ()=>at(address(256,5),'setShapeAltText',{title:null,description:'M-P083-A'}),
          adjust(5,'x',127000,'257'),
          ()=>at(address(256,5),'setShapeAltText',{title:'M-P083-C',description:'M-P083-A'})];
        case 'P085':return [adjust(5,'x',127000),adjust(5,'width',-127000,'257'),adjust(5,'y',63500)];
        case 'P108':return [add('256','A',.25,.25),adjust(2,'x',127000),d=>text(d,256,d.slides[0].elements.find(o=>o.text==='M-P108-A').id,'M-P108-C')];
        case 'P116':return [d=>text(d,256,2,'M-P116-A'),adjust(401,'x',127000),d=>text(d,256,2,'M-P116-C')];
        case 'P126':return [adjust(87,'width',-127000),add('256','B',.5,.5),adjust(87,'y',63500)];
        case 'P129':return [adjust(2,'x',127000),adjust(842,'width',-127000),adjust(2,'y',63500)];
        case 'P136':return [adjust(5,'width',-127000),add('257','B',.5,.5),adjust(5,'x',127000)];
        default:throw Error(code);
      }
    })();
    return {actions,observe(d,n){
      const value=observeMedia(code,d);
      if(code==='P053'){
        const original=observeMedia(code,deck);
        if(n>=1)original[1].transition={...original[1].transition,direction:'r'};
        if(n>=2)original[2].transition={...original[2].transition,advanceAfterMs:5100};
        if(n===3)original[1].transition.durationMs=1800;
        assert.deepEqual(value,original);
      }
      if(code==='P105'){
        assert.equal(object(d,4).resourceId,'ppt/media/authored-legacy.avi');
        assert.equal(object(d,4).posterResourceId,'ppt/media/inspection-original.png');
      }
      if(code==='P083'||code==='P083Link'){
        assert.equal(object(d,5).description,n?'M-P083-A':undefined);
        assert.equal(object(d,5).title,n===3?'M-P083-C':undefined);
      }
      if(code==='P136'){
        assert.ok(object(d,5).resourceId);
        assert.equal(object(d,5,'257').resourceId,undefined);
        assert.equal(object(d,5,'257').relationshipId,undefined);
      }
      if(code==='P129')assert.equal(object(d,841).children[0].bounds.width,n>=2?1653000:1780000);
      return value;
    }};
  });
}

// Independent physical checks for the unselected branches in the same dirty
// slide. The ordinary part hash also covers every unedited sibling and asset.
export function inspectMediaPackage(code,step,input,result,hash,physical){
  const unpack=bytes=>{
    const paths=new Set();
    return unzipSync(bytes,{filter:entry=>{
      assert.ok(!paths.has(entry.name),'duplicate ZIP entry '+entry.name);
      paths.add(entry.name);return true;
    }});
  };
  const origin=unpack(input),archive=unpack(result),proof={preserved:{}};
  for(const [p,data] of Object.entries(origin)){
    if(p.endsWith('/')||!(/(^|\/)media\/|\.rels$|\.vml$|\/activeX\//u.test(p)))continue;
    assert.ok(archive[p]&&Buffer.from(data).equals(archive[p]),p);
    proof.preserved[p]=hash(data);
  }
  const xml=(p,zip=archive)=>Buffer.from(zip[p]).toString('utf8');
  const first='ppt/slides/slide1.xml',second='ppt/slides/slide2.xml',part='package/hall/inspection.xml';
  const tags=(s,name)=>(s.match(new RegExp('<'+name+'(?=[\\s/>])[^>]*>','gu'))??[]).map(t=>t.replace(' />','/>'));
  if(code==='P083'||code==='P083Link'){
    const relationships=Object.keys(archive).filter(p=>p.endsWith('.rels')).flatMap(p=>
      tags(xml(p),'Relationship').filter(x=>x.includes('TargetMode="External"')));
    const linked=code==='P083Link';
    assert.equal(relationships.length,linked?3:2);
    assert.equal(relationships.filter(r=>r.includes('/hyperlink"')).length,2);
    if(linked){
      const item=relationships.find(r=>r.includes('/image"'));assert.ok(item.includes(linkedImage));
      assert.ok(tags(xml(second),'a:blip')[0].includes('r:link="rIdLinkToOriginal"'));
    }
    const rel=xml('package/hall/_rels/inspection.xml.rels');
    assert.ok(rel.includes('https://example.com/deck%2Fview?gate=A#top')&&rel.includes('https://example.com/a%Q0'));
    for(const page of [part,second])assert.deepEqual(tags(xml(page),'a:blip'),tags(xml(page,origin),'a:blip'));
    proof.external={hyperlinks:2,pictures:Number(linked),target:linked?linkedImage:undefined};
  }
  if(code==='P085'&&step==='A'){
    proof.logicalWrite=mediaReceiptParts(code,0,input,result,physical);
    proof.pieceBytes=['[0].piece','[1].last.piece'].map(s=>origin[part+'/'+s].length);
    proof.assembledBytes=archive[part].length;
  }
  if(code==='P105'){
    proof.videos=tags(xml(first),'a:videoFile');proof.posters=tags(xml(first),'a:blip');
    assert.deepEqual(proof.videos,tags(xml(first,origin),'a:videoFile'));assert.equal(proof.videos.length,3);
    assert.deepEqual(proof.posters,tags(xml(first,origin),'a:blip'));assert.equal(proof.posters.length,3);
    assert.ok(proof.videos[0].includes('rIdClassicAVI')&&proof.posters[0].includes('rIdFixturePoster'));
    assert.equal(xml(first).includes('<p:timing'),false);
  }
  if(code==='P108'||code==='P116'||code==='P129'){
    proof.control=tags(xml(first),'p:control');
    assert.deepEqual(proof.control,tags(xml(first,origin),'p:control'));
    assert.equal(proof.control.length,Number(code!=='P116'));
    const vml='ppt/drawings/legacyIndicator1.vml';
    assert.ok(proof.preserved[vml]&&proof.preserved['ppt/media/legacyIndicator.png']);
    if(code==='P129'){
      proof.clipPaths=tags(xml(vml),'o:clippath').length;assert.equal(proof.clipPaths,2);
      assert.ok(xml(first).includes('Overflow witness outside its DrawingML group'));
    }
  }
  if(code==='P126'){
    const root=xml(first);
    proof.models=tags(root,'am3d:model3d');
    assert.deepEqual(proof.models,['<am3d:model3d r:embed="rIdEmbeddedPrism">','<am3d:model3d r:link="rIdPrismArchive">']);
    for(const name of ['a:blip','am3d:blip']){
      assert.deepEqual(tags(root,name),tags(xml(first,origin),name));assert.equal(tags(root,name).length,2);
    }
    const positions=tags(root,'a:off'),sizes=tags(root,'a:ext').filter(s=>s.includes('cx='));
    const box='<a:off x="1240000" y="'+(step==='C'?1583500:1520000)+'"/>';
    assert.deepEqual(positions.slice(0,3),[box,'<a:off x="0" y="0"/>',box]);
    assert.deepEqual(sizes.slice(0,3),Array(3).fill('<a:ext cx="3773000" cy="2805564"/>'));
    assert.deepEqual(sizes.slice(3,6),Array(3).fill('<a:ext cx="3900000" cy="2900000"/>'));
    proof.nativeAndFallback={positions:positions.slice(0,6),sizes:sizes.slice(0,6)};
  }
  if(code==='P136'){
    assert.equal(tags(xml(first),'a:blip').length,1);assert.match(tags(xml(first),'a:blip')[0],/r:embed=/u);
    proof.placeholder=tags(xml(second),'a:blip');
    assert.deepEqual(proof.placeholder,tags(xml(second,origin),'a:blip'));assert.equal(proof.placeholder.length,1);
    assert.doesNotMatch(proof.placeholder[0],/r:(embed|link)=/u);
    assert.ok(proof.preserved['ppt/media/image.png']&&proof.preserved['ppt/media/image2.png']);
  }
  return proof;
}
