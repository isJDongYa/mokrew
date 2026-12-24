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
import assert from 'node:assert/strict';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strToU8,unzipSync} from 'fflate';
import {act,at,attr,children,main,nodes,open,out,pack,r,record,roundtrip,sample,sha,tree,w,w14,xml,mc} from './fixture.mjs';

const groupSource=sample('docx-75-gantry-word-group.docx');
const inkSource=sample('docx-70-archived-gate-markings.docx');
const canvas='http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';
const wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const mainDrawing='http://schemas.openxmlformats.org/drawingml/2006/main';
const ap='http://schemas.microsoft.com/office/drawing/2010/picture';
const group='http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const d15='http://schemas.microsoft.com/office/drawing/2012/main';
const d16='http://schemas.microsoft.com/office/drawing/2014/main';
const v='urn:schemas-microsoft-com:vml';
const guid=i=>'{CAA1F486-51DE-4809-B351-824EA32AC'+String(i).padStart(3,'0')+'}';
const ext=(xml,uri='urn:test:'+xml.split(/\s/u)[0].slice(1))=>'<a:ext uri="'+uri+'">'+xml+'</a:ext>';
const colors=['lnRef','fillRef','effectRef','fontRef'].map((k,i)=>'<a:'+k+' idx="'+(i===3?'minor':i+1)+'"><a:schemeClr val="accent'+(i+1)+'"/></a:'+k+'>').join('');
const signature=ext('<a15:signatureLine id="'+guid(180)+'" provId="'+guid(181)+'" isSignatureLine="1" allowComments="1" suggestedSigner="Ink team"/>',
  '{F385189D-CB6C-4498-A905-10932F83BE7A}');
const object=ext('<a15:objectPr objectId="pic-opaque-12" linkType="Bitmap" isActiveX="0"/>');
const aliases=' xmlns:wpc="'+canvas+'" xmlns:ap="'+ap+'" xmlns:a15="'+d15+'" xmlns:a16="'+d16+'" xmlns:other="urn:foreign-id"';
function fixture(book,doc){
  return pack({...unzipSync(book),[main]:strToU8(doc)});
}
function mixed(asCanvas){
  let src=xml(groupSource).replace('<w:document ','<w:document'+aliases+' ').replace(/mc:Ignorable="([^"]+)"/u,'mc:Ignorable="$1 wpc ap a15 a16 other"')
    .replace(/<(\w+):cNvPr id="(10[1-4])"([^>]*)\/>/gu,(_,prefix,id,rest)=>{
      const own=ext('<a16:creationId id="'+guid(id)+'"/>','{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}');
      const other=ext('<other:creationId id="'+guid(id)+'"/>');
      const extra=id==='101'?ext('<a16:cxnDERefs st="'+guid(103)+'" end="'+guid(104)+'"/>')+
          ext('<a15:backgroundPr targetScreenSize="1024x768" bwMode="gray"/>'):
        id==='104'?ext('<a16:predDERef pred="'+guid(101)+'"/>'):
        id==='102'?ext('<a16:cxnDERefs st="'+guid(103)+'" end="'+guid(900)+'"/>'):'';
      return '<'+prefix+':cNvPr id="'+id+'"'+rest+'><a:extLst>'+own+other+extra+'</a:extLst></'+prefix+':cNvPr>';
    }).replace('<wpg:cNvGrpSpPr/>','<wpg:cNvGrpSpPr><a:extLst>'+ext('<a15:nonVisualGroupProps isLegacyGroup="1"/>')+'</a:extLst></wpg:cNvGrpSpPr>')
    .replace('<pic:cNvPicPr/>','<pic:cNvPicPr><a:extLst>'+signature+object+'</a:extLst></pic:cNvPicPr>')
    .replace('</pic:pic>','<ap:style>'+colors+'</ap:style><ap:extLst>'+ext('<other:flag token="pic-style"/>')+'</ap:extLst></pic:pic>');
  if(asCanvas)src=src.replace('Requires="wpg"','Requires="wpc"').replace('uri="'+group+'"','uri="'+canvas+'"')
    .replace('<wpg:wgp>','<wpc:wpc><wpc:bg><a:solidFill><a:srgbClr val="5C729F"/></a:solidFill></wpc:bg><wpg:wgp>')
    .replace('<a:off x="2040000" y="916000"/>','<a:off x="0" y="0"/>').replace('</wpg:wgp>','</wpg:wgp></wpc:wpc>');
  return src;
}

const payload=sha(unzipSync(groupSource)[Object.keys(unzipSync(groupSource)).find(k=>k.startsWith('word/media/'))]);
const value=(node,local)=>attr(node,local)?.value;
const drawings=ast=>ast.word.blocks.filter(b=>b.type==='drawing');
const paragraph=(ast,id)=>ast.word.blocks[ast.word.blocks.findIndex(b=>b.type==='drawing'&&b.drawingId===id)-1];
const binding=(ast,id)=>ast.container.relationshipSets.find(set=>set.sourcePart===main).relationships.find(rel=>rel.id===id);
function inspectDrawing(ast,bytes,mode,asCanvas){
  const alternates=nodes(tree(ast),'AlternateContent',mc),all=drawings(ast);
  assert.equal(alternates.length, mode==='copy'?2:1);
  assert.equal(all.length,alternates.length);
  assert.equal(new Set(all.map(d=>d.drawingId)).size,all.length);
  if(mode==='move')assert.equal(ast.word.blocks[1],all[0]);
  const used=new Set();
  return all.map((drawing,i)=>{
    const item=alternates[i],choice=at(item,'Choice',mc),preview=at(item,'Fallback',mc);
    assert.equal(drawing.placement,'inline');
    assert.equal(value(at(choice,'docPr',wp),'id'),drawing.drawingId);
    assert.equal(drawing.drawingKind,asCanvas?'word-canvas':'shape-group');
    const root=drawing.group;
    assert.deepEqual(root.unsupported,[]);
    assert.deepEqual(root.viewport,{x:asCanvas?0:2040000,y:asCanvas?0:916000,width:2540000,height:1270000});
    let layer=root.items[0];
    if(asCanvas){
      assert.equal(root.fill.toUpperCase(),'#5C729F');
      assert.equal(layer.items.length,1);layer=layer.items[0];
      assert.equal(value(at(choice,'graphicData',mainDrawing),'uri'),canvas);
      assert.deepEqual(children(at(choice,'wpc',canvas)).map(n=>n.name.localName),['bg','wgp']);
    }
    assert.deepEqual(layer.padding,{x:100000,y:200000,width:400000,height:200000});
    assert.deepEqual(layer.items.map(n=>n.modelId),['101','102']);
    const [first,nested]=layer.items;
    assert.deepEqual([first.x,first.y,first.width,first.height],[150000,225000,100000,50000]);
    assert.deepEqual([nested.rotation,nested.flipH,nested.flipV,nested.x,nested.y],[90,true,false,280000,230000]);
    assert.deepEqual(nested.items.map(n=>n.modelId),['103','104']);
    assert.deepEqual(nested.padding,{x:10,y:20,width:100,height:100});
    const pic=nested.items[1],fallbackId=value(at(preview,'shape',v),'id');
    assert.equal(pic.relationshipId,attr(at(preview,'imagedata',v),'id',r).value);
    assert.equal(binding(ast,pic.relationshipId).resolvedTarget,pic.resourceId);
    assert.equal(sha(unzipSync(bytes)[pic.resourceId]),payload);
    const ids=nodes(choice,'creationId',d16).map(n=>value(n,'id'));
    assert.equal(ids.length,4);
    const originals=[101,102,103,104].map(guid);
    if(!i)assert.deepEqual(ids,originals);
    assert.deepEqual(nodes(choice,'creationId','urn:foreign-id').map(n=>value(n,'id')),originals);
    const links=nodes(choice,'cxnDERefs',d16).map(n=>[value(n,'st'),value(n,'end')]);
    const pred=value(at(choice,'predDERef',d16),'pred');
    assert.deepEqual(links,[[ids[2],ids[3]],[ids[2],guid(900)]]);
    assert.equal(pred,ids[0]);
    const sign=at(choice,'signatureLine',d15),obj=at(choice,'objectPr',d15);
    const signId=value(sign,'id'),objectId=value(obj,'objectId');
    assert.deepEqual([value(sign,'provId'),value(sign,'suggestedSigner'),value(sign,'allowComments')],[guid(181),'Ink team','1']);
    assert.deepEqual([value(obj,'isActiveX'),value(obj,'linkType')],['0','Bitmap']);
    if(!i)assert.deepEqual([signId,objectId,fallbackId],[guid(180),'pic-opaque-12','original-group-preview']);
    for(const id of [...ids,signId,objectId,fallbackId]){assert.ok(id&&!used.has(id),id);used.add(id)}
    const display=value(at(choice,'backgroundPr',d15),'targetScreenSize');
    const legacy=value(at(choice,'nonVisualGroupProps',d15),'isLegacyGroup');
    const style=children(at(choice,'style',ap)).map(n=>[n.name.localName,value(n,'idx'),value(at(n,'schemeClr',mainDrawing),'val')]);
    assert.deepEqual(style,[['lnRef','1','accent1'],['fillRef','2','accent2'],['effectRef','3','accent3'],['fontRef','minor','accent4']]);
    assert.equal(value(at(at(choice,'extLst',ap),'flag','urn:foreign-id'),'token'),'pic-style');
    assert.equal(display,'1024x768');assert.equal(legacy,'1');
    const host=nodes(tree(ast),'p',w).find(n=>nodes(n,'docPr',wp).some(k=>value(k,'id')===drawing.drawingId));
    if(i)assert.ok(attr(host,'Ignorable',mc).value.split(/\s+/u).includes('ap'));
    return {id:drawing.drawingId,kind:drawing.drawingKind,viewport:root.viewport,ids,links,pred,signId,objectId,display,legacy,style,
      relationship:pic.relationshipId,path:pic.resourceId,payload,fallbackId,nested:[nested.rotation,nested.flipH,nested.x,nested.y]};
  });
}
const inkDrawing=xml(inkSource).match(/<w:p><w:r><w:drawing><wp:inline>.+?<\/w:p>/u)[0];
const fallback=xml(inkSource).match(/<mc:Fallback>.+?<\/mc:Fallback>/u)[0];
const altInk='<w:p><mc:AlternateContent><mc:Choice Requires="w14">'+inkDrawing.slice('<w:p>'.length,-'</w:p>'.length)+
  '</mc:Choice>'+fallback+'</mc:AlternateContent></w:p>';
const inkDoc=xml(inkSource).replace(/<w:body>.+?<w:sectPr/u,'<w:body><w:p><w:r><w:t>One</w:t></w:r></w:p>'+altInk+'<w:sectPr');
const ink=fixture(inkSource,inkDoc),inkPath='customXml/tidal-ink.xml';
const inkHash=sha(unzipSync(inkSource)[inkPath]);
function inspectInk(ast,bytes,mode){
  const all=drawings(ast),seen=new Set();
  assert.equal(all.length,mode==='copy'?2:1);
  if(mode==='move')assert.equal(ast.word.blocks[1],all[0]);
  return all.map((drawing,i)=>{
    assert.deepEqual([drawing.placement,drawing.drawingKind,drawing.width,drawing.height],['inline','ink',200,64]);
    assert.equal(drawing.ink.mimeType,'application/inkml+xml');
    const id=drawing.relationshipId,part=drawing.partPath,attached=binding(ast,id);
    assert.equal(attached.type,r+'/customXml');
    assert.equal(attached.resolvedTarget,part);
    assert.equal(ast.container.parts.find(p=>p.path===part).contentType,drawing.ink.mimeType);
    assert.equal(attr(at(tree(ast),'contentPart',w14,i),'id',r).value,id);
    assert.ok(!seen.has(part));seen.add(part);
    if(!i)assert.equal(part,inkPath);
    assert.equal(sha(unzipSync(bytes)[part]),inkHash);
    assert.deepEqual(drawing.ink.traces[0].samples.map(s=>s.values),[[10,66,0.62,0],[45,18,0.83,24],[91,54,0.48,49],[137,31,0.5,93]]);
    const back=at(tree(ast),'Fallback',mc,i);
    const preview=attr(at(back,'imagedata',v),'id',r).value,previewPart=binding(ast,preview).resolvedTarget;
    assert.equal(sha(unzipSync(bytes)[previewPart]),sha(unzipSync(inkSource)['word/media/tidal-seal.png']));
    return {drawingId:drawing.drawingId,id,part,inkHash,preview,previewPart,traces:drawing.ink.traces.map(s=>[s.id,s.raw]),owner:main};
  });
}
const rows=[];
for (const [name,source,inspect] of [
  ['group',fixture(groupSource,mixed(false)),(a,b,m)=>inspectDrawing(a,b,m,false)],
  ['canvas',fixture(groupSource,mixed(true)),(a,b,m)=>inspectDrawing(a,b,m,true)],
  ['ink',ink,inspectInk],
]) {
  writeFileSync(join(out,name+'-source.docx'),source);
  for(const mode of ['move','copy']){
    let draft;
    rows.push(roundtrip(name+'-'+mode,source,s=>{
      const ast=s.ast(),item=drawings(ast)[0],owner=paragraph(ast,item.drawingId);
      const prior=inspect(ast,source,'source');
      act(s,mode==='move'?{kind:'word.moveParagraphs',paragraphIds:[owner.id],targetParagraphId:ast.word.blocks[0].id,position:'before'}:
        {kind:'word.insertDocumentContent',base64:source.toString('base64')});
      draft=s.serialize();
      return {prior,paragraph:owner.id};
    },(ast,bytes,cold)=>inspect(ast,cold?bytes:draft,mode),{addedResources:mode==='copy'}));
  }
}
record('canvas',rows);
const negatives=[];
const rels='word/_rels/document.xml.rels',types='[Content_Types].xml';
for(const [reason,source,file,replace,match] of [
  ['ambiguous-guid',fixture(groupSource,mixed(false)),main,s=>s.replace(guid(103)+'"/>',guid(101)+'"/>'),/重复的绘图对象创建标识/u],
  ['role',ink,rels,s=>s.replace('Id="rTidalInk" Type="'+r+'/customXml','Id="rTidalInk" Type="'+r+'/image'),/原稿墨迹部件/u],
  ['type',ink,types,s=>s.replace('application/inkml+xml','application/xml'),/原稿墨迹部件/u],
  ['root',ink,inkPath,s=>s.replace('http://www.w3.org/2003/InkML','urn:other'),/原稿墨迹部件/u],
]){
  const changed=replace(xml(source,file));assert.notEqual(changed,xml(source,file));
  const mutated=pack({...unzipSync(source),[file]:strToU8(changed)});
  writeFileSync(join(out,reason+'-negative.docx'),mutated);
  const src=open('donor.docx',mutated),s=open('original.docx',source);
  try {
    if(reason!=='ambiguous-guid')assert.equal(drawings(src.ast()).filter(b=>b.drawingKind==='ink').length,0);
    const before=s.ast(),history=s.state(),bytes=s.serialize();
    assert.throws(()=>s.apply({kind:'word.insertDocumentContent',base64:mutated.toString('base64')}),match);
    assert.equal(s.ast(),before);assert.deepEqual(s.state(),history);assert.deepEqual(s.serialize(),bytes);
    negatives.push({reason,rejected:true,donor:sha(mutated),original:sha(bytes)});
  } finally {src.close();s.close()}
}
record('canvas-negative',negatives);
