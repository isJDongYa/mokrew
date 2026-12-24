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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'anchor-declarations');
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,mkdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const report={build:buildId(),inputs:{},cases:[],refused:[]},source={};
const main='word/document.xml',header='word/header1.xml';
const hash=data=>createHash('sha256').update(data).digest('hex');
const dump=()=>writeFileSync(join(out,'anchors.json'),JSON.stringify(report,null,2)+'\n');
for(const [id,name] of Object.entries({
  D034:'docx-23-valve-marker-pictures.docx',D035:'docx-24-gantry-clearance-anchors.docx',
  D088:'docx-55-canal-operation-smartart.docx',D117:'docx-75-locked-canvas-strict.docx',
  D136:'docx-90-spillway-separate-stories.docx',
})){
  const path=join(out,name);
  writeFileSync(path,readFileSync(join(root,name)));
  const bytes=source[id]=readFileSync(path);
  report.inputs[id]={name,sha256:hash(bytes)};
}
const update=(id,patch)=>({kind:'word.setImageProperties',drawingId:id,...patch});
const selected=(s,id,storyId)=>s.read({scope:'drawings',id,storyId}).word.item;
const save=(label,stage,data)=>{
  writeFileSync(join(out,label+'-'+stage+'.docx'),data);
  return hash(data);
};
function variant(bytes,transformation){
  const files=unzipSync(bytes),input=strFromU8(files[main]);
  const text=transformation(input,files);
  assert.notEqual(text,input);
  files[main]=strToU8(text);
  return Buffer.from(zipSync(files,{mtime:new Date(2026,0,1)}));
}
async function issues(s,part){
  const schema=await s.validateSchema(undefined,part);
  assert.equal(schema.checkedParts,1);
  return schema.issues.map(issue=>issue.xpath);
}
const placement=xml=>xml.replace(/<(wp:\w+)([^<>]*)><\/\1>/gu,'<$1$2/>').match(/<wp:(inline|anchor)\b.*?<\/wp:\1>/gsu)??[];
async function trial(key,tag,ids,input,command,verify,valid=true,part=main){
  const label=key+'-'+tag, path=join(out,label+'.docx');
  let s=open(path,input);
  const family=s.ast().word.documentFamily;
  const before=await issues(s,part);
  if(key==='D136'){
    const baseline=open(path,source.D136);
    assert.deepEqual(before,await issues(baseline,part));
    baseline.close();valid=before.length===0;
  }else assert.equal(before.length===0,valid,label+' '+before.join(', '));
  assert.deepEqual(s.save(),input);
  const item={ids,key,tag,family,part,valid,prior:before,input:save(label,'input',input)};
  const original=placement(strFromU8(s.readPart(part)));
  if(verify)verify(s,false);
  for(const [stage,op] of [['near',{kind:'word.insertParagraph',afterParagraphId:s.ast().word.blocks.find(b=>b.type==='paragraph').id,text:'Independent edit'}],['edit',command]]){
    if(!op)continue;
    const ast=s.ast(),bytes=s.save();
    assert.ok(s.apply(op).changed,label);
    const current=s.ast(),saved=s.serialize();
    assert.ok(s.undo());assert.equal(s.ast(),ast);assert.deepEqual(s.serialize(),bytes);
    assert.ok(s.redo());assert.equal(s.ast(),current);assert.deepEqual(s.save(),saved);
    const a=unzipSync(bytes),b=unzipSync(saved);
    const changed=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k]));
    assert.deepEqual(changed,[stage==='near'?main:part],label);
    item[stage]=save(label,stage,saved);
    s.close();
    const file=join(out,label+'-'+stage+'.docx');
    s=open(file,readFileSync(file));
    assert.deepEqual(s.save(),saved);
    const now=await issues(s,part);
    assert.deepEqual(now.map(i=>i.replace(/\/w:p\[\d+\]/u,'/w:p')),before.map(i=>i.replace(/\/w:p\[\d+\]/u,'/w:p')),label);
    if(stage==='near')assert.deepEqual(placement(strFromU8(s.readPart(part))),original,label);
    if(verify){
      const result=verify(s,stage==='edit');
      if(stage==='edit')item.result=result;
    }
  }
  report.cases.push(item);
  s.close();
}
const sample=strFromU8(unzipSync(source.D034)[main]);
const [inline,floating]=placement(sample);
const asStrict=xml=>xml.replaceAll('http://schemas.openxmlformats.org/drawingml/2006/','http://purl.oclc.org/ooxml/drawingml/')
  .replace(/<a:srcRect [^>]+>/gu,tag=>tag.replace(/"(\d+)"/gu,(_,n)=>'"'+Number(n)/1000+'%"'))
  .replaceAll('r:embed="rId9"','r:embed="rObservation"');
const strict=variant(source.D117,xml=>xml.replace(placement(xml)[0],asStrict(inline)+'</w:drawing></w:r><w:r><w:drawing>'+asStrict(floating)));
const emu=12700, integerMin=-2147483648, integerMax=2147483647, uintMax=4294967295;
const polygon=[{x:0,y:0},{x:16000,y:0},{x:20000,y:18000},{x:0,y:0}];
const margins={left:4.5,top:2,right:7,bottom:0};
const effect={left:-3,top:2,right:4,bottom:1};
const alt='Changed description';
for(const [key,bytes] of [['D034',source.D034],['D117-mixed',strict]]){
  const id='2';
  const anchor=s=>selected(s,id).anchor;
  const change=(tag,ids,make,patch,probe)=>trial(key,tag,ids,make?variant(bytes,make):bytes,update(id,patch),probe);
  const invalid=(tag,ids,make)=>trial(key,tag,ids,variant(bytes,make),null,null,false);
  const position=(x,axis,content)=>x.replace(new RegExp('(<wp:position'+axis+' [^>]+>).*?(</wp:position'+axis+'>)','su'),'$1'+content+'$2');
  const bases=[
    ['margin','page','column','character','leftMargin','rightMargin','insideMargin','outsideMargin'],
    ['margin','page','paragraph','line','topMargin','bottomMargin','insideMargin','outsideMargin']];
  const alignments=[['left','right','center','inside','outside'],['top','bottom','center','inside','outside']];
  const area='WA-012 WA-013 WA-014 WA-015 WA-016 WA-017 WA-018 WA-019 WA-033';
  for(let i=0;i<8;i++){
    const [h,v]=bases.map(names=>names[i]),[ha,va]=alignments.map(names=>names[i%5]);
    const shift=i%2?{horizontalOffset:integerMin/emu,verticalOffset:integerMax/emu}
      :{horizontalOffset:integerMax/emu,verticalOffset:integerMin/emu};
    const [hr,vr]=bases.map(names=>names[(i+1)%8]);
    const [ht,vt]=alignments.map(names=>names[(i+1)%5]);
    const transform=x=>position(position(x,'H','<wp:align>'+ha+'</wp:align>'),'V','<wp:align>'+va+'</wp:align>')
      .replace('positionH relativeFrom="column"','positionH relativeFrom="'+h+'"')
      .replace('positionV relativeFrom="paragraph"','positionV relativeFrom="'+v+'"');
    await change('align-'+i,area,transform,{...shift,horizontalRelativeFrom:hr,verticalRelativeFrom:vr},(s,edited)=>{
      const a=anchor(s);
      assert.deepEqual(a.horizontal,edited?{relativeFrom:hr,offset:shift.horizontalOffset}:{relativeFrom:h,align:ha});
      assert.deepEqual(a.vertical,edited?{relativeFrom:vr,offset:shift.verticalOffset}:{relativeFrom:v,align:va});
      return {horizontal:a.horizontal,vertical:a.vertical};
    });
    if(i<5)await change('offset-'+i,area,x=>position(position(x,'H','<wp:posOffset>'+Math.round(shift.horizontalOffset*emu)+'</wp:posOffset>'),
      'V','<wp:posOffset>'+Math.round(shift.verticalOffset*emu)+'</wp:posOffset>'),
      {horizontalAlignment:ht,verticalAlignment:vt},(s,edited)=>{
        const a=anchor(s);
        assert.deepEqual(a.horizontal,edited?{relativeFrom:'column',align:ht}:{relativeFrom:'column',offset:shift.horizontalOffset});
        assert.deepEqual(a.vertical,edited?{relativeFrom:'paragraph',align:vt}:{relativeFrom:'paragraph',offset:shift.verticalOffset});
        return {horizontal:a.horizontal,vertical:a.vertical};
      });
  }
  for(const [axis,ids] of [['H','WA-013 WA-014 WA-015'],['V','WA-016 WA-017 WA-018']]){
    for(const [k,text] of [['alignment','<wp:align>middle</wp:align>'],['empty',''],
      ['two','<wp:align>center</wp:align><wp:posOffset>1</wp:posOffset>'],
      ['underflow','<wp:posOffset>-2147483649</wp:posOffset>'],['overflow','<wp:posOffset>2147483648</wp:posOffset>']]){
      await invalid(axis+'-'+k,ids+(k.endsWith('flow')?' WA-012':''),x=>position(x,axis,text));
    }
    for(const name of ['absent','wrong'])await invalid(axis+'-'+name,ids,x=>x.replace(
      new RegExp('<wp:position'+axis+' relativeFrom="[^"]+"','u'),'<wp:position'+axis+(name==='wrong'?' relativeFrom="paper"':'')));
  }
  const replaceWrap=(x,text)=>x.replace('<wp:wrapSquare wrapText="bothSides"/>',text);
  const poly='<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="6161" y="745"/><wp:lineTo x="21000" y="19000"/></wp:wrapPolygon>';
  for(const [kind,wrap,ids,sides] of [
    ['None','none','WA-006',''],['Square','square','WA-007','LTRB'],['Tight','tight','WA-008','LR'],
    ['Through','through','WA-009','LR'],['TopAndBottom','top-bottom','WA-010','TB']]){
    const tag='wp:wrap'+kind;
    const shell=(props,children='')=>'<'+tag+props+(children?'>'+children+'</'+tag+'>':'/>');
    const polygonal=kind==='Tight'||kind==='Through';
    const colors=polygonal||kind==='Square';
    const props=(colors?' wrapText="left"':'')+[...sides].map(k=>' dist'+k+'="12700"').join('');
    const first=polygonal?poly:sides?'<wp:effectExtent l="12700" t="0" r="0" b="0"/>':'';
    const group=ids+' WA-011'+(polygonal?' WA-005':'');
    await change(kind,group,x=>replaceWrap(x,shell(props,first)),{
      wrapDistances:margins,effectExtent:effect,...(colors?{wrapSide:'largest'}:{}),...(polygonal?{wrapPolygon:polygon}:{})},
    (s,edited)=>{
      const value=anchor(s);
      assert.equal(value.wrap,wrap);
      if(colors)assert.equal(value.side,edited?'largest':'left');
      if(polygonal){
        assert.equal(value.polygon.edited,edited);
        assert.deepEqual(value.polygon.points,edited?polygon:[{x:0,y:0},{x:6161,y:745},{x:21000,y:19000}]);
      }
      if(edited){
        assert.deepEqual(value.distances,margins);assert.deepEqual(value.effect,effect);
      }else for(const [i,side] of ['left','top','right','bottom'].entries()){
        if(sides.includes('LTRB'[i]))assert.equal(value.distances[side],1);
      }
      return value;
    });
    await invalid(kind+'-attr',ids,x=>replaceWrap(x,shell(props+' invalid="7"',first)));
    await invalid(kind+'-child',ids,x=>replaceWrap(x,shell(props,first+'<wp:extent cx="1" cy="1"/>')));
    if(colors)await invalid(kind+'-missingSide',ids,x=>replaceWrap(x,shell('',first)));
    if(polygonal){
      await invalid(kind+'-missingPath',ids,x=>replaceWrap(x,shell(props)));
      await invalid(kind+'-noStart','WA-005',x=>replaceWrap(x,shell(props,poly.replace(/<wp:start[^>]+\/>/u,''))));
      await invalid(kind+'-shortPath','WA-005',x=>replaceWrap(x,shell(props,poly.replace(/<wp:lineTo[^>]+\/>/u,''))));
    }
  }
  for(const mode of ['left','right','bothSides','largest']){
    const next=mode==='left'?'right':'left';
    await change('side-'+mode,'WA-004',mode==='bothSides'?null:x=>x.replace('wrapText="bothSides"','wrapText="'+mode+'"'),{wrapSide:next},
      (s,edited)=>{assert.equal(anchor(s).side,edited?next:mode);return anchor(s).side});
  }
  await invalid('unknown-side','WA-004',x=>x.replace('wrapText="bothSides"','wrapText="some"'));
  for(const [name,children] of [['missing',''],['conflict','<wp:wrapNone/><wp:wrapTopAndBottom/>']])
    await invalid('wrap-'+name,'WA-011 WA-019',x=>replaceWrap(x,children));
  await change('extent','WA-001 WA-002 WA-003 WA-019 WA-033',x=>x.replace('distL="127000"','distL="4294967295"')
    .replace('distB="63500"','distB="0"').replace('<wp:wrapSquare','<wp:effectExtent l="-1pt" t="25400" r="38100" b="0"/><wp:wrapSquare'),
    {effectExtent:effect,wrapDistances:{left:0,bottom:uintMax/emu}},(s,edited)=>{
      const a=anchor(s);
      assert.equal(a.distances.left,edited?0:uintMax/emu);
      assert.equal(a.distances.bottom,edited?uintMax/emu:0);
      assert.deepEqual(a.effect,edited?effect:{left:-1,top:2,right:3,bottom:0});return a;
    });
  for(const attr of 'ltrb')await invalid('missing-'+attr,'WA-001',x=>x.replace('<wp:wrapSquare',
    '<wp:effectExtent l="1" t="1" r="1" b="1"/>'.replace(' '+attr+'="1"','')+'<wp:wrapSquare'));
  for(const value of [-1,4294967296])await invalid('distance-'+value,'WA-002',x=>x.replace('distL="127000"','distL="'+value+'"'));
  const convert='WA-003 WA-019 WA-032 WA-033';
  await trial(key,'inline-to-anchor',convert,bytes,update('1',{
    placement:'floating',horizontalAlignment:'left',verticalRelativeFrom:'line',verticalOffset:-2.5,
    effectExtent:effect,wrapDistances:margins,wrap:'through',wrapSide:'right',wrapPolygon:polygon,alt,
  }),(s,edited)=>{
    const d=selected(s,'1');
    assert.equal(d.placement,edited?'floating':'inline');
    assert.equal(d.alt,edited?alt:'North inlet color reference');
    assert.deepEqual(selected(s,'2').anchor.horizontal,{relativeFrom:'column',offset:240});
    if(edited){
      assert.equal(d.anchor.wrap,'through');
      assert.deepEqual(d.anchor.polygon.points,polygon);
      assert.deepEqual(d.anchor.distances,margins);
      assert.deepEqual(d.anchor.horizontal,{relativeFrom:'column',align:'left'});
      assert.deepEqual(d.anchor.vertical,{relativeFrom:'line',offset:-2.5});
      assert.equal(placement(strFromU8(s.readPart(main))).filter(k=>k.startsWith('<wp:anchor')).length,2);
    }
    return {relationshipId:d.relationshipId,path:d.resourceId,anchor:d.anchor};
  });
  await change('anchor-to-inline',convert,null,{placement:'inline',effectExtent:effect,wrapDistances:margins},(s,edited)=>{
    const d=selected(s,id);
    assert.equal(d.placement,edited?'inline':'floating');
    if(edited){
      assert.equal(d.anchor,undefined);
      assert.deepEqual(d.wrapDistances,margins);assert.deepEqual(d.effectExtent,effect);
      const contents=placement(strFromU8(s.readPart(main)))[1];
      assert.doesNotMatch(contents,/relativeHeight|wrapSquare|position[HV]|simplePos|allowOverlap|behindDoc|locked|layoutInCell/u);
    }
    return {relationshipId:d.relationshipId,path:d.resourceId,distances:d.wrapDistances,effect:d.effectExtent};
  });
  for (const [tag,group] of [['inline','WA-003 WA-032'],['anchor','WA-019 WA-033']]) {
    const frame=fn=>x=>x.replace(new RegExp('<wp:'+tag+'\\b.*?</wp:'+tag+'>','su'),fn);
    for(const [key,expr] of [['noDocPr',/<wp:docPr [^>]+\/>/u],['noExtent',/<wp:extent [^>]+\/>/u],['noGraphic',/<a:graphic\b.*?<\/a:graphic>/su]]){
      await invalid(tag+'-'+key,group,frame(m=>m.replace(expr,'')));
    }
    const wrong=x=>x.replace(new RegExp('<w:drawing>(<wp:'+tag+'\\b.*?</wp:'+tag+'>)</w:drawing>','su'),'$1');
    await invalid(tag+'-owner',group,wrong);
    await invalid(tag+'-namespace',group,frame(m=>m.replace('<wp:'+tag,'<w:'+tag).replace('</wp:'+tag+'>','</w:'+tag+'>')));
  }
  for(const name of ['relativeHeight','behindDoc','locked','layoutInCell','allowOverlap']){
    await invalid('anchor-missing-'+name,'WA-019',x=>x.replace(new RegExp(' '+name+'="[^"]+"','u'),''));
  }
  const refuse=[
    {horizontalOffset:1,horizontalAlignment:'left'},{verticalOffset:2,verticalAlignment:'bottom'},
    {horizontalOffset:2147483648/emu},{verticalOffset:-2147483649/emu},{horizontalRelativeFrom:'zone'},
    {verticalRelativeFrom:'column'},{wrapSide:'alternate'},{placement:'inline',wrap:'square'},
    {wrap:'none',wrapSide:'right'},{wrap:'through',wrapPolygon:polygon.slice(0,2)},
    {wrapDistances:{right:-1}},{wrapDistances:{bottom:4294967296/emu}},{effectExtent:{left:1e13}},
  ];
  const s=open('reject.docx',bytes);
  for (const patch of refuse){
    const doc=s.ast(),state=s.state(),before=s.save();
    assert.throws(()=>s.apply(update(id,patch)),/DOCX|drawing/u);
    assert.equal(s.ast(),doc);assert.deepEqual(s.state(),state);assert.deepEqual(s.save(),before);
    report.refused.push({key,patch,unchanged:true});
  }
  s.close();
  dump(); console.log(key,report.cases.length);
}
// Keep the original smart art effect margin, strict locked canvas geometry
// and real tight polygon in scope alongside the two-family variants.
for (const [key,id] of [['D088','1'],['D117','75']]) {
  await trial(key,'inline-effect','WA-001 WA-003 WA-032',source[key],
    update(id,{effectExtent:effect,wrapDistances:margins,alt}),(s,edited)=>{
      const d=selected(s,id);
      assert.equal(d.placement,'inline');
      if(key==='D088'){
        assert.equal(d.diagram.parts.data,'word/diagrams/data1.xml');
        if(!edited)assert.equal(d.effectExtent.right,3);
      }else assert.equal(d.group.kind,'locked-canvas');
      if(edited){
        assert.equal(d.alt,alt);
        assert.deepEqual(d.effectExtent,effect);assert.deepEqual(d.wrapDistances,margins);
      }
      return {drawingKind:d.drawingKind,effect:d.effectExtent,margins:d.wrapDistances};
    });
}
await trial('D035','through','WA-005 WA-008 WA-009 WA-011',source.D035,
  update('1',{wrap:'through',wrapSide:'largest',verticalOffset:-4}),(s,edited)=>{
    const d=selected(s,'1');
    assert.equal(d.anchor.wrap,edited?'through':'tight');
    assert.equal(d.anchor.polygon.points.length,9);
    assert.deepEqual(d.anchor.polygon.points[2],{x:6300,y:15390});
    assert.deepEqual(d.anchor.horizontal,{relativeFrom:'margin',align:'center'});
    return d.anchor;
  });
await trial('D035','layer','DR-01',source.D035,
  {kind:'word.shiftImageLayer',drawingId:'1',direction:'forward',peerIds:['2']},(s,edited)=>{
    const [a,b,back]=['1','2','5'].map(id=>selected(s,id).anchor);
    assert.equal(a.relativeHeight,edited?100:10);
    assert.equal(b.relativeHeight,edited?10:100);
    assert.ok(back.behindText);assert.equal(back.relativeHeight,999);
    return [a.relativeHeight,b.relativeHeight,back.relativeHeight];
  });

// Same docPr ID and same relationship ID, distinct owning parts and images.
const owners=variant(source.D136,(body,parts)=>{
  const donor=unzipSync(source.D035);
  const drawing=strFromU8(donor[main]).match(/<w:drawing>.*?<\/w:drawing>/su)[0];
  const uri='http://schemas.openxmlformats.org/',r=uri+'officeDocument/2006/relationships',d=uri+'drawingml/2006/';
  const namespaces=' xmlns:wp="'+d+'wordprocessingDrawing" xmlns:r="'+r+'" xmlns:a="'+d+'main" xmlns:pic="'+d+'picture"';
  const types=strFromU8(parts['[Content_Types].xml']);
  if(!types.includes('Extension="png"'))parts['[Content_Types].xml']=strToU8(types.replace('<Override ','<Default Extension="png" ContentType="image/png"/><Override '));
  for(const [part,paragraph,kind,n] of [[main,'00009006','body',1],[header,'00009020','header',2]]) {
    const image='media/'+kind+'.png';
    parts['word/'+image]=donor['word/media/image'+n+'.png'];
    const xml=strFromU8(parts[part]);
    const point=xml.indexOf('</w:p>',xml.indexOf(paragraph));
    assert.ok(xml.includes(paragraph)&&point>0);
    const copy=drawing.replace('<w:drawing>','<w:drawing'+namespaces+'>')
      .replace('r:embed="rId9"','r:embed="rShared"')
      .replace('<wp:docPr id="1"','<wp:docPr id="811"')
      .replace(/descr="[^"]*"/u,'descr="'+kind+'"');
    parts[part]=strToU8(xml.slice(0,point)+'<w:r>'+copy+'</w:r>'+xml.slice(point));
    const rel='word/_rels/'+part.slice(5)+'.rels';
    const rels=parts[rel]?strFromU8(parts[rel]):'<Relationships xmlns="'+uri+'package/2006/relationships"></Relationships>';
    assert.ok(!rels.includes('rShared'));
    parts[rel]=strToU8(rels.replace('</Relationships>','<Relationship Id="rShared" Type="'+r+'/image" Target="'+image+'"/></Relationships>'));
  }
  assert.notEqual(hash(parts['word/media/body.png']),hash(parts['word/media/header.png']));
  return strFromU8(parts[main]);
});
const reference=open('owners.docx',owners);
const all=reference.read({scope:'drawings',limit:100}).word.items.filter(d=>d.id==='811').map(d=>selected(reference,d.id,d.storyId));
assert.equal(all.length,2);
reference.close();
for(const current of all) {
  const storyId=current.storyId,part=current.storyKind==='body'?main:header;
  await trial('D136',current.storyKind,'DR-01',owners,
    update('811',{storyId,partPath:part,alt:current.storyKind+' revised',horizontalOffset:32,wrap:'square'}),(s,edited)=>{
      const data=[];
      for(const item of all) {
        const d=selected(s,'811',item.storyId);
        const changed=edited&&item.storyId===storyId;
        assert.equal(d.relationshipId,'rShared');
        assert.equal(d.resourceId,'word/media/'+item.storyKind+'.png');
        assert.equal(d.alt,item.storyKind+(changed?' revised':''));
        assert.equal(d.anchor.wrap,changed?'square':'tight');
        assert.equal(d.anchor.horizontal.offset,changed?32:undefined);
        const bytes=s.readPreviewResource(d.resourceId).bytes;
        assert.equal(hash(bytes),hash(unzipSync(owners)[d.resourceId]));
        data.push({storyId:item.storyId,drawingId:d.drawingId,alt:d.alt,relationshipId:d.relationshipId,resource:d.resourceId,sha256:hash(bytes)});
      }
      return data;
    },true,part);
}
for(const {name,sha256} of Object.values(report.inputs))assert.equal(hash(readFileSync(join(root,name))),sha256);
assert.equal(buildId(),report.build);
dump();
console.log(buildId(),report.cases.length,report.refused.length);
