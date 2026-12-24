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
const checkFiles = documentCheck('docx', 'formula-diagram-preset');
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import { join } from 'node:path';
import {createHash} from 'node:crypto';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { drawingShapePresets } = await installed('document/dist/drawing/shapePresets.js');
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.fixtures;
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const hash=x=>createHash('sha256').update(x).digest('hex');
const summary={build:buildId(),sources:{},cases:[],refused:[]};
const main='word/document.xml',data='word/diagrams/data1.xml',cache='word/diagrams/drawing1.xml';
for (const [key,name,h] of [
  ['D047','docx-34-intake-calibration-worksheet.docx','1ec461eccb7f'],
  ['D088','docx-55-canal-operation-smartart.docx','47e00f93372f'],
  ['D138','docx-92-basin-shape-guides.docx','84b2852c8046'],
]) {
  const bytes=readFileSync(join(root,name)),sha256=hash(bytes);
  assert.ok(sha256.startsWith(h));
  summary.sources[key]={name,sha256};
  writeFileSync(join(out,name),bytes);
}
const source=key=>readFileSync(join(out,summary.sources[key].name));
const modify=(bytes,path,fn)=>{
  const zip=unzipSync(bytes),xml=strFromU8(zip[path]),next=fn(xml);
  assert.notEqual(next,xml);
  zip[path]=strToU8(next);
  return zipSync(zip);
};
const read=(session,scope,id)=>session.read({scope,...(id?{id}:{limit:100})}).word;
const drawing=(s,id)=>read(s,'drawings',id).item;
const schema=async s=>(await s.validateSchema()).issues.map(item=>item.xpath).sort();
const xml=(s,path)=>strFromU8(unzipSync(s.save())[path]);
const report=()=>writeFileSync(join(out,'objects.json'),JSON.stringify(summary,null,2)+'\n');
function deny(s,id,command,reason) {
  const before=s.ast(),bytes=s.save(),state=s.state();
  assert.throws(()=>s.apply(command),reason);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.save(),bytes);
  summary.refused.push({id,command:command.kind,unchanged:true});
}
async function trial(id,key,label,input,part,prepare) {
  const name=key==='blank'?'Arrow.docx':summary.sources[key].name,s=open(name,Buffer.from(input));
  writeFileSync(join(out,label+'-input.docx'),input);
  const before=s.ast(),issues=await schema(s);
  const {command,verify,repeat=false}=prepare(s);
  const rev=[s.state().revision],receipt=s.apply(command);
  assert.equal(receipt.changed,true,label);
  assert.deepEqual(receipt.changedParts,[part]);
  const after=s.ast(),values=verify(s);
  rev.push(s.state().revision);
  assert.ok(s.undo());
  rev.push(s.state().revision);
  assert.equal(s.ast(),before);
  assert.deepEqual(Buffer.from(s.save()),Buffer.from(input));
  assert.ok(s.redo());
  rev.push(s.state().revision);
  assert.equal(s.ast(),after);
  assert.deepEqual(verify(s),values);
  if(repeat){
    assert.equal(s.apply(command).changed,false);
    assert.equal(s.ast(),after);
  }
  const saved=s.save(),a=unzipSync(input),b=unzipSync(saved);
  assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
  const changed=Object.keys(a).filter(k=>hash(a[k])!==hash(b[k]));
  assert.deepEqual(changed,[part]);
  const file=join(out,label+'.docx');
  writeFileSync(file,saved);
  s.close();
  const cold=open(name,readFileSync(file));
  assert.deepEqual(verify(cold),values,label+' cold open');
  const check=await schema(cold);
  assert.deepEqual(check,issues);
  cold.close();
  summary.cases.push({id,key,label,kind:command.kind,rev,changed,issues,repeat,
    input:hash(input),saved:hash(saved),undo:true,redo:true,reopen:true,values});
  console.log(label,'OK');
  report();
}

// Keep the native formulas elsewhere in the worksheet as independent witnesses.
const paragraph='word:para:34000002';
const many=modify(source('D047'),main,doc=>{
  const math=doc.match(/<m:oMath>[\s\S]*?<\/m:oMath>/gu);
  assert.equal(math.length,4);
  const between=value=>'<w:r><w:rPr><w:b/></w:rPr><w:t>'+value+'</w:t></w:r>';
  const content=[between('Left'),math[0],between('Middle'),math[2],between('Right'),math[3],between('Tail')].join('');
  return doc.replace(/(<w:p w14:paraId="34000002">[\s\S]*?)<m:oMath>[\s\S]*?<\/m:oMath>/u,(_,prefix)=>prefix+content);
});
for(const target of [1,0,2])await trial('WC-096','D047','math-delete-'+target,many,main,s=>{
  const equations=s=>read(s,'equations').items.filter(i=>i.paragraphId===paragraph);
  const list=equations(s);
  assert.equal(list.length,3);
  const objects=list.map(item=>read(s,'equations',item.id).item);
  const selected=objects[target],before=s.ast().word.blocks.find(p=>p.id===paragraph).text;
  const expected=before.slice(0,selected.startOffset)+before.slice(selected.endOffset);
  const old=xml(s,main);
  const p=old.match(/<w:p w14:paraId="34000002">[\s\S]*?<\/w:p>/u)[0];
  const exact=old.replace(p,p.replace(p.match(/<m:oMath>[\s\S]*?<\/m:oMath>/gu)[target],''));
  deny(s,'WC-096',{kind:'word.deleteMath',mathId:'word:math:999'},/equation/u);
  return {command:{kind:'word.deleteMath',mathId:selected.id},verify(current){
    const after=equations(current);
    assert.equal(after.length,2);
    assert.equal(xml(current,main).split('<w:body>')[1].replace(/ mkid:id="E[0-9A-F]{7}"/gu,''),exact.split('<w:body>')[1],'only that OMML root is removed');
    assert.equal(current.ast().word.blocks.find(p=>p.id===paragraph).text,expected);
    const kept=objects.filter((_,i)=>i!==target);
    for(const [i,obj] of after.entries()){
      const at=kept[i].startOffset-(i>=target?selected.endOffset-selected.startOffset:0);
      assert.equal(obj.startOffset,at);
      assert.equal(obj.endOffset,at+kept[i].text.length);
      assert.equal(obj.text,kept[i].text);
      assert.equal(read(current,'equations',obj.id).item.linear,kept[i].linear);
    }
    return {paragraph,deleted:selected.id,range:[selected.startOffset,selected.endOffset],before,after:expected,kept:after.map(o=>[o.text,o.startOffset,o.endOffset])};
  }};
});

const expand=(doc,part,value,extra)=>modify(doc,part,s=>s.replace(
  value+'</a:t></a:r></a:p>',value+'</a:t></a:r></a:p><a:p><a:r><a:t>'+extra+'</a:t></a:r></a:p>'));
const diagram=source('D088');
const split=modify(diagram,cache,s=>s.replace('Prior review','Prior</a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t> review'));
for(const [name,input,expect] of [
  ['single',diagram,'Gate review'],
  ['split',split,'Gate review'],
  ['expand',expand(diagram,data,'Gate review','Recheck'),'Gate review\nRecheck'],
  ['shrink',expand(diagram,cache,'Prior review','Old caption'),'Gate review'],
]) await trial('WC-093','D088','diagram-'+name,input,cache,s=>{
  const graph=current=>drawing(current,'1').diagram;
  const definition=({cachedDrawing,...rest})=>rest;
  const positions=graph=>graph.cachedDrawing.map(({label,...shape})=>[shape,label?.frame]);
  const labels=graph=>graph.cachedDrawing.map(shape=>shape.label?.text).filter(Boolean);
  const original=graph(s);
  assert.equal(labels(original)[1].split('\n')[0],'Prior review');
  return {command:{kind:'word.refreshDiagramDrawing',drawingId:'1'},repeat:true,verify(current){
    const updated=graph(current);
    assert.deepEqual(definition(updated),definition(original));
    assert.deepEqual(positions(updated),positions(original));
    assert.deepEqual(labels(updated),['Intake check',expect,'Dispatch']);
    const drawingXml=xml(current,cache);
    if(name==='split')assert.ok(drawingXml.includes('<a:t>Gate </a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t>review</a:t>'));
    if(name==='expand')assert.ok(drawingXml.includes('<a:rPr lang="en-US" sz="2300" kern="1200"/><a:t>Recheck</a:t>'));
    return {before:labels(original),after:labels(updated),shapes:positions(updated).length,dataUnchanged:true,geometryUnchanged:true};
  }};
});

const diagnostics=s=>(s.ast().word.partDiagnostics??[]).filter(d=>d.code==='unsupported-shape-preset');
const standard=open(summary.sources.D138.name,source('D138'));
assert.deepEqual(diagnostics(standard),[]);
assert.equal(drawing(standard,'920').geometry,'rightArrow');
assert.ok(drawing(standard,'920').geometryDetail.paths.length>0);
standard.close();
for(const [preset,alternate] of [['canalIntakeV2',true],['constructor',false]]){
  const fallback='<mc:Fallback><w:t>original object caption</w:t></mc:Fallback>';
  const input=modify(source('D138'),main,doc=>{
    const changed=doc.replace('prstGeom prst="rightArrow"','prstGeom prst="'+preset+'"');
    return alternate?changed.replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/u,
      s=>'<mc:AlternateContent><mc:Choice Requires="'+s.match(/<([\w.-]+):wsp\b/u)[1]+'">'+s+'</mc:Choice>'+fallback+'</mc:AlternateContent>'):changed;
  });
  await trial('GE-04','D138','preset-'+preset,input,main,s=>{
    const detail=drawing(s,'920').geometryDetail;
    const original=xml(s,main).match(/<a:prstGeom\b[\s\S]*?<\/a:prstGeom>/u)[0];
    const check=current=>{
      const item=drawing(current,'920');
      assert.equal(item.geometry,preset);
      assert.deepEqual(item.geometryDetail,detail);
      assert.equal(detail.preset,preset);
      assert.equal(detail.paths,undefined);
      assert.deepEqual(detail.adjustments.map(x=>x.formula),['val 68000','val 40000']);
      assert.deepEqual(item.unsupportedShapePresets,[preset]);
      assert.deepEqual(diagnostics(current),[{part:main,code:'unsupported-shape-preset',drawingId:'920',preset,recovery:'source-retained'}]);
      const text=xml(current,main);
      assert.ok(text.includes(original));
      if(alternate)assert.ok(text.includes(fallback));
      return {diagnostics:diagnostics(current),geometry:detail,alternate};
    };
    check(s);
    deny(s,'GE-04',{kind:'word.insertShape',paragraphId:s.ast().word.blocks[0].id,offset:0,geometry:preset},/geometry/u);
    return {command:{kind:'word.setImageProperties',drawingId:'920',shapeOutline:{width:3,color:'#247135'}},verify(current){
      assert.equal(drawing(current,'920').stroke,'#247135');
      return check(current);
    }};
  });
}
// Control for false positives, including the upArrow missing from the 2016 annex.
const known=Object.keys(drawingShapePresets);
const catalog=modify(source('D138'),main,text=>text.replace(
  /<w:p w14:paraId="00009202">[\s\S]*?<\/w:p>/u,template=>known.map((preset,index)=>template
    .replace('00009202',(0x20000000+index).toString(16).toUpperCase())
    .replace('id="920"','id="'+(2000+index)+'"')
    .replace('prst="rightArrow"','prst="'+preset+'"')
    .replace(/<a:avLst>[\s\S]*?<\/a:avLst>/u,'<a:avLst/>')).join('')));
const control=open(summary.sources.D138.name,catalog);
assert.deepEqual(diagnostics(control),[]);
const matched=control.ast().word.blocks.flatMap(b=>(b.runs??[])
  .filter(r=>Number(r.image?.drawingId)>=2000).map(r=>r.image.geometry));
assert.deepEqual(matched,known);
assert.ok(known.includes('upArrow'));
summary.knownPresets={checked:known.length,unknownDiagnostics:0};
control.close();
const arrow=modify(source('D138'),main,doc=>doc.replace('prstGeom prst="rightArrow"','prstGeom prst="upArrow"'));
await trial('GP-046','D138','preset-standard-upArrow',arrow,main,s=>{
  const shape=current=>drawing(current,'920');
  const detail=shape(s).geometryDetail;
  assert.equal(shape(s).geometry,'upArrow');
  assert.deepEqual(diagnostics(s),[]);
  assert.equal(detail.paths.length,1);
  return {command:{kind:'word.setImageProperties',drawingId:'920',shapeOutline:{width:3,color:'#247135'}},verify(current){
    assert.equal(shape(current).stroke,'#247135');
    assert.equal(shape(current).geometry,'upArrow');
    assert.deepEqual(shape(current).geometryDetail,detail);
    assert.ok(xml(current,main).includes('prstGeom prst="upArrow"'));
    return {geometry:shape(current).geometry,diagnostics:diagnostics(current)};
  }};
});
const command=(s,geometry)=>({kind:'word.insertShape',geometry,afterParagraphId:s.ast().word.blocks[0].id,
  placement:'floating',width:100,height:160,horizontalOffset:44,verticalOffset:67});
const blank=Buffer.from(createBlankDocx());
const shapeSession=open('Arrow.docx',blank);
shapeSession.apply(command(shapeSession,'triangle'));
const imported=modify(shapeSession.save(),main,doc=>doc.replace('prst="triangle"','prst="upArrow"'));
shapeSession.close();
const checkArrow=current=>{
  const shape=drawing(current,'1'),model=shape.geometryDetail;
  assert.equal(shape.geometry,'upArrow');
  assert.deepEqual(diagnostics(current),[]);
  assert.deepEqual([shape.placement,shape.width,shape.height,shape.horizontalOffset,shape.verticalOffset],['floating',100,160,44,67]);
  assert.equal(model.paths.length,1);
  const outline=model.paths[0].d;
  assert.equal(outline,'M 0 635000 L 635000 0 L 1270000 635000 L 952500 635000 L 952500 2032000 L 317500 2032000 L 317500 635000 Z');
  const handles=model.handles.map(h=>[h.x,h.y]);
  assert.deepEqual(handles,[[317500,2032000],[0,635000]]);
  const connections=model.connections.map(site=>[site.x,site.y,site.degrees]);
  assert.deepEqual(connections,[[635000,0,270],[0,635000,180],[635000,2032000,90],[1270000,635000,0]]);
  assert.deepEqual(model.textBounds,{left:317500,top:317500,right:952500,bottom:2032000});
  assert.ok(xml(current,main).includes('prst="upArrow"'));
  return {outline,handles,connections,textBounds:model.textBounds};
};
await trial('GP-046','blank','arrow-create',blank,main,s=>({command:command(s,'upArrow'),verify:checkArrow}));
await trial('GP-046','blank','arrow-import',imported,main,s=>{
  checkArrow(s);
  return {command:{kind:'word.insertParagraph',afterParagraphId:s.ast().word.blocks[0].id,text:'Adjacent paragraph'},verify:checkArrow};
});
for(const {name,sha256} of Object.values(summary.sources))assert.equal(hash(readFileSync(join(root,name))),sha256);
assert.equal(buildId(),summary.build);
report();
