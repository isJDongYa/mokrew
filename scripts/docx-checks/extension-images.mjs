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
import { buildId, installed, packageFile } from '../document-check.mjs';
// EX-05 and MC-04. Inputs are the two native outputs of check-docx-vector-icons,
// produced from the same verified sources. Damage only derivatives.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,posix} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {createCanvas,loadImage} from '@napi-rs/canvas';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { OOXML_NAMESPACE: ns,SUPPORTED_DOCX_NAMESPACES: app } = await installed('document/dist/opc/ooxml/namespaces.js');
const { opcPartComparisonKey } = await installed('document/dist/opc/opc/package.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
import {inspectPart,sha} from '../docx-extension-records.mjs';
import {capture,independent} from '../check-docx-compile-inputs.mjs';

const [,,root,generated,iso,out]=process.argv;
assert.ok(root&&generated&&iso&&out,'Expected test1, native vector outputs, ISO catalog and new output directory');
mkdirSync(out);

const report={tree:buildId(),controls:[],actions:[],inputs:[]};
const read=name=>readFileSync(join(root,'__echoink_document_fixtures__','docx',name));
const pack=values=>zipSync(values,{mtime:new Date(2001,0,1)});
const svgName='docx-96-intake-signal.svg',svg=read(svgName);
assert.equal(sha(svg),'1e8ea59db482651c2526428f1fef0b0fcca6d7a7c1582dc2a546d4ce5def0a2a');
const next=Buffer.from(svg.toString().replace(/stop-color="#[a-f0-9]+"/gu,'stop-color="#C0504D"'));
assert.notEqual(sha(svg),sha(next));
const canvas=createCanvas(320,200);
canvas.getContext('2d').drawImage(await loadImage(next),0,0,320,200);
const raster=canvas.toBuffer('image/png');
const saved=(name,bytes)=>{
  const path=join(out,name+'.docx');
  writeFileSync(path,bytes,{flag:'wx'});
  const disk=readFileSync(path);
  assert.equal(sha(disk),sha(bytes));
  return disk;
};
const sources=[
  ['D050','strict','docx-37-canal-service-notice-strict.docx','ba21a2ff9e70d54fbfa2a7ae71ba7e0aa0c72ab8eff1619dcf54b3dc9bc15a90'],
  ['D144','transitional','docx-96-water-shift-icon-legend.docx','d08889c4ae2a42c82a1a52a9490072bef0a9efe66ca45ff3c4c7dfd2a9ebc00a'],
];
const match=(a,b)=>opcPartComparisonKey(a)===opcPartComparisonKey(b);
const icon=s=>{
  const rows=s.read({scope:'drawings'}).word;
  assert.equal(rows.total,rows.items.length);
  return rows.items.map(({id})=>s.read({scope:'drawings',id}).word.item).find(d=>d.alt==='Intake signal');
};
const overrides=(s,part)=>Object.entries(s.ast().container.contentTypes.overrides)
  .filter(([name])=>match(name.slice(1),part)).map(([,type])=>type);
const imageTypes=(s,part)=>s.ast().container.parts.filter(p=>p.path===part).map(p=>p.contentType);
function imageLinks(s){
  return s.ast().container.relationshipSets.find(r=>r.sourcePart===s.ast().mainPart.path)
    .relationships.filter(r=>r.type.endsWith('/image'));
}
function checkPic(s,expected,missing){
  const item=icon(s);
  assert.equal(item.id,expected.id);
  assert.deepEqual([item.width,item.height],[96,60]);
  const {vector,preview}=item.pictureSources;
  for(const [side,source] of Object.entries({vector,preview})){
    const bad=side===missing,prior=expected.pictureSources[side];
    assert.equal(source.issue,bad?'missing-part':undefined);
    if(missing){
      assert.equal(source.relationshipId,prior.relationshipId);
      assert.equal(source.partPath,prior.partPath);
    }
    const related=imageLinks(s).find(r=>r.id===source.relationshipId);
    assert.equal(related.targetMode,'Internal');
    assert.equal(related.resolvedTarget,source.partPath);
    assert.deepEqual(imageTypes(s,source.partPath),bad?[]:[side==='vector'?'image/svg+xml':'image/png']);
    if(bad)assert.ok(s.ast().container.missingTargets.some(m=>m.id===source.relationshipId));
  }
  assert.equal(item.resourceId,missing==='vector'?preview.partPath:vector.partPath);
  assert.equal(item.pictureUnavailable,undefined);
  if(!missing)assert.deepEqual([item.vectorResourceId,item.fallbackResourceId],[vector.partPath,preview.partPath]);
  assert.equal(s.state().format,'docx');
  return item;
}
function controls({id,name,main,family,parts}){
  const label=family==='strict'?'Strict':'Transitional';
  const catalog=readFileSync(join(iso,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
  const picture=family==='strict'?ns.strictPicture:ns.picture;
  const custom='urn:docx:test:feature',uri='urn:docx:test:detail';
  const original=strFromU8(parts[main]);
  const foreign='<t:point xmlns:t="'+custom+'" t:unit="pt">2</t:point>';
  const malformed='<pic:pic xmlns:pic="'+picture+'"/>';
  // The general MC namespace list and support for a specific host are
  // distinct. The SVG payload has a dedicated DrawingML reader.
  assert.ok(!app.has(custom)&&app.has(picture));
  for(const [caseName,attribute,payload,issue] of [
    ['empty',true,''],['one',true,foreign],['two',true,foreign.repeat(2)],
    ['known-invalid',true,malformed,'pic'],['missing-uri',false,foreign,'uri'],
  ]){
    const sibling='<a:ext'+(attribute?' uri="'+uri+'"':'')+'>'+payload+'</a:ext>';
    const fixture=original.replace('</a:extLst>',sibling+'</a:extLst>');
    assert.notEqual(fixture,original);
    const modified={...parts,[main]:strToU8(fixture)};
    const record=inspectPart(modified[main],family);
    const ext=record.hosts.filter(h=>h.element[1]==='ext');
    assert.equal(ext.length,2);
    assert.equal(ext[0].uri,'{96DAC541-7B7A-43D3-8B79-37D633B846F1}');
    assert.deepEqual(ext[0].children,[{name:[ns.drawingSvg,'svgBlip'],known:app.has(ns.drawingSvg)}]);
    assert.equal(ext[1].uri,attribute?uri:undefined);
    if(payload)assert.ok(ext[1].children.every(c=>c.known===(issue==='pic')));
    for(const [edition,iso2026] of [['E',undefined],['I',catalog]]){
      const archive=iso2026??readFileSync(join(packageFile('document/assets/ooxml-schemas'),
        'OfficeOpenXML-XMLSchema-'+label+'.zip'));
      const schema=strFromU8(unzipSync(archive)['dml-main.xsd']);
      const declaration=schema.match(/<xsd:complexType name="CT_OfficeArtExtension">[^]*?<\/xsd:complexType>/u)?.[0];
      assert.match(declaration,/<xsd:any processContents="lax" minOccurs="0" maxOccurs="unbounded"/u);
      assert.match(declaration,/<xsd:attribute name="uri" type="xsd:token" use="required"/u);
      const check=validateOoxmlSchema(new Map(Object.entries(modified)),[{path:main,
        contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'}],family,undefined,{iso2026});
      assert.equal(check.checkedParts,1);
      assert.equal(check.invalidParts,issue?1:0,id+' '+caseName+' '+JSON.stringify(check.issues));
      if(issue==='uri')assert.match(check.issues[0].detail,/uri/u);
      if(issue==='pic')assert.ok(check.issues.some(i=>i.xpath.endsWith('/pic:pic')));
      report.controls.push({id,caseName,edition,declaration:sha(declaration),archive:sha(archive),ext,issues:check.issues});
    }
    const input=pack(modified),doc=open(name,input);
    try{
      assert.equal(icon(doc).resourceId,icon(doc).vectorResourceId);
      assert.ok(doc.apply({kind:'word.insertParagraph',text:'Review image extension.'}).changed);
      const {bytes}=independent(capture(doc));
      for(const [mode,value] of Object.entries(bytes)){
        const data=saved([id,caseName,mode].join('-'),value);
        const fresh=inspectPart(unzipSync(data)[main],family);
        assert.deepEqual(fresh.hosts,record.hosts);
        assert.deepEqual(fresh.payloads,record.payloads);
        const cold=open(name,data);
        try{assert.deepEqual(icon(cold),icon(doc))}finally{cold.close()}
      }
    }finally{doc.close()}
  }
}

function escaped(context){
  const {main}=context,parts={...context.parts};
  const expected=structuredClone(context.expected),prior=expected.pictureSources.vector.partPath;
  const basename=posix.basename(prior),replacement='caf%C3%A9.svg';
  const path=posix.join(posix.dirname(prior),replacement);
  const rels=posix.join(posix.dirname(main),'_rels',posix.basename(main)+'.rels');
  parts[rels]=strToU8(strFromU8(parts[rels]).replace(basename,replacement));
  parts['[Content_Types].xml']=strToU8(strFromU8(parts['[Content_Types].xml']).replace(basename,'CAF%c3%a9.svg'));
  parts[path]=parts[prior];
  delete parts[prior];
  expected.pictureSources.vector.partPath=path;
  return {...context,id:context.id+'-escaped',parts,expected,escaped:true};
}

function damaged({id,name,expected,parts,main,escaped},missing,action,shared=false){
  const key=[id,missing,action,shared?'shared':'sole'].join('-');
  const absent=expected.pictureSources[missing],borrowed=missing==='vector'?'preview':'vector';
  const removed=absent.partPath,retained=expected.pictureSources[borrowed].partPath;
  const input={...parts},types='[Content_Types].xml';
  delete input[removed];
  const sibling='other/'+posix.basename(removed);
  if(missing==='vector'){
    input[sibling]=svg;
    input[types]=strToU8(strFromU8(parts[types]).replace('</Types>',
      '<Override PartName="/'+sibling+'" ContentType="image/svg+xml"/></Types>'));
  }
  const links=posix.join(posix.dirname(main),'_rels',posix.basename(main)+'.rels');
  if(shared){
    // A second relationship owns the missing resource, using an equivalent
    // part name. The same file name in another directory is independent.
    const xml=strFromU8(parts[links]);
    const relative=posix.relative(posix.dirname(main),removed);
    const alias=escaped?relative.replace('caf%C3%A9.svg','CAFE%CC%81.svg'):relative.replace('/docx-', '/DOCX-');
    assert.notEqual(alias,relative);
    assert.ok(match(alias,relative));
    const type=xml.match(/Type="([^"]+\/image)"/u)[1];
    input[links]=strToU8(xml.replace('</Relationships>',
      '<Relationship Id="rKeep" Type="'+type+'" Target="'+alias+'"/></Relationships>'));
  }
  const packed=saved(key+'-input',pack(input));
  const doc=open(name,packed);
  const row={key,main,hash:sha(packed),removed,retained,shared,outputs:[]};
  try{
    const loaded=doc.ast(),before=checkPic(doc,expected,missing);
    row.diagnostics=loaded.container.missingTargets;
    assert.equal(row.diagnostics.length,shared?2:1);
    assert.equal(sha(doc.readPart(retained)),sha(parts[retained]));
    assert.equal(loaded.container.missingTargets[0].id,absent.relationshipId);
    if(missing==='vector')assert.deepEqual(overrides(doc,removed),['image/svg+xml']);
    const command=action==='append'?{kind:'word.insertParagraph',text:'Inspect the remaining image.'}:
      action==='delete'?{kind:'word.deleteDrawing',drawingId:expected.id}:
      {kind:'word.replaceImage',drawingId:expected.id,fileName:'updated.svg',mimeType:'image/png',
        svgBase64:next.toString('base64'),base64:raster.toString('base64')};
    assert.ok(doc.apply(command).changed,key);
    const changed=doc.ast();
    assert.ok(doc.undo());assert.equal(doc.ast(),loaded);assert.deepEqual(icon(doc),before);
    assert.ok(doc.redo());assert.equal(doc.ast(),changed);
    const {bytes}=independent(capture(doc));
    for(const [mode,buffer] of Object.entries(bytes)){
      const value=saved(key+'-'+mode,buffer),archive=unzipSync(value);
      const cold=open(name,value);
      try{
        const container=cold.ast().container;
        assert.ok(!(removed in archive));
        if(missing==='vector'){
          assert.equal(sha(archive[sibling]),sha(svg));
          assert.deepEqual(overrides(cold,sibling),['image/svg+xml']);
          assert.deepEqual(overrides(cold,removed),shared||action==='append'?['image/svg+xml']:[],key+' old media type');
        }
        if(action==='append'){
          assert.deepEqual(checkPic(cold,expected,missing),before);
          assert.equal(sha(archive[retained]),sha(parts[retained]));
          assert.ok(cold.ast().word.blocks.some(b=>b.text===command.text));
          assert.deepEqual(container.missingTargets.map(t=>t.id),[absent.relationshipId]);
        }else{
          assert.deepEqual(container.missingTargets.map(t=>t.id),shared?['rKeep']:[]);
          assert.ok(!imageLinks(cold).some(r=>r.id===absent.relationshipId));
          assert.ok(!(retained in archive));
          if(shared)assert.ok(imageLinks(cold).some(r=>r.id==='rKeep'&&match(r.resolvedTarget,removed)));
          if(action==='delete')assert.equal(icon(cold),undefined);
          else{
            const item=checkPic(cold,expected);
            assert.equal(sha(archive[item.vectorResourceId]),sha(next));
            assert.equal(sha(archive[item.fallbackResourceId]),sha(raster));
            assert.deepEqual(overrides(cold,item.vectorResourceId),['image/svg+xml']);
          }
        }
        assert.equal(cold.state().format,'docx');
        row.outputs.push({mode,hash:sha(value),remaining:container.missingTargets,links:imageLinks(cold),
          display:icon(cold)?.resourceId,priorType:overrides(cold,removed)});
      }finally{cold.close()}
    }
    report.actions.push(row);
  }finally{doc.close()}
}

for(const [id,family,name,digest] of sources){
  assert.equal(sha(read(name)),digest);
  const path=join(generated,'native-svg-'+name),original=readFileSync(path);
  const parts=unzipSync(original),doc=open(name,original);
  try{
    const expected=checkPic(doc,icon(doc));
    const main=doc.ast().mainPart.path;
    assert.equal(sha(parts[expected.vectorResourceId]),sha(svg));
    assert.notEqual(sha(parts[expected.fallbackResourceId]),sha(raster));
    assert.deepEqual(doc.ast().container.missingTargets,[]);
    report.inputs.push({id,family,name,digest,generated:sha(original),main,
      vector:sha(svg),preview:sha(parts[expected.fallbackResourceId])});
    const context={id,family,name,main,parts,expected};
    controls(context);
    for(const missing of ['vector','preview']){
      for(const action of ['append','replace','delete'])damaged(context,missing,action);
    }
    damaged(context,'vector','replace',true);
    for(const shared of [false,true])damaged(escaped(context),'vector','replace',shared);
  }finally{doc.close()}
  assert.equal(sha(readFileSync(path)),sha(original));
  assert.equal(sha(read(name)),digest);
}
assert.equal(report.tree,buildId());
assert.equal(sha(read(svgName)),sha(svg));
assert.equal(report.controls.length,20);
assert.equal(report.actions.length,18);
writeFileSync(join(out,'images.json'),JSON.stringify(report,null,2)+'\n',{flag:'wx'});
console.log('20 wildcard controls, 18 damage/edit scenarios, two independent writers.');
