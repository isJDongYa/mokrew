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
import { installed, buildId, documentCheck } from '../../document-check.mjs';
import { loadIsoCatalog } from '../../check-docx-iso-catalog.mjs';
const files=documentCheck('docx', 'locked-canvas');
const out=files.output;
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {tableCases} from './canvas-table-cases.mjs';
import {wpCases} from './canvas-wp-cases.mjs';
import {canvasCases} from './locked-canvas-cases.mjs';

const source=resolve(files.root,'__echoink_document_fixtures__');
const file='word/document.xml',rels='word/_rels/document.xml.rels',mime='[Content_Types].xml';
const name='docx-75-locked-canvas-strict.docx',tile='word/media/observation-tile.png',music='word/media/cue.wav';
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const build=buildId;
const serialize=parts=>Buffer.from(zipSync(parts,{level:1,mtime:new Date(2025,0,1)}));
const picture=xml=>xml.match(/<w:drawing>.*?<\/w:drawing>/su)?.[0];
const marker='Drawing review recorded.';
const mimeType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
function soundParts(model,cue){
  const links=strFromU8(model[rels]);
  const ns=links.match(/Type="(.*?relationships)\/image"/u)[1];
  const extra='<Relationship Id="rSound" Type="'+ns+'/audio" Target="media/cue.wav"/>'+
    '<Relationship Id="rNote" Type="'+ns+'/hyperlink" Target="media/observation-tile.png"/>';
  return {...model,[music]:new Uint8Array(cue),[rels]:strToU8(links.replace('</Relationships>',extra+'</Relationships>')),
    [mime]:strToU8(strFromU8(model[mime]).replace('</Types>','<Override PartName="/'+music+'" ContentType="audio/wav"/></Types>'))};
}
function refuse(s,command){
  const prior=s.ast(),state=s.state(),bytes=s.save();
  assert.throws(()=>s.apply(command),/not found|locked|read.only|not editable/iu);
  assert.equal(s.ast(),prior);assert.deepEqual(s.state(),state);assert.deepEqual(s.save(),bytes);
}
const ink='customXml/tidal-ink.xml',donor='docx-70-archived-gate-markings.docx';
function inkParts(model,bytes){
  const links=strFromU8(model[rels]);
  const ns=links.match(/Type="(.*?relationships)\/image"/u)[1];
  const extra='<Relationship Id="rTidalInk" Type="'+ns+'/customXml" Target="../customXml/tidal-ink.xml"/>';
  return {...model,[ink]:bytes,[rels]:strToU8(links.replace('</Relationships>',extra+'</Relationships>')),
    [mime]:strToU8(strFromU8(model[mime]).replace('</Types>','<Override PartName="/'+ink+'" ContentType="application/inkml+xml"/></Types>'))};
}
async function trial(test,family,input,template,iso) {
  const {name,ids,error,reads,xml,audio,wp,label}=test;
  const row={family,name,ids,error,reads,audio,wp,label,relaxed:test.relaxed,stages:{}};
  const focus=picture(xml);
  assert.ok(focus);
  let s;
  async function cold(stage,bytes) {
    s?.close();
    const path=join(out,[family,name,stage].join('-')+'.docx');
    writeFileSync(path,bytes);
    const data=readFileSync(path);
    s=open(path,data);
    assert.deepEqual(s.save(),data);
    const doc=s.ast().word;
    assert.equal(doc.documentFamily,family);
    if(wp)assert.equal(!!doc.blocks[0].runs[0].bold,stage==='saved');
    else assert.equal(doc.blocks.some(b=>b.text===marker),stage==='saved');
    const parts=unzipSync(data);
    const actual=strFromU8(parts[file]);
    assert.equal(picture(actual),focus);
    if(stage==='input')assert.equal(actual,xml);
    const stamp={file:digest(bytes),body:digest(parts[file]),drawing:digest(focus),source:digest(parts[tile]),relations:digest(parts[rels]),
      ...(wp?{ink:digest(parts[ink])}:{}),...(audio?{audio:digest(parts[music])}:{})};
    for(const part of Object.keys(template))if(part!==file)assert.deepEqual(parts[part],template[part],part);
    for(const [edition,engine]of [['v2016',s],['v2026',iso]]){
      if(!engine)continue;
      const result=edition==='v2016'?await s.validateSchema(undefined,file):
        engine.validateOoxmlSchema(new Map([[file,parts[file]]]),[{path:file,contentType:mimeType}],family);
      assert.equal(result.checkedParts,1);
      const issues=stamp[edition]=result.issues.map(i=>i.xpath);
      const expected=error&&!(test.relaxed&&edition==='v2026');
      assert.equal(issues.length>0,!!expected,edition+' '+JSON.stringify(result.issues.slice(0,1)));
      if(expected)assert.ok(issues.some(path=>path.includes(error)),error+' vs '+issues);
      if(stage==='saved')assert.deepEqual(issues,row.stages.input[edition]);
    }
    if(test.relaxed) {
      const item=s.read({scope:'drawings',id:'75'}).word.item;
      assert.equal(item.drawingKind,'retained');assert.equal(item.access,'preserve');
      stamp.retained={id:item.id,part:item.partPath,uri:item.graphicUri,access:item.access};
    }
    if(reads){
      const view=doc.blocks.find(b=>b.drawingKind===(wp?'shape-group':'locked-canvas')&&b.drawingId==='75');
      assert.ok(view);
      if(label){
        const group=view.group.items[0];
        const labels=group.items.map(m=>m.label?.text).filter(Boolean);
        assert.ok(labels.includes(label),JSON.stringify(labels));
        stamp.label=label;
      }
      const items=view.group.drawingOptions;
      assert.equal(items.length,new Set(items.map(x=>x.key)).size);
      assert.ok(items.every(x=>x.readOnly));
      stamp.items=[];
      for(const field of reads){
        const index=items.findIndex(item=>item.key===field.key);
        assert.ok(index>=0,'missing '+field.key);
        const object=s.read({scope:'drawings',id:'75',offset:index,limit:1}).word.item;
        // Only an inline Word group exposes member transforms. Its drawing
        // option fields and the locked canvas stay read-only in every page.
        assert.equal(view.group.kind,wp?'shape-group':'locked-canvas');
        assert.equal(object.access,wp?'editable':'read-only');
        assert.deepEqual(object.operations,wp?['word.transformGroupMembers']:[]);
        const page=object.group.drawingOptions;
        assert.equal(page.total,items.length);assert.equal(page.items.length,1);
        const item=page.items[0];assert.deepEqual(item,items[index]);
        assert.equal(item.value,field.expected,field.key);
        assert.equal(item.issue,field.issue);
        assert.equal(!!item.defaulted,!!field.defaulted);
        if(field.unit)assert.equal(item.unit,field.unit);
        stamp.items.push(item);
      }
      if(stage==='saved')assert.deepEqual(stamp.items,row.stages.input.items);
    }
    row.stages[stage]=stamp;
  }
  try{
    await cold('input',input);
    if(!error){
      refuse(s,{kind:'word.updateDrawing',drawingId:'75',fillColor:'#FFFF00'});
      refuse(s,{kind:'word.setImageProperties',drawingId:'104',width:124});
      row.denied=['word.updateDrawing 75','word.setImageProperties 104'];
    }
    const before=s.ast();
    const result=s.apply(wp?{kind:'word.setRunFormat',paragraphId:before.word.blocks[0].id,
      startOffset:0,endOffset:6,format:{bold:true}}:{kind:'word.insertParagraph',text:marker});
    assert.equal(result.changed,true);assert.deepEqual(result.changedParts,[file]);
    const after=s.ast(),saved=s.save();
    assert.ok(s.undo());assert.equal(s.ast(),before);assert.deepEqual(s.save(),input);
    assert.ok(s.redo());assert.equal(s.ast(),after);assert.deepEqual(s.save(),saved);
    await cold('saved',saved);
    assert.notEqual(row.stages.input.body,row.stages.saved.body);
    assert.equal(row.stages.input.drawing,row.stages.saved.drawing);
    return row;
  }finally{s?.close()}
}
const smoke=/^(?:original|lock-spLocks-default|lock-picLocks-noCrop|frame-graphic|group-unexpected|text-no-body|graphic-wrong-place|tbl-all-properties|tbl-background-ref|tbl-wrong-host|tbl-all-slots|wp-text|wp-inverted|wp-ink-default|wp-frame)$/u;
async function checkLockedCanvas(iso){

  const sourcePath=join(source,'docx',name);
  const pristine=readFileSync(sourcePath);
  writeFileSync(join(out,name),pristine);
  const strict=readFileSync(join(out,name));
  assert.ok(digest(strict).startsWith('878d53aece09'));
  const doc=open(join(out,name),strict);let transitional;
  const convert=await doc.convertConformance('transitional',bytes=>{transitional=bytes});
  assert.ok(convert.ready);doc.close();
  const summary={build:build(),sample:digest(strict),converted:digest(transitional),editions:iso?.expected,cases:[],errors:[]};
  const dump=()=>writeFileSync(join(out,'locked.json'),JSON.stringify(summary,null,2)+'\n');
  let cue,donated;
  for(const [family,original]of Object.entries({strict,transitional})){
    const parts=unzipSync(original);
    const xml=strFromU8(parts[file]);
    const groups={canvas:canvasCases,table:tableCases,wp:wpCases};
    const group=process.env.MOKREW_CANVAS_GROUP;
    if(group)assert.ok(Object.hasOwn(groups,group));
    const all=(group?[groups[group]]:Object.values(groups)).flatMap(run=>run({xml,family}));
    assert.equal(new Set(all.map(t=>t.name)).size,all.length);
    const pattern=process.env.MOKREW_CANVAS_CASES;
    const subset=all.filter(t=>pattern?new RegExp(pattern,'u').test(t.name):iso||smoke.test(t.name));
    assert.ok(subset.length);console.log(family,subset.length,'of',all.length);
    for(const test of subset){
      if(test.audio&&!cue){
        const audioPath=join(source,'pdf','clip-70-harbor.wav');
        writeFileSync(join(out,'cue.wav'),readFileSync(audioPath));
        cue=readFileSync(join(out,'cue.wav'));
        assert.equal(digest(cue),'c5d5bd13db39eed5ba5c6732e1e80bb4525eede7aabb488766210b5dc57c6a46');
        summary.cue=digest(cue);
      }
      if(test.wp&&!donated){
        writeFileSync(join(out,donor),readFileSync(join(source,'docx',donor)));
        const sourceBytes=readFileSync(join(out,donor));
        summary.donor=digest(sourceBytes);assert.ok(summary.donor.startsWith('20d6721f2d34'));
        donated=unzipSync(sourceBytes,{filter:f=>f.name===ink})[ink];
        assert.ok(donated);
      }
      const template=test.wp?inkParts(parts,donated):test.audio?soundParts(parts,cue):parts;
      const input=test.name==='original'?original:serialize({...template,[file]:strToU8(test.xml)});
      try{summary.cases.push(await trial(test,family,input,template,iso))}
      catch(error){
        console.error(family,test.name,error.message.slice(0,160));
        summary.errors.push({family,name:test.name,error:error.message.slice(0,160),at:error.stack.split('\n').find(s=>s.includes('/scripts/'))});
        if(summary.errors.length>=15){dump();throw error}
      }
    }
    dump();
  }
  assert.deepEqual(readFileSync(sourcePath),pristine);
  if(donated)assert.equal(digest(readFileSync(join(source,'docx',donor))),summary.donor);
  if(cue)assert.deepEqual(readFileSync(join(source,'pdf','clip-70-harbor.wav')),cue);
  assert.equal(summary.errors.length,0);assert.equal(build(),summary.build);
  console.log(summary.build,summary.cases.length,'canvas cases');
}
const archives=process.env.MOKREW_DOCX_ISO_SCHEMAS;
await checkLockedCanvas(archives ? await loadIsoCatalog(archives) : undefined);
