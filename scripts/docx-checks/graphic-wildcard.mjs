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
import { installed, buildId, packageFile, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'graphic-wildcard');
// IS-03, DG-094. Run once with ECMA and in a fresh process with ISO
// attachments supplied in MOKREW_DOCX_ISO_SCHEMAS. The ISO path only
// checks XSD outcomes and never substitutes resources in an app session.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import { join } from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {loadIsoCatalog} from '../check-docx-iso-catalog.mjs';
import {main,sha} from '../docx-edition-inputs.mjs';

const root=checkFiles.root;
const out=checkFiles.output,iso=process.env.MOKREW_DOCX_ISO_SCHEMAS,dir=join(root,'__echoink_document_fixtures__','docx');
if(out)mkdirSync(out,{recursive:true});
const archives=iso??packageFile('document/assets/ooxml-schemas');
const external=iso?await loadIsoCatalog(iso):null;
const open=iso?undefined:(await installed('growth.document.docx/dist/engine/docxRuntime/session.js')).createDocxDocumentSession;
const report={tree:buildId(),edition:iso?'ISO-2026':'ECMA-2016',schemas:{},files:[],controls:[]};
const files={
  D117:['docx-75-locked-canvas-strict.docx','878d53aece09',[]],
  D136:['docx-90-spillway-separate-stories.docx','fe5ea3fba69c',['900']],
  D138:['docx-92-basin-shape-guides.docx','84b2852c8046',['920','921','922']],
  D145:['docx-97-basin-native-groups.docx','670e30226c96',['970','971']],
  D153:['mokrew-docx-visual-native-connector-20261210-01.docx','f12ca4428346',['901','902','903']],
};
for(const family of ['Strict','Transitional']){
  const archive=readFileSync(join(archives,'OfficeOpenXML-XMLSchema-'+family+'.zip'));
  const module=unzipSync(archive)['dml-main.xsd'];
  const definition=strFromU8(module).match(/<xsd:complexType name="CT_GraphicalObjectData">[\s\S]*?<\/xsd:complexType>/u)[0];
  const mode=iso?'lax':'strict';
  assert.ok(definition.includes('minOccurs="0" maxOccurs="unbounded" processContents="'+mode+'"'));
  assert.ok(definition.includes('name="uri" type="xsd:token" use="required"'));
  report.schemas[family]={sha:sha(archive),module:sha(module),mode};
}
after(()=>{if(out)writeFileSync(join(out,iso?'graphic-iso.json':'graphic-ecma.json'),JSON.stringify(report,null,2)+'\n')});
function read(id){
  const [name,prefix]=files[id],bytes=readFileSync(join(dir,name));
  assert.ok(sha(bytes).startsWith(prefix),name);
  return bytes;
}
async function validate(bytes,family,s){
  const result=external?external.validateOoxmlSchema(new Map(Object.entries(unzipSync(bytes))),
    [{path:main,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'}],family)
    :await s.validateSchema(undefined,main);
  assert.equal(result.family,family);
  assert.equal(result.checkedParts,1);
  assert.equal(result.skippedParts,0);
  return result;
}
function objects(s,id){
  const agent=s.read({scope:'drawings',limit:100}).word.items;
  const items=s.ast().word.blocks.filter(b=>b.type==='drawing');
  assert.deepEqual(items.map(x=>x.drawingId),files[id][2]);
  if(id==='D145'){
    assert.equal(agent.find(x=>x.id==='972').resourceId,'word/media/image1.png');
    assert.equal(items[1].rotation,15);
  }
  return items.map(x=>{
    const {drawingId:key,name,drawingKind,geometry,geometryDetail:g,width,height,connector,placement}=x;
    const detail=s.read({scope:'drawings',id:key,storyId:'word:story:body'}).word.item;
    assert.deepEqual([detail.id,detail.drawingKind,detail.name,detail.width,detail.height,detail.placement],
      [key,drawingKind,name,width,height,placement]);
    const baseline={
      900:['text-box',172,35,'rect'],920:['shape',150,72,'rightArrow'],921:['shape',160,90,undefined],
      922:['shape',140,42,'line'],970:['shape',125,58,'rect'],971:['shape',116,60,'rightArrow'],
      901:['shape',80,48,undefined],902:['shape',80,48,undefined],903:['shape',190,100,undefined],
    };
    assert.deepEqual([drawingKind,width,height,geometry],baseline[key]);
    if(key==='900')assert.equal(x.box.paragraphs[0].text,'Independent radio dispatch.');
    else assert.equal(g.paths.length,key==='921'?2:1);
    if(key==='920')assert.deepEqual(g.adjustments.map(a=>a.formula),['val 68000','val 40000']);
    if(key==='921')assert.deepEqual(g.adjustments.map(a=>a.formula),['val 42000','val 1800000']);
    if(['901','902'].includes(key))assert.equal(g.connections.length,2);
    if(key==='903')assert.deepEqual(connector,{start:{targetId:'901',index:0},end:{targetId:'902',index:1}});
    return {key,name,drawingKind,width,height,placement,geometry,rotation:x.rotation,kind:g?.kind,
      paths:g?.paths.length,guides:g?.guides.length,adjustments:g?.adjustments,connections:g?.connections.length,
      connector,box:x.box?.paragraphs.map(p=>p.text),geometryHash:sha(JSON.stringify(g??x.box))};
  });
}
for(const [id,[name,,ids]] of Object.entries(files)){
  const family=id==='D117'?'strict':'transitional';
  if(id!=='D117')test('IS-03 '+id+' '+report.edition,async()=>{
    const bytes=read(id),s=open?.(name,bytes);
    const initial=s?.ast(),before=s?.state();
    const v=await validate(bytes,family,s);
    assert.equal(v.invalidParts,Number(!iso));
    assert.equal(v.issueCount,iso?0:ids.length);
    const row={id,name,sha:sha(bytes),invalid:v.invalidParts,issues:v.issues,notes:v.versionDifferences};
    if(s){
      assert.strictEqual(s.ast(),initial);assert.deepEqual(s.state(),before);
      assert.ok(v.issues.every(issue=>issue.category==='structure'&&/\/a:graphicData\/[A-Za-z_][\w.-]*:wsp$/u.test(issue.xpath)));
      assert.deepEqual(v.versionDifferences,[{part:main,rule:'graphic-word-shape',ecma2016:'rejected',iso2026:'accepted'}]);
      row.objects=objects(s,id);
      const command={kind:'word.insertParagraph',text:'Graphic control'};
      assert.equal(s.apply(command).changed,true);
      const changed=s.ast();assert.ok(s.undo());assert.strictEqual(s.ast(),initial);
      assert.ok(s.redo());assert.strictEqual(s.ast(),changed);
      const saved=s.save();s.close();
      if(out)writeFileSync(join(out,id+'.docx'),saved);
      const disk=out?readFileSync(join(out,id+'.docx')):saved;
      const cold=open(name,disk);
      assert.deepEqual(objects(cold,id),row.objects);
      const again=await validate(disk,family,cold);
      assert.deepEqual(again.versionDifferences,v.versionDifferences);
      assert.deepEqual(again.issues.map(i=>i.xpath),v.issues.map(i=>i.xpath));
      assert.ok(cold.ast().word.blocks.some(b=>b.text===command.text));
      row.output=sha(disk);cold.close();
    }
    assert.equal(sha(read(id)),row.sha);
    report.files.push(row);
  });
  if(!['D117','D136'].includes(id))continue;
  test('DG-094 '+id+' '+report.edition,async()=>{
    const raw=unzipSync(read(id)),xml=strFromU8(raw[main]);
    const unknown='<u:custom xmlns:u="urn:mokrew:opaque">kept</u:custom>';
    const pic='<pic:pic xmlns:pic="'+(family==='strict'?'http://purl.oclc.org/ooxml/drawingml/picture':
      'http://schemas.openxmlformats.org/drawingml/2006/picture')+'"/>';
    for(const [label,attributes,children,invalid] of [
      ['empty','uri="urn:unknown"','',false],['missing-uri','','',true],
      ['one-unknown','uri="urn:unknown"',unknown,!iso],['two-unknown','uri="urn:unknown"',unknown.repeat(2),!iso],
      ['invalid-known','uri="urn:unknown"',pic,true],['mixed','uri="urn:unknown"',unknown+pic,true],
    ]){
      const edited=xml.replace(/<a:graphicData\b[^>]*>[\s\S]*?<\/a:graphicData>/u,
        '<a:graphicData '+attributes+'>'+children+'</a:graphicData>');
      assert.notEqual(xml,edited);
      const bytes=zipSync({...raw,[main]:strToU8(edited)},{mtime:new Date(2001,0,1)});
      const copy=open?.(name,bytes);
      const v=await validate(bytes,family,copy);
      assert.equal(v.invalidParts,Number(invalid),label+' '+JSON.stringify(v.issues));
      if(label==='missing-uri')assert.match(v.issues[0].detail,/uri/u);
      if(children.includes(pic))assert.ok(v.issues.some(issue=>issue.xpath?.endsWith('/pic:pic')),JSON.stringify(v.issues));
      if(copy){assert.deepEqual(v.versionDifferences,[]);copy.close()}
      report.controls.push({id,label,sha:sha(bytes),invalid:v.invalidParts,issues:v.issues});
    }
  });
}
