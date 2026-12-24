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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {editionInputs,readSource,main,settings,sha} from '../docx-edition-inputs.mjs';

const checkFiles = documentCheck('docx', 'permission-markers');
// WM-27. Generated D133 copies exercise only public, expressly editable text.
// Negative XSD samples are read-only and never sent to an editing command.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const root=checkFiles.root,out=checkFiles.output;
const source=readSource(root),report={tree:buildId(),source:sha(source),edits:[],schema:[],pairs:[]};
const bases=[...editionInputs(source)].filter(row=>row.label==='nlCheck-none');
const run=text=>'<w:r><w:t>'+text+'</w:t></w:r>';
const start=(id,attr)=>'<w:permStart w:id="'+id+'" '+attr+'/>';
const end=id=>'<w:permEnd w:id="'+id+'"/>';
const proof=type=>'<w:proofErr w:type="'+type+'"/>';
const everyone='w:edGrp="everyone"';
const body='<w:p>'+start('0','w:ed="OtherReviewer"')+run('A')+end('0')+start('1',everyone)+run('Write')+end('1')+
  start('2','w:ed="TeamReviewer"')+run('Named')+end('2')+
  proof('spellStart')+run('Speling')+proof('spellEnd')+proof('gramStart')+run('it are')+proof('gramEnd')+'</w:p>'+
  '<w:p>'+start('3','w:edGrp="editors"')+run('From')+'</w:p><w:p>'+run('To')+end('3')+'</w:p>'+
  '<w:tbl><w:tblPr/><w:tblGrid>'+'<w:gridCol w:w="1200"/>'.repeat(3)+'</w:tblGrid>'+
  [0,1].map(r=>'<w:tr>'+[0,1,2].map(c=>'<w:tc><w:p>'+
    (r===0&&c===1?start('4','w:edGrp="contributors" w:colFirst="1" w:colLast="2"'):'')+
    run('C'+r+c)+(r===1&&c===2?end('4'):'')+'</w:p></w:tc>').join('')+'</w:tr>').join('')+
  '</w:tbl><w:p/>';
function fixture(base,content){
  const parts=unzipSync(base.bytes);
  parts[main]=strToU8(strFromU8(parts[main]).replace('<w:p/>',content));
  parts[settings]=strToU8(strFromU8(parts[settings]).replace(base.fragment,'<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'));
  return zipSync(parts,{mtime:new Date(2001,0,1)});
}

after(()=>{
  assert.equal(sha(readSource(root)),report.source);
  writeFileSync(join(out,'markers.json'),JSON.stringify(report,null,2)+'\n');
});
function markers(data){
  return strFromU8(unzipSync(data)[main]).match(/<w:(?:permStart|permEnd|proofErr)\b[^>]*\/>/gu);
}
function check(s,text){
  const w=s.ast().word,guard=w.settings.documentProtection;
  assert.equal(guard.edit,'readOnly');assert.equal(guard.enforcement,true);
  const p=w.blocks[0],table=w.blocks.find(b=>b.type==='table');
  assert.equal(s.read({scope:'paragraph',id:p.id}).word.text,'A'+text+'NamedSpelingit are');
  const point=(p,offset)=>({paragraphId:p.id,offset});
  const cell=(r,c)=>table.rows[r].cells[c].blocks[0];
  const expected=[
    ['0',undefined,'OtherReviewer',undefined,undefined,point(p,0),point(p,1)],
    ['1','everyone',undefined,undefined,undefined,point(p,1),point(p,1+text.length)],
    ['2',undefined,'TeamReviewer',undefined,undefined,point(p,1+text.length),point(p,6+text.length)],
    ['3','editors',undefined,undefined,undefined,point(w.blocks[1],0),point(w.blocks[2],2)],
    ['4','contributors',undefined,1,2,point(cell(0,1),0),point(cell(1,2),3)]];
  assert.deepEqual(w.editableRanges.map(r=>[r.id,r.group,r.editor,r.colFirst,r.colLast,r.start,r.end]),expected);
  return w.editableRanges;
}
for(const base of bases)test('WM-27 '+base.family+' preserves permissions and proof markers while editing adjacent text',async()=>{
  for(const [ordinal,first,last,value,expected,paper] of [
    [1,2,4,'inside','Winsidete',false],[2,1,6,'New','New',true],
    [3,6,6,'!','Write!',true],[4,1,1,'接','接Write',false],[5,1,6,'','',true]]){
    const bytes=fixture(base,body),name=base.family+'-'+ordinal+'.docx',s=open(name,bytes);
    const schema=await s.validateSchema();
    assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
    const before=check(s,'Write'),ast=s.ast();
    const command={kind:'word.editTextSelection',paragraphId:ast.word.blocks[0].id,startOffset:first,endOffset:last,text:value};
    if(paper)command.expectedLength=ast.word.blocks[0].text.length;
    assert.equal(s.apply(command).changed,true);
    const next=s.ast();check(s,expected);
    assert.ok(s.undo());assert.strictEqual(s.ast(),ast);check(s,'Write');
    assert.ok(s.redo());assert.strictEqual(s.ast(),next);check(s,expected);
    const saved=s.save();s.close();
    writeFileSync(join(out,name),saved);
    const data=readFileSync(join(out,name));
    const reopened=open(name,data);
    const ranges=check(reopened,expected);
    assert.deepEqual(markers(data),markers(bytes));
    const xml=strFromU8(unzipSync(data)[main]);
    assert.match(xml,/<w:proofErr w:type="spellStart"\/><w:r[^>]*><w:t>Speling<\/w:t><\/w:r><w:proofErr w:type="spellEnd"\/>/u);
    assert.match(xml,/<w:proofErr w:type="gramStart"\/><w:r[^>]*><w:t>it are<\/w:t><\/w:r><w:proofErr w:type="gramEnd"\/>/u);
    const changes=Object.keys(unzipSync(data)).filter(path=>sha(unzipSync(data)[path])!==sha(unzipSync(bytes)[path]));
    assert.deepEqual(changes,[main]);
    assert.equal(sha(unzipSync(data)[settings]),sha(unzipSync(bytes)[settings]));
    assert.equal((await reopened.validateSchema()).invalidParts,0);
    report.edits.push({name,source:sha(bytes),output:sha(data),command,changes,before,ranges,markers:markers(data),protection:sha(unzipSync(data)[settings])});
    reopened.close();
  }
});

const controls=[
  ['omitted',start('A','')+end('A'),''],
  ['named',start('A','w:ed="TeamReviewer"')+end('A'),''],
  ['columns',start('A','w:colFirst="0" w:colLast="1"')+end('A'),''],
  ['start-missing-id','<w:permStart/>'+end('A'),'id'],
  ['end-missing-id',start('A','')+'<w:permEnd/>','id'],
  ['first-invalid',start('A','w:colFirst="x"')+end('A'),'colFirst'],
  ['last-invalid',start('A','w:colLast="1.2"')+end('A'),'colLast'],
  ['unknown-attr',start('A','w:notAnAttribute="x"')+end('A'),'notAnAttribute'],
  ['proof-missing','<w:proofErr/>','type'],
  ...['next','prev','bad'].flatMap(value=>['permStart','permEnd'].map(node=>[
    node+'-displaced-'+value,'<w:'+node+' w:id="A" w:displacedByCustomXml="'+value+'"/>',value==='bad'?'displacedByCustomXml':''])),
  ...['none','everyone','administrators','contributors','editors','owners','current','bad'].map(value=>[
    'group-'+value,start('A','w:edGrp="'+value+'"')+end('A'),value==='bad'?'edGrp':'']),
  ...['spellStart','spellEnd','gramStart','gramEnd','bad'].map(value=>['proof-'+value,proof(value),value==='bad'?'type':'']),
];
for(const base of bases)test('WM-27 '+base.family+' schema attributes and pairs',async()=>{
  for(const [label,content,attribute] of controls){
    const bytes=fixture(base,'<w:p>'+content+run('test')+'</w:p>'),s=open(label+'.docx',bytes);
    const ast=s.ast(),state=s.state(),result=await s.validateSchema(undefined,main);
    assert.equal(result.family,base.family);
    assert.equal(result.checkedParts,1);
    assert.equal(result.invalidParts,Number(Boolean(attribute)),label+' '+JSON.stringify(result.issues));
    if(attribute)assert.ok(result.issues.some(issue=>issue.detail.includes(attribute)),label+' '+JSON.stringify(result.issues));
    assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),state);
    report.schema.push({family:base.family,label,source:sha(bytes),invalid:result.invalidParts,
      issues:result.issues.map(issue=>({xpath:issue.xpath,detail:issue.detail}))});
    s.close();
  }
  const a=start('A','w:edGrp="editors"'),b=end('A');
  for(const [label,content] of [['start-only',a],['end-only',b],['wrong-order',b+a],['duplicate-start',a+a+b],
    ['duplicate-end',a+b+b],['mismatched',a+end('B')]]){
    const bytes=fixture(base,'<w:p>'+content+run('test')+'</w:p>'),s=open(label+'.docx',bytes);
    assert.deepEqual(s.ast().word.editableRanges,[]);
    report.pairs.push({family:base.family,label,source:sha(bytes),paired:s.ast().word.editableRanges.length});
    s.close();
  }
});
