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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {cedar} from './check-docx-find-ribbon-desktop.mjs';

export {cedar};
const groups={
  cleanupText:['removeSpaces','removeLines','empty','join'],
  cleanupIndent:['indent','spaces','hang','separate'],
  cleanupStructure:['trim','blankStyle','line','insertEmpty'],
};
const id=i=>'word:para:D200010'+i;
const row=i=>'.document-body .office-page p[data-paragraph="'+id(i)+'"]';
const form='dialog.word-settings[open]';
const run=s=>'<w:r><w:t xml:space="preserve">'+s+'</w:t></w:r>';
const para=(i,runs,props='')=>'<w:p w14:paraId="D200010'+i+'">'+(props?'<w:pPr>'+props+'</w:pPr>':'')+runs+'</w:p>';
function fixture(xml) {
  const first=para(1,run('  Cedar   Well')+'<w:r><w:br/></w:r>'+run('  intake'),'<w:ind w:firstLine="480"/>');
  const list=para(4,run('  List  item'),'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
  const cell=para(5,run('  Table  cell'));
  const table='<w:tbl><w:tblPr><w:tblW w:w="3200" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>'+
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr>'+cell+'</w:tc></w:tr></w:tbl>';
  const section=para(6,run('  End  section'),'<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/>'+
    '<w:pgMar w:top="1210" w:right="1800" w:bottom="1440" w:left="1800" w:header="403" w:footer="720" w:gutter="0"/></w:sectPr>');
  const lock=para(7,'<w:sdt><w:sdtPr><w:lock w:val="sdtContentLocked"/><w:id w:val="427"/><w:text/></w:sdtPr>'+
    '<w:sdtContent>'+run('  Locked  control')+'</w:sdtContent></w:sdt>');
  return xml.replace('</w:p>','</w:p>'+first+para(2,run('　Gauge  49'))+para(3,'')+list+table+section+lock+para(8,run('Tail sample')));
}

export async function mixedCleanup(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=cedar[0];
  probe(c,name).prepare(fixture);
  const {d,t,wait,history,note}=await session(c,key,name);
  await c.resize(1810,985);await d.idle();
  const read=async()=>{
    const body=(await t.read({scope:'body',limit:70})).items;
    const table=await t.read({scope:'table',id:body.find(b=>b.type==='table').id,limit:5});
    const sections=(await t.read({scope:'overview',limit:4})).items.map(x=>x.id);
    const list=await Promise.all(body.filter(b=>b.type==='paragraph').map(async b=>{
      const {id,text,paragraphFormat,styleId,numberingId,runs}=await t.read({scope:'paragraph',id:b.id});
      return {id,text,styleId,paragraphFormat,numberingId,runs:runs.map(r=>[r.text,r.contentControl?.id,r.break?.kind])};
    }));
    const cell=await t.read({scope:'cell',id:table.items[0].cells[0].id});
    assert.equal(cell.items[0].id,id(5));
    const content=await t.read({scope:'paragraph',id:id(5)});
    return {list,sections,cell:content.text};
  };
  let state=await read(),depth=(await d.status()).cursor;
  note('source',{state});assert.equal(state.sections.length,2);
  const fixed=s=>[...s.list.filter(p=>[id(4),id(6),id(7)].includes(p.id)),...s.list.filter(p=>p.id.startsWith('word:para:000050'))];
  const protectedRows=fixed(state),originalCell=state.cell;assert.equal(originalCell,'  Table  cell');
  const at=i=>state.list.find(p=>p.id===id(i));
  const start=at(1).text,stages=groups[key];
  assert.equal(start,'  Cedar   Well\n  intake');assert.ok(at(4)&&at(6)&&at(7));
  const open=async action=>{
    await d.clickGlyph(row(1),2);await d.idle();
    await d.select(row(1),row(8),0,at(8).text.length);await d.idle();
    await d.click('.document-ribbon:not([hidden]) [data-office-tab=tools]');
    await d.tool('段落整理');await d.observe(form);
    await d.change(form+' [name=action]',action);
    const summary=await d.node(form+' .word-settings-preview','n.textContent');
    note('preview',{action,summary});
    assert.match(summary,/[1-9]\d* (?:段正文|处段落边界|个换行符)/u);
    assert.equal(await d.node(form+' [name=scope]','n.value'),'target');
    assert.equal((await d.status()).cursor,depth);
  };
  await open(stages[0]);await d.press('Escape','Escape',27);await d.idle();
  assert.deepEqual(await read(),state);
  for(const action of stages){
    const before=state;
    await open(action);await c.shot('preview-'+action);
    await d.click(form+' [type=submit]');
    await wait(depth+1);await d.idle();state=await read();
    note(action,{state});assert.deepEqual(fixed(state),protectedRows);
    assert.deepEqual(state.sections,before.sections);assert.equal(state.cell,originalCell);
    const first=at(1);
    switch(action){
      case 'removeSpaces': assert.equal(first.text,'CedarWell\nintake');break;
      case 'removeLines': assert.equal(first.text,'CedarWellintake');break;
      case 'empty': assert.ok(!at(3));break;
      case 'join': assert.equal(first.text,'CedarWellintakeGauge49');assert.ok(!at(2));break;
      case 'indent': assert.equal(first.paragraphFormat.firstLineChars,2);break;
      case 'spaces': assert.equal(first.text,'　　'+start);assert.ok(!first.paragraphFormat.firstLineIndent);break;
      case 'hang': assert.equal(first.paragraphFormat.hangingChars,2);break;
      case 'separate': assert.equal(state.list[2].text,'');assert.equal(state.list[3].id,id(2));break;
      case 'trim': assert.equal(first.text,start.trimStart());assert.equal(at(2).text,'Gauge  49');break;
      case 'blankStyle': assert.ok(!first.paragraphFormat.firstLineIndent);assert.equal(state.list[2].text,'');break;
      case 'line': assert.equal(first.text,'Cedar   Well');assert.equal(state.list[2].text,'  intake');break;
      case 'insertEmpty': assert.equal(state.list[2].text,'');assert.ok(state.list.length>before.list.length);break;
    }
    await c.shot('applied-'+action);await history('撤销',depth);assert.deepEqual(await read(),before);
    await history('重做',++depth);assert.deepEqual(await read(),state);
  }
  await t.pages('live');await t.reopen();await t.pages('reopened');
  const reopened=await read();note('reopen',{reopened});assert.deepEqual(reopened,state);
  const xml=part=>strFromU8(unzipSync(readFileSync(join(c.savedChecklistSamples,part+'-'+name)))['word/document.xml']);
  const guards=s=>{
    const table=s.match(/<w:tbl\b.*?<\/w:tbl>/su)[0];
    // The compiler assigns a stable ID to the table, row and cell on the first save.
    const ids=Array.from(table.matchAll(/<w:(tbl|tr|tc) mkid:id="[0-9a-f]{32}">/gu),m=>m[1]);
    const lock=s.match(/<w:sdt>.*?<\/w:sdt>/su)[0];
    const sections=Array.from(s.matchAll(/<w:sectPr\b.*?<\/w:sectPr>/gsu),x=>x[0]);
    assert.equal(sections.length,2);
    return {ids,blocks:[table.replace(/(<w:(?:tbl|tr|tc)) mkid:id="[0-9a-f]{32}">/gu,'$1>'),lock,...sections]};
  };
  const original=guards(xml('input')),saved=guards(xml('saved'));
  note('protected-xml',{original,saved});
  assert.deepEqual(saved.ids,['tbl','tr','tc']);assert.deepEqual(saved.blocks,original.blocks);
  await c.shot('reopen');c.passed('UI-T097',key);
}
