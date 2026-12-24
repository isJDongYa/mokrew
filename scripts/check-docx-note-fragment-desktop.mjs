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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { probe, embeddedPicture, noteFixtures, tableFixtures } from './check-docx-page-geometry-desktop.mjs';

export const attachmentFiles=[noteFixtures[0],tableFixtures[1]];
const note='[data-word-note-key="footnote:1"] [data-word-paper-text]';
const source='.document-body .office-page td p[data-paragraph]';
const hash=data=>createHash('sha256').update(data).digest('hex');
export async function checkNoteFragment(ctx){
  const {tree,project,until,evaluate,passed,shot}=ctx;
  const [name]=attachmentFiles,copy=assertTestCopy(project,name),d=localDocxDriver(ctx),t=probe(ctx,name);
  const record={name,source:copy.hash,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),events:[]};
  const save=()=>t.report('transfer',record);
  t.prepare((xml,parts)=>{
    const image=embeddedPicture(ctx,parts,'word/_rels/document.xml.rels');
    const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6600"/></w:tblGrid><w:tr><w:tc>'+
      '<w:p w14:paraId="78AA0101"><w:bookmarkStart w:id="0" w:name="Gauge"/>'+
      '<w:r><w:rPr><w:b/></w:rPr><w:t>Pressure</w:t></w:r><w:bookmarkEnd w:id="0"/>'+
      '<w:r>'+image+'</w:r><w:hyperlink w:anchor="Gauge"><w:r><w:t>Return</w:t></w:r></w:hyperlink>'+
      '</w:p></w:tc></w:tr></w:tbl>';
    const body='<w:p><w:r><w:t>Reference</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'+table+
      '<w:sectPr><w:pgSz w:w="10800" w:h="10600"/><w:pgMar w:top="720" w:left="720" w:right="720" w:bottom="720"/></w:sectPr>';
    return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'</w:body>');
  });
  record.input=copy.check();
  const parts=()=>unzipSync(readFileSync(join(project,name)));
  const before=parts();
  await t.open();
  await d.observe(note);
  const initial=await d.word();
  const original=initial.blocks.find(item=>item.type==='table').rows[0].cells[0].blocks[0];
  assert.equal(original.text,'PressureReturn');
  const location=4;
  const plain=initial.footnotes.find(n=>n.id==='1').blocks[0].text;
  const pasted=plain.slice(0,location)+original.text+plain.slice(location);
  const check=async(label,changed)=>{
    const word=await until(async()=>{
      const word=await d.word();
      return word.footnotes.find(n=>n.id==='1').blocks[0].text===(changed?pasted:plain)&&word;
    },label+' note AST');
    const target=word.footnotes.find(n=>n.id==='1').blocks[0];
    const {revision,cursor,dirty}=await d.status();
    const origin=word.blocks.find(item=>item.type==='table').rows[0].cells[0].blocks[0];
    const images=target.runs.flatMap(r=>r.image?[r.image]:[]);
    const snap={label,revision,cursor,dirty,bookmarks:word.bookmarks,images,
      text:target.text,links:target.runs.map(r=>r.href).filter(Boolean),source:origin.text};
    record.events.push(snap);save();
    assert.deepEqual(origin,original);
    assert.equal(images.length,Number(changed));
    assert.equal(word.bookmarks[0].name,'Gauge');
    if(changed){
      assert.deepEqual(snap.links,['#Gauge_1']);
      assert.notEqual(images[0].resourceId,original.runs.find(r=>r.image).image.resourceId);
      assert.equal(target.runs.find(r=>r.text==='Pressure').bold,true);
      await until(()=>evaluate('Boolean(document.querySelector(\'[data-word-note-key="footnote:1"] img\')?.naturalWidth)'),label+' note picture');
    }
  };
  await check('initial',false);
  await evaluate(`(()=>{
    const p=document.querySelector('${source}'),s=getSelection(),r=document.createRange();
    r.selectNodeContents(p);s.removeAllRanges();s.addRange(r);
    window.cellTransfer=new DataTransfer();
    p.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:window.cellTransfer}));
  })()`);
  record.payload=await evaluate("({plain:cellTransfer.getData('text/plain'),html:cellTransfer.getData('text/html')})");
  save();
  assert.equal(record.payload.plain,original.text);
  assert.match(record.payload.html,/data-mokrew-clip/u);
  assert.doesNotMatch(record.payload.html,/rIdInkPicture|test-picture\.png/u);
  await shot('cell-origin');
  await d.clickGlyph(note,location);
  assert.equal((await d.cursor()).offset,location);
  await evaluate("document.querySelector('.document-body').dispatchEvent(new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:window.cellTransfer}))");
  await check('pasted',true);
  await shot('note-pasted');
  await d.history('撤销');await check('undo',false);
  await d.history('重做');await check('redo',true);
  await t.reopen();
  record.saved=copy.check();
  await check('cold',true);
  const files=parts();
  assert.deepEqual(files['word/document.xml'],before['word/document.xml']);
  assert.deepEqual(files['word/_rels/document.xml.rels'],before['word/_rels/document.xml.rels']);
  const notes=strFromU8(files['word/footnotes.xml']);
  const rels=strFromU8(files['word/_rels/footnotes.xml.rels']);
  const rid=notes.match(/r:embed="([^"]+)"/u)[1];
  const rel=rels.match(new RegExp('<Relationship [^>]*Id="'+rid+'"[^>]+>','u'))[0];
  const part='word/'+decodeURIComponent(rel.match(/Target="([^"]+)"/u)[1]);
  const id=notes.match(/<w:bookmarkStart[^>]+w:id="(\d+)"/u)[1];
  assert.notEqual(id,'0');
  assert.match(notes,/w:name="Gauge_1"/u);
  assert.ok(notes.includes('<w:bookmarkEnd w:id="'+id+'"'));
  assert.match(notes,/w:anchor="Gauge_1"/u);
  const originalImage='word/media/test-picture.png';
  assert.notEqual(part,originalImage);
  assert.deepEqual(files[part],before[originalImage]);
  assert.deepEqual(files[originalImage],before[originalImage]);
  record.image={part,rid,id,digest:hash(files[part]),original:hash(before[originalImage])};
  save();
  await shot('note-reloaded');
  passed('DOCX-07-TX-09');
}
