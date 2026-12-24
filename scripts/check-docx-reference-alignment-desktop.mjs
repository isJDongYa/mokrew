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
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const referenceAlignmentFixtures = ['docx-51-heading-contents.docx','docx-49-reference-handbook.docx','docx-52-caption-note-register.docx'];

export async function checkDocxReferenceAlignment(context) {
  const {passed,resize,shot,mouseClick,saveDocument,reopenSavedOffice,until,evaluate,toggleMax,valueOf}=context;
  const {scenario,word,line,clickGlyph,record,observe,command,roundtrip,modal,fill,submit,press,status}=localDocxDriver(context);
  const paper='.document-body .office-page';
  const item=title=>'[role=menuitem][aria-label="'+title+'"]';
  const query=selector=>'document.querySelector('+JSON.stringify(selector)+')';
  const [guide,handbook,register]=referenceAlignmentFixtures;
  await resize(1995,982);
  await scenario(guide);
  const start=(await status()).cursor;
  const source=await word();
  const targets=source.blocks.filter(b=>b.outlineLevel<2).map(b=>b.text);
  const menu=async()=>{
    await clickGlyph(line('E0000006'),4);
    await command('目录');
    await observe(item('2 级目录'));
  };
  await menu();
  await shot('docx-t206-presets');
  await mouseClick(item('自定义目录'));
  await observe(modal);
  await fill('pages',false);
  await observe(modal+' [name=right]:disabled');
  await observe(modal+' [name=leader]:disabled');
  await shot('docx-t208-no-pages');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!'+query(modal)),'cancel custom table of contents');
  assert.equal((await status()).cursor,start);
  await menu();
  await mouseClick(item('2 级目录'));
  const build=w=>w.contentsTables.length===source.contentsTables.length+1 && w.contentsTables.some(t=>{
    const rows=w.blocks.filter(b=>t.paragraphIds.includes(b.id)).map(b=>b.text);
    return targets.every(text=>rows.some(row=>row?.includes(text)));
  });
  await until(async()=>build(await word()),'two-level table includes the corresponding headings');
  await roundtrip(w=>w.contentsTables.length===source.contentsTables.length,build);
  await saveDocument();
  await reopenSavedOffice(guide,paper);
  assert.ok(build(await word()));
  await shot('docx-t206-reopen');
  record('docx-reference-presets',guide,{targets,tables:(await word()).contentsTables.map(t=>t.instruction)});
  passed('DOCX-T206-presets','DOCX-T208-dependencies');

  await toggleMax(false);
  await scenario(handbook);
  const original=await word();
  const marked=w=>w.fields.filter(f=>f.referenceEntry?.kind==='index' && f.referenceEntry.entry.join(':')==='permit:Desk');
  const count=original.blocks.filter(b=>b.type==='paragraph').reduce((n,b)=>n+b.text.split('permit').length-1,0);
  assert.ok(count>1);
  await clickGlyph(line('E0000001'),2);
  await command('标记索引条目');
  const field=name=>'.form-popover [aria-label="'+name+'"]';
  await observe(field('主条目'));
  await valueOf(field('主条目'),'permit');
  await valueOf(field('子条目'),'Desk');
  await valueOf(field('标记范围'),'all');
  await shot('docx-t227-all');
  await mouseClick('.form-popover button[type=submit]');
  const all=w=>marked(w).length===count;
  await until(async()=>all(await word()),'mark every eligible occurrence as a single edit');
  await roundtrip(w=>!marked(w).length,all);
  await saveDocument();
  await reopenSavedOffice(handbook,paper);
  const markedText=await word();
  assert.ok(all(markedText));
  assert.deepEqual(markedText.blocks.map(b=>b.text),original.blocks.map(b=>b.text));
  record('docx-reference-all',handbook,{count,paragraphs:marked(markedText).map(f=>f.paragraphId)});
  passed('DOCX-T227-all');

  await toggleMax(false);
  await scenario(register);
  const prior=await word();
  const openNotes=async()=>{
    await clickGlyph(line('E0000000'),2);
    await command('脚注和尾注');
    await observe(modal);
  };
  await openNotes();
  await fill('footnoteSymbol','※');
  await fill('footnoteBrackets',true);
  for (const key of ['footnoteStart','footnoteFormat','footnoteRestart']) await observe(modal+' [name='+key+']:disabled');
  await shot('docx-t220-symbol-brackets');
  await mouseClick(modal+' [data-word-insert]');
  const added=w=>w.footnotes.find(n=>!prior.footnotes.some(old=>old.id===n.id));
  await until(async()=>!!added(await word()),'custom bracketed footnote');
  const id=added(await word()).id;
  const ready=async()=>{
    for (const attr of ['ref','back']) {
      const selector='[data-word-note-'+attr+'="footnote:'+id+'"]';
      await until(()=>evaluate(query(selector)+'?.textContent==="[※]"'),'matching '+attr+' for bracketed symbol');
    }
  };
  await ready();
  await roundtrip(w=>!added(w),w=>!!added(w));
  await ready();
  const previous=await word();
  const collection=(w,type)=>w[type].map(n=>n.text).sort();
  const match=(w,swapped)=>['footnotes','endnotes'].every((kind,i)=>JSON.stringify(collection(w,kind))===
    JSON.stringify(collection(previous,swapped?(i?'footnotes':'endnotes'):kind)));
  await openNotes();
  await mouseClick(modal+' button[aria-label="转换…"]');
  const convert=modal+'[aria-label="转换注释"]';
  await observe(convert);
  await valueOf(convert+' [name=direction]','swap');
  await shot('docx-t221-swap-dialog');
  await mouseClick(convert+' button[type=submit]');
  await until(async()=>match(await word(),true),'swap all footnotes and endnotes, including duplicate note IDs');
  await until(()=>evaluate('!'+query(modal)),'close both dialogs');
  await roundtrip(w=>match(w,false),w=>match(w,true));
  await saveDocument();
  await reopenSavedOffice(register,paper);
  const saved=await word();
  assert.ok(match(saved,true));
  assert.deepEqual(saved.blocks.map(b=>b.text),previous.blocks.map(b=>b.text));
  await shot('docx-t221-reopen');
  record('docx-reference-convert',register,{footnotes:collection(saved,'footnotes'),endnotes:collection(saved,'endnotes')});
  passed('DOCX-T218-conversion','DOCX-T220-symbol-brackets','DOCX-T221-swap');

  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe('.document-ribbon:not([hidden])');
  const caption=modal+'[aria-label="题注"]';
  const addLabel=modal+'[aria-label="新建标签"]';
  const numbering=modal+'[aria-label="题注编号"]';
  const remove=caption+' button[aria-label="删除标签"]';
  const label='示意';
  const openCaption=async key=>{
    await clickGlyph(line(key),2);
    await command('题注');
    await observe(remove+':disabled');
  };
  const createLabel=async name=>{
    await mouseClick(caption+' button[aria-label="新建标签"]');
    await observe(addLabel);
    await valueOf(addLabel+' input[name=name]',name);
    await mouseClick(addLabel+' button[type=submit]');
    await until(()=>evaluate(query(caption+' select[name=label]')+'.value==='+JSON.stringify(name)),'new label selected');
    await observe(remove+':enabled');
  };
  await openCaption('E0000000');
  await createLabel('临时');
  await mouseClick(remove);
  await observe(remove+':disabled');
  assert.ok(await evaluate('!'+query(caption+' option[value="临时"]')));
  await createLabel(label);
  await mouseClick(caption+' button[aria-label="编号…"]');
  await observe(numbering);
  await valueOf(numbering+' select[name=numberStyle]','ROMAN');
  await mouseClick(numbering+' button[type=submit]');
  await fill('omitSpace',true);
  const preview=caption+' .word-settings-preview';
  await until(()=>evaluate(query(preview)+'.textContent==="示意I"'),'Roman numbering and no label spacing');
  await shot('docx-t223-numbering');
  await submit();
  const matches=w=>w.blocks.filter(p=>p.styleId==='Caption'&&p.runs.some(r=>r.field?.startsWith('SEQ 示意 '))).map(p=>p.text);
  const one=w=>matches(w).join('|')==='示意I';
  const both=w=>matches(w).join('|')==='示意I|II';
  await roundtrip(w=>!matches(w).length,one);
  await openCaption('E0000001');
  await fill('label',label);
  await fill('format','ROMAN');
  await fill('omitLabel',true);
  await observe(caption+' [name=omitSpace]:disabled');
  await until(()=>evaluate(query(preview)+'.textContent==="II"'),'hidden label retains the same counter');
  await submit();
  await roundtrip(one,both);
  await saveDocument();
  await reopenSavedOffice(register,paper);
  const captions=matches(await word());
  assert.deepEqual(captions,['示意I','II']);
  await shot('docx-t223-reopen');
  record('docx-reference-labels',register,{label,captions});
  passed('DOCX-T223-labels');
}
