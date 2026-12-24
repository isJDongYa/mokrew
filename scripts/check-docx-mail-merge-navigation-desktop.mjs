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
import { installed } from './document-check.mjs';
// D008 and D101. Keep the fixture body and section properties, add a short
// merge line below the first paragraph and connect a private UTF-8 table.
import assert from 'node:assert/strict';
import {mkdirSync,readdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {captureMergeDownloads} from './check-docx-mail-merge-desktop.mjs';
export const stations=['docx-01-operations-handbook.docx','docx-65-mail-merge-letters.docx'];
const values=[['甲站','001'],['乙站','002'],['丙站','003']];
const csv=Buffer.from('\ufeff站点,编号\r\n'+values.map(row=>row.join(',')).join('\r\n')+'\r\n');
const source='stations.csv';
const mergeLine='站点：«站点» / «编号»';
const selector=label=>'.document-ribbon:not([hidden]) button[aria-label="'+label+'"]';
const jump='input[aria-label="记录号"]';
const menu='.word-merge-recipient-panel';
const get=s=>'document.querySelector('+JSON.stringify(s)+')';
const active='.document-body .office-page p[data-paragraph]';
const paperLine=(c,line)=>c.until(()=>c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(active)+')).some(p=>p.innerText.trim()==='+JSON.stringify(line)+')'),'render '+line);
const ready=c=>c.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
async function session(){
  return (await installed('growth.document.docx/dist/engine/docxRuntime/session.js')).createDocxDocumentSession;
}
async function openCase(c,i,tag) {
  if(i && tag!=='envelope')await c.toggleMax(false);
  const open=await session(),name=stations[i];
  // D101 also contains SKIPIF, NEXTIF and address fields. Keep their authored
  // instructions and provide the additional columns for materialized outputs.
  const complete=i===1 && ['print','output','directory','envelope'].includes(tag);
  const tableBytes=complete?Buffer.from('站点,编号,Status,Recipient,Dispatch note,Advance,Company,Address 1,City,First Name\r\n'+
    values.map(([station,number])=>[station,number,'Active',station,'Note','no','Unit','One','北湾',station].join(',')).join('\r\n')):csv;
  const d=await setup(c,name,tag+'-'+i,bytes=>{
    const p=unzipSync(bytes),main='word/document.xml';
    // D008 omits the required zoom percentage. Use a schema-valid derived
    // input for export tests, without modifying the supplied fixture.
    if(['output','directory'].includes(tag) && i===0){
      const path='word/settings.xml';
      p[path]=strToU8(strFromU8(p[path]).replace('<w:zoom w:val="bestFit"/>','<w:zoom w:val="bestFit" w:percent="100"/>'));
    }
    const field=name=>'<w:fldSimple w:instr="MERGEFIELD &quot;'+name+'&quot;"><w:r><w:t>«'+name+'»</w:t></w:r></w:fldSimple>';
    const row='<w:p><w:r><w:t>站点：</w:t></w:r>'+field('站点')+'<w:r><w:t xml:space="preserve"> / </w:t></w:r>'+field('编号')+'</w:p>';
    p[main]=strToU8(strFromU8(p[main]).replace('</w:p>','</w:p>'+row));
    const s=open(name,Buffer.from(zipSync(p)));
    s.apply({kind:'word.setMailMergeSource',sourceName:source,dataBase64:tableBytes.toString('base64')});
    const out=s.save();s.close();return out;
  });
  assert.deepEqual(d.original.mailMergeSource.records.map(r=>r.slice(0,2)),values);
  await paperLine(c,mergeLine);
  const line=d.original.blocks.find(p=>p.text===mergeLine);
  assert.ok(line);
  await d.clickGlyph('.document-body p[data-paragraph="'+line.id+'"]',2);
  const point=await d.cursor();assert.equal(point.id,line.id);assert.equal(point.offset,2);
  const templateBytes=readFileSync(join(c.project,name));
  const action=label=>clickWordRibbon(c,'button[aria-label="'+label+'"]:enabled');
  const enter=async()=>{
    const reference='.document-ribbon:not([hidden]) [data-office-tab="reference"]';
    await d.observe(reference);await ready(c);
    await c.mouseClick(reference);
    await action('打开邮件合并');await d.observe(jump);
  };
  const disabled=async(label,value)=>c.until(()=>c.evaluate(get(selector(label))+'?.disabled==='+value),label+' disabled='+value);
  const table=async expected=>{
    await action('收件人表');await d.observe(menu);
    const rows=await c.evaluate('Array.from(document.querySelectorAll("[data-word-merge-recipient]"),r=>[Number(r.dataset.wordMergeRecipient),r.cells[2].textContent,r.cells[3].textContent])');
    assert.deepEqual(rows,expected.map(i=>[i,...values[i]]));
  };
  const escape=async s=>{
    await d.press('Escape','Escape',27);
    await c.until(()=>c.evaluate('!'+get(s)),'dismiss '+s);
  };
  const verify=async (ordinal,position,total)=>{
    const line='站点：'+values[ordinal].join(' / ');
    await paperLine(c,line);await ready(c);
    await c.until(()=>c.evaluate(get(jump)+'.value==="'+position+'" && '+get('[data-word-merge-position] span')+'?.textContent===" / '+total+'"'),'position '+position+' of '+total);
    await disabled('首记录',position===1);await disabled('上一收件人',position===1);
    await disabled('尾记录',position===total);await disabled('下一收件人',position===total);
    await d.step('preview',{ordinal,position,total,line});
  };
  const template=async()=>{
    await paperLine(c,mergeLine);
    assert.equal(await c.evaluate(get(jump)+'.value'),'');
    const fields=(await d.word()).fields.slice(0,2);
    assert.deepEqual(fields.map(f=>f.result),['«站点»','«编号»']);
    assert.deepEqual(fields.map(f=>f.instruction),['MERGEFIELD "站点"','MERGEFIELD "编号"']);
  };
  await enter();
  return {...d,action,enter,disabled,point,table,escape,verify,template,name,templateBytes,open};
}
export async function mergeNavigate(c) {
  for(const i of [0,1]){
    const d=await openCase(c,i,'navigate');
    for(const label of ['首记录','上一收件人','下一收件人','尾记录'])await d.disabled(label,true);
    await d.template();
    await d.action('预览合并结果');await d.verify(0,1,3);
    await d.action('下一收件人');await d.verify(1,2,3);
    await d.action('尾记录');await d.verify(2,3,3);
    await d.action('上一收件人');await d.verify(1,2,3);
    await d.action('首记录');await d.verify(0,1,3);
    const go=async n=>{
      await c.mouseClick(jump);await c.valueOf(jump,String(n));
      await d.press('Enter','Enter',13);
    };
    await go(2);await d.verify(1,2,3);await c.shot('jump-'+i);
    for(const n of [0,4]){
      await go(n);await d.observe(jump+'[aria-invalid="true"]');
      assert.ok(await c.evaluate(get(jump)+'.validationMessage.includes("1 – 3")'));
      await paperLine(c,'站点：乙站 / 002');await c.shot('invalid-'+i+'-'+n);
      await d.press('Escape','Escape',27);await d.verify(1,2,3);
    }
    await d.action('预览合并结果');await d.template();
    await d.action('预览合并结果');await d.verify(1,2,3);
    await d.action('关闭邮件合并');
    await paperLine(c,mergeLine);
    await c.until(()=>c.evaluate('!document.querySelector("[data-office-tab=mailings]")'),'close transient mailings tab');
    await c.until(async()=>{const p=await d.cursor();return p?.id===d.point.id&&p.offset===2&&p.visible},'restore body caret');
    await d.count(0);assert.deepEqual(readFileSync(join(c.project,d.name)),d.templateBytes);
    await d.step('close',{point:d.point});await c.shot('closed-'+i);
  }
  c.passed('UI-S008','UI-S009','UI-S010','UI-S016');
}

const allowed=/^(?:word\/(?:settings\.xml|_rels\/settings\.xml\.rels|mailMerge\/.*|recipientData\.xml)|\[Content_Types\]\.xml)$/u;
const exclusion=async d=>assert.deepEqual((await d.word()).mailMergeSource.excludedRecords??[],[1]);
const resume=async(c,d)=>{
  const edit='button.document-mode[aria-label="编辑"]';
  if(await c.evaluate('Boolean('+get(edit)+')'))await c.mouseClick(edit);
  await d.enter();
};
async function excludeSecond(c,d) {
  await d.table([0,1,2]);
  await c.mouseClick(menu+' [data-word-merge-recipient="1"] input');
  await d.count(1);await exclusion(d);
  await d.escape(menu);
  await d.back('撤销',0);assert.deepEqual((await d.word()).mailMergeSource.excludedRecords??[],[]);
  await d.back('重做',1);await exclusion(d);
}
export async function mergeSelect(c) {
  for(const i of [0,1]){
    const d=await openCase(c,i,'selection');
    await excludeSecond(c,d);
    await d.action('预览合并结果');await d.verify(0,1,2);
    await d.action('下一收件人');await d.verify(2,2,2);
    await d.action('预览合并结果');await d.template();
    const output=await d.save(allowed);
    assert.ok(output['word/recipientData.xml']);
    assert.deepEqual(output['word/document.xml'],d.before['word/document.xml']);
    await exclusion(d);await resume(c,d);
    await d.table([0,1,2]);
    assert.equal(await c.evaluate(get(menu+' [data-word-merge-recipient="1"] input')+'.checked'),false);
    await c.shot('excluded-'+i);await d.escape(menu);
    const form='.form-popover form',ctrl=label=>form+' [aria-label="'+label+'"]';
    const filter=async (text,cancel=false)=>{
      await d.action('筛选收件人');await d.observe(ctrl('筛选列'));
      await c.valueOf(ctrl('筛选列'),'站点');await c.valueOf(ctrl('包含文字'),text);
      await c.valueOf(ctrl('排序列'),'编号');await c.valueOf(ctrl('排序方式'),'desc');
      if(cancel)await d.escape(form);
      else await c.mouseClick(form+' button[type=submit]');
      await ready(c);
    };
    await filter('甲',true);await d.table([0,1,2]);await d.escape(menu);
    await filter('站');await d.table([2,1,0]);await c.shot('sorted-'+i);await d.escape(menu);
    await d.action('预览合并结果');await d.verify(2,1,2);
    await d.action('下一收件人');await d.verify(0,2,2);
    await d.action('预览合并结果');await d.template();
    await filter('甲');await d.action('预览合并结果');await d.verify(0,1,1);
    await d.action('关闭邮件合并');await paperLine(c,mergeLine);
    assert.equal((await d.status()).dirty,false);
    await d.step('excluded selection survives reopen and filtered sort');
  }
  c.passed('UI-S003','FD-14-selection');
}
export async function mergeDisconnect(c) {
  for(const i of [0,1]){
    const d=await openCase(c,i,'disconnect');
    const check=async()=>{
      for(const label of ['断开收件人数据源','收件人表','预览合并结果','生成一个文档','生成独立文档','打印所选收件人'])await d.disabled(label,true);
      await d.template();assert.equal((await d.word()).mailMergeSource,undefined);
      assert.equal(await c.evaluate(get(jump)+'.disabled'),true);
    };
    await d.action('断开收件人数据源');await d.count(1);await check();
    await d.back('撤销',0);assert.deepEqual((await d.word()).mailMergeSource.records,values);
    await d.back('重做',1);await check();
    const output=await d.save(allowed);assert.deepEqual(output['word/document.xml'],d.before['word/document.xml']);
    assert.equal(output['word/mailMerge/'+source],undefined);
    await resume(c,d);await check();await c.shot('detached-'+i);
  }
  c.passed('UI-S002');
}

async function selectedTemplate(c,i,tag) {
  const d=await openCase(c,i,tag);
  await excludeSecond(c,d);await d.save(allowed);await exclusion(d);await resume(c,d);await d.template();
  return d;
}
export async function mergeOutput(c) {
  for(const i of [0,1]){
    const d=await selectedTemplate(c,i,'output'),src=join(c.project,d.name);
    const template=readFileSync(src),master=unzipSync(template);
    await captureMergeDownloads(c.evaluate);
    const dump=(label,bytes)=>{
      const filename=join(c.savedChecklistSamples??c.project,'stations-'+i+'-'+label+'.docx');
      writeFileSync(filename,bytes,{flag:'wx'});return readFileSync(filename);
    };
    const expected=[0,2].map(n=>'站点：'+values[n].join(' / '));
    const verify=async(bytes,lines)=>{
      const doc=d.open('generated.docx',bytes);
      const {word}=doc.ast();
      const rows=word.blocks.map(p=>p.text).filter(t=>t?.startsWith('站点：'));
      assert.deepEqual(rows,lines);
      assert.equal(word.mailMergeSource,undefined);
      assert.equal(word.sections.length,d.original.sections.length*lines.length);
      const parts=unzipSync(bytes);
      for(const path of Object.keys(master).filter(key=>/\/footer\d+\.xml$/u.test(key)))assert.deepEqual(parts[path],master[path],path);
      const footerPaths=sections=>sections.map(s=>s.footers?.map(f=>f.partPath));
      assert.deepEqual(footerPaths(word.sections),lines.flatMap(()=>footerPaths(d.original.sections)));
      if(lines.length>1)assert.match(strFromU8(parts['word/document.xml']),/<w:type w:val="nextPage"/u);
      const issues=(await doc.validateSchema()).issues;
      assert.deepEqual(issues,[]);
      await d.step('reopen generated document',{rows,sections:word.sections.length,footers:word.sections.map(s=>s.footers?.map(f=>f.partPath)),issues});
      doc.close();
    };
    try {
      await d.action('生成一个文档');
      const first=await c.until(()=>c.evaluate('window.__mergeDownloads[0]'),'combined letter');
      await verify(dump('combined',Buffer.from(first.base64,'base64')),expected);
      await d.action('生成独立文档');
      const separate=await c.until(()=>c.evaluate('window.__mergeDownloads[1]'),'separate letters');
      const zip=unzipSync(Buffer.from(separate.base64,'base64'));
      const entries=Object.entries(zip);
      assert.equal(entries.length,2);
      assert.notEqual(entries[0][0].toLowerCase(),entries[1][0].toLowerCase());
      for(const [index,[filename,bytes]] of entries.entries()){
        assert.match(filename,/\.docx$/u);
        await verify(dump('single-'+index,bytes),[expected[index]]);
      }
      // Feed real occupied names to the same engine that generated the archive.
      const dir=join(c.savedChecklistSamples??c.project,'occupied-'+i);
      mkdirSync(dir);
      const existing=join(dir,entries[0][0]);
      writeFileSync(existing,template,{flag:'wx'});
      const active=d.open(d.name,template);
      const request={report:true,destination:'separate',existingNames:readdirSync(dir)};
      const partial=await active.exportMailMerge(request);
      assert.deepEqual(partial.records.map(r=>r.status),['conflict','completed']);
      const fresh=unzipSync(Buffer.from(partial.base64,'base64'));
      assert.deepEqual(Object.keys(fresh),[entries[1][0]]);
      writeFileSync(join(dir,entries[1][0]),fresh[entries[1][0]],{flag:'wx'});
      const full=await active.exportMailMerge({...request,existingNames:readdirSync(dir)});
      assert.deepEqual(full.records.map(r=>r.status),['conflict','conflict']);
      assert.ok(!full.base64);
      const stop=new AbortController();
      stop.abort();
      const cancelled=await active.exportMailMerge(request,undefined,stop.signal);
      assert.ok(!cancelled.base64);
      assert.deepEqual(cancelled.records.map(r=>r.status),['cancelled','cancelled']);
      assert.deepEqual(readFileSync(existing),template);
      assert.deepEqual(readdirSync(dir).sort(),Object.keys(zip).sort());
      await verify(readFileSync(join(dir,entries[1][0])),[expected[1]]);
      active.close();
      await d.step('outputs',{names:Object.keys(zip),partial:partial.records,full:full.records,cancelled:cancelled.records});
    } finally {await c.evaluate('window.__restoreMergeDownload()')}
    assert.deepEqual(readFileSync(src),template);await exclusion(d);await d.template();
  }
  c.passed('UI-S011');
}

export async function mergePrint(c) {
  for(const i of [0,1]){
    const d=await selectedTemplate(c,i,'print');
    const dialog='dialog.word-print-preview[open]',pages=dialog+' .word-print-sheets .office-page';
    const template=readFileSync(join(c.project,d.name));
    await d.action('打印所选收件人');
    await d.observe(pages);
    const selected=()=>c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(pages+' p[data-paragraph]')+'),p=>p.textContent.trim()).filter(t=>t.startsWith("站点："))');
    await c.until(async()=>(await selected()).length>=2,'both selected recipients in print preview');
    const rows=await selected();
    assert.deepEqual(rows,['站点：甲站 / 001','站点：丙站 / 003']);
    const total=await c.evaluate('document.querySelectorAll('+JSON.stringify(pages)+').length');
    assert.ok(total>=2);
    await d.observe(dialog+' button[aria-label="打印"]:enabled');
    await c.shot('recipients-'+i);
    await c.valueOf(dialog+' [data-word-print-scope]','range');
    const range=dialog+' [data-word-print-range]';
    await c.valueOf(range,'1');
    await c.evaluate(get(range)+'.dispatchEvent(new Event("input",{bubbles:true}))');
    await c.until(()=>c.evaluate('document.querySelectorAll('+JSON.stringify(pages)+').length===1'),'one-page range');
    await c.shot('range-'+i);
    await c.mouseClick(dialog+' button[aria-label="关闭"]');
    await c.until(()=>c.evaluate('!'+get(dialog)),'close without printing');
    await d.template();await exclusion(d);
    await d.table([0,1,2]);assert.equal(await c.evaluate(get(menu+' [data-word-merge-recipient="1"] input')+'.checked'),false);
    await d.escape(menu);assert.deepEqual(readFileSync(join(c.project,d.name)),template);
    await d.step('cancel print',{rows,total,range:'1'});
  }
  c.passed('UI-S014');
}

async function chooseSource(c,d,filename,cancel=false) {
  await d.action('选择收件人数据源');
  const picker='.path-picker[open]',address=picker+' .path-picker-toolbar input';
  await d.observe(address);
  if(cancel)await c.mouseClick(picker+' [aria-label="取消"]');
  else {
    await d.observe(picker+' .path-picker-list[aria-busy=false]');
    await c.evaluate('(()=>{const path='+get(address)+';path.value='+JSON.stringify(c.project)+';path.form.requestSubmit()})()');
    await c.waitForFolder(c.project);await ready(c);
    const row=picker+' .path-picker-row[data-path='+JSON.stringify(join(c.project,filename))+']';
    await d.observe(row);await c.mouseClick(row);await d.observe(row+'[aria-selected=true]');
    await c.mouseClick(picker+' .path-picker-accept:enabled');
  }
  await c.until(()=>c.evaluate('!'+get(picker)),'close local data chooser');
}

export async function mergeInsert(c) {
  const open=await session();
  writeFileSync(join(c.project,source),csv,{flag:'wx'});
  for(const [i,name] of stations.entries()){
    if(i)await c.toggleMax(false);
    const initial='站点： / 编号： / 下一站：→';
    const d=await setup(c,name,'insert-'+i,bytes=>{
      const parts=unzipSync(bytes),main='word/document.xml';
      const row='<w:p><w:r><w:t>'+initial+'</w:t></w:r></w:p>';
      parts[main]=strToU8(strFromU8(parts[main]).replace('</w:p>','</w:p>'+row));
      const s=open(name,Buffer.from(zipSync(parts)));
      if(s.ast().word.mailMergeSource)s.apply({kind:'word.setMailMergeSource',clear:true});
      const out=s.save();s.close();return out;
    });
    const id=d.original.blocks.find(p=>p.text===initial).id;
    const line='.document-body p[data-paragraph="'+id+'"]';
    const instructions=async()=> (await d.word()).fields.filter(f=>f.paragraphId===id).map(f=>f.instruction);
    d.action=label=>clickWordRibbon(c,'button[aria-label="'+label+'"]:enabled');
    await d.clickGlyph(line,3);
    await c.mouseClick('[data-office-tab="reference"]');await d.action('打开邮件合并');
    await d.observe(selector('断开收件人数据源')+':disabled');
    await d.action('插入合并域');
    const dialog='dialog.word-settings[open]';
    await d.observe(dialog+' [name="database"]:disabled');
    assert.equal(await c.evaluate(get(dialog+' [name="database"]')+'.value'),'尚未选择数据源');
    await c.shot('no-source-'+i);
    await d.press('Escape','Escape',27);
    await c.until(()=>c.evaluate('!'+get(dialog)),'dismiss unconnected field picker');
    await chooseSource(c,d,source,true);
    await d.count(0);assert.equal((await d.word()).mailMergeSource,undefined);
    await chooseSource(c,d,source);
    await d.count(1);
    const table=async()=>{
      const x=(await d.word()).mailMergeSource;
      assert.deepEqual(x.columns,['站点','编号']);assert.deepEqual(x.records,values);
    };
    await table();await d.back('撤销',0);assert.equal((await d.word()).mailMergeSource,undefined);
    await d.back('重做',1);await table();
    const fields=[],form='.form-popover form';
    let text=initial;
    for(const [before,column] of [['站点：','站点'],['编号：','编号'],['下一站：',null],['→','站点']]){
      const offset=text.indexOf(before)+before.length;
      await d.clickGlyph(line,offset);
      await c.until(async()=> (await d.cursor())?.offset===offset,'body insertion offset '+offset);
      await ready(c);
      if(column){
        await d.action('插入合并域');
        const select=form+' select[aria-label="合并列"]';
        await d.observe(select);
        assert.deepEqual(await c.evaluate('Array.from('+get(select)+'.options,o=>o.value)'),['站点','编号']);
        await c.valueOf(select,column);await c.mouseClick(form+' button[type=submit]');
      }else await d.action('下一条记录域');
      const prior=[...fields];
      fields.push(column?'MERGEFIELD "'+column+'"':'NEXT');
      await d.count(fields.length+1);
      assert.deepEqual(await instructions(),fields);
      await d.back('撤销',fields.length);assert.deepEqual(await instructions(),prior);
      await d.back('重做',fields.length+1);assert.deepEqual(await instructions(),fields);
      if(column)text=text.slice(0,offset)+'«'+column+'»'+text.slice(offset);
      await paperLine(c,text);await d.step('insert',{fields:[...fields],text,offset});
    }
    await d.action('预览合并结果');await paperLine(c,'站点：甲站 / 编号：001 / 下一站：→乙站');await c.shot('next-'+i);
    await d.action('预览合并结果');await paperLine(c,text);
    assert.deepEqual(await instructions(),fields);
    await d.save(/^(word\/(settings\.xml|document\.xml|_rels\/settings\.xml\.rels|_rels\/document\.xml\.rels|mailMerge\/.*)|\[Content_Types\]\.xml)$/u);
    await table();assert.deepEqual(await instructions(),fields);await paperLine(c,text);
  }
  c.passed('UI-S004','UI-S005','UI-T314');
}

export async function mergeAlias(c) {
  const second='renamed.csv';
  writeFileSync(join(c.project,second),'\ufeff站名\r\n东港站\r\n西岭站\r\n',{flag:'wx'});
  const form='.form-popover form';
  const field=name=>form+' select[aria-label="'+name+'"]';
  for(const i of [0,1]){
    const d=await openCase(c,i,'mapping');
    await chooseSource(c,d,second);await d.count(1);
    await d.observe(selector('域映射')+':enabled');
    const verify=async bound=>{
      const w=await d.word();
      assert.equal(w.mailMergeSource.mappings['站点'],bound?'站名':undefined);
      assert.equal(w.fields[0].mergeField.sourceColumn,bound?'站名':undefined);
      assert.equal(w.fields[1].mergeField.unmatched,true);
      assert.equal(w.fields[0].instruction,'MERGEFIELD "站点"');
    };
    await verify(false);
    const assign=async()=>{
      await d.action('域映射');await d.observe(field('站点'));await d.observe(field('编号'));
      const notes=await c.evaluate(get(form+' .word-merge-unmapped')+'.textContent');
      assert.ok(notes.includes('编号'));
      await c.valueOf(field('站点'),'站名');await c.shot('mapping-'+i);
    };
    await assign();await d.escape(form);await d.count(1);await verify(false);
    await assign();await c.mouseClick(form+' button[type=submit]');await d.count(2);await verify(true);
    await d.back('撤销',1);await verify(false);await d.back('重做',2);await verify(true);
    await d.action('域映射');await d.observe(field('站点'));
    assert.equal(await c.evaluate(get(field('站点'))+'.value'),'站名');
    assert.ok(!(await c.evaluate(get(form+' .word-merge-unmapped')+'.textContent')).includes('站点'));
    await c.valueOf(field('站点'),'');await d.escape(form);await verify(true);
    await d.action('预览合并结果');await paperLine(c,'站点：东港站 / «编号»');
    await d.action('下一收件人');await paperLine(c,'站点：西岭站 / «编号»');
    await c.shot('missing-number-'+i);
    await d.action('预览合并结果');await d.template();
    const output=await d.save(allowed);
    assert.deepEqual(output['word/document.xml'],d.before['word/document.xml']);
    assert.ok(strFromU8(output['word/settings.xml']).includes('w:mappedName w:val="站点"'));
    await verify(true);await resume(c,d);
    await d.action('预览合并结果');await paperLine(c,'站点：东港站 / «编号»');
    await d.action('关闭邮件合并');await paperLine(c,mergeLine);
  }
  c.passed('UI-S006');
}

export async function mergeShade(c) {
  for(const i of [0,1]){
    const d=await openCase(c,i,'shade');
    const style=async (root='.document-body')=>c.evaluate('('+function(root){
      const p=Array.from(document.querySelectorAll(root+' p[data-paragraph]')).find(p=>p.textContent.startsWith('站点：'));
      if(!p)return;
      return Array.from(p.querySelectorAll('span')).filter(n=>n.textContent).map(n=>({
        text:n.textContent,bg:getComputedStyle(n).backgroundColor,ink:getComputedStyle(n).color,
        overlay:getComputedStyle(n).boxShadow,merge:n.hasAttribute('data-word-merge-field'),
      }));
    }+')('+JSON.stringify(root)+')');
    const before=await style();
    assert.equal(before.filter(x=>x.merge).length,2);
    assert.ok(before.some(x=>!x.merge));
    const toggle=async on=>{
      await d.action('合并域底纹');await ready(c);
      const after=await style();
      const changed=after.filter((x,i)=>x.overlay!==before[i].overlay);
      assert.deepEqual(changed.map(x=>x.text),on?['«站点»','«编号»']:[]);
      assert.deepEqual(after.map((s,i)=>({...s,overlay:before[i].overlay})),before);
      await d.step('shade',{on,before,after});
    };
    await toggle(true);await c.shot('merge-field-tint-'+i);
    await c.mouseClick('[data-office-tab="view"]');
    await d.action('打印预览');
    const dialog='dialog.word-print-preview[open]';
    await d.observe(dialog+' .word-print-sheets .office-page');
    const printed=await style(dialog+' .word-print-sheets');
    assert.deepEqual(printed?.map(x=>[x.text,x.bg,x.overlay]),before.map(x=>[x.text,x.bg,x.overlay]));
    await c.shot('no-tint-print-'+i);await c.mouseClick(dialog+' button[aria-label="关闭"]');
    await d.enter();await toggle(false);
    assert.deepEqual(readFileSync(join(c.project,d.name)),d.templateBytes);await d.count(0);
  }
  c.passed('UI-S007');
}

export const letter=[stations[1]];
export async function mergeGreeting(c) {
  const open=await session(),name=letter[0];
  const d=await setup(c,name,'greeting',bytes=>{
    const parts=unzipSync(bytes),main='word/document.xml';
    const lines=['投递地址：','致辞：'].map(t=>'<w:p><w:r><w:t>'+t+'</w:t></w:r></w:p>').join('');
    parts[main]=strToU8(strFromU8(parts[main]).replace('</w:p>','</w:p>'+lines));
    const file=open(name,Buffer.from(zipSync(parts)));
    const data='Company,Address1,Address2,City,PostalCode,Status,Recipient,Advance,Dispatch note\r\n'+
      '东站,江南路 1 号,,上海,200000,Active,东站,no,新件\r\n北站,港湾路 2 号,三楼,厦门,361000,Active,北站,no,转交';
    file.apply({kind:'word.setMailMergeSource',sourceName:'postal.csv',dataBase64:Buffer.from(data).toString('base64')});
    const out=file.save();file.close();return out;
  });
  const action=label=>clickWordRibbon(c,'button[aria-label="'+label+'"]:enabled');
  await c.mouseClick('[data-office-tab="reference"]');await action('打开邮件合并');
  const ids=[];
  for(const [i,[prefix,button,code]] of [['投递地址：','地址块','ADDRESSBLOCK'],['致辞：','问候语','GREETINGLINE']].entries()){
    const id=d.original.blocks.find(p=>p.text===prefix).id;ids.push(id);
    await d.clickGlyph('.document-body p[data-paragraph="'+id+'"]',prefix.length);
    await ready(c);
    const instruction=async()=> (await d.word()).fields.find(f=>f.paragraphId===id)?.instruction;
    await action(button);await d.count(i+1);assert.equal(await instruction(),code);
    await d.back('撤销',i);assert.equal(await instruction(),undefined);
    await d.back('重做',i+1);assert.equal(await instruction(),code);
  }
  const defaultGreeting='致各站同事：';
  const greeting=async()=> (await d.word()).fields.find(f=>f.paragraphId===ids[1]);
  const preview=async expected=>{
    await action('预览合并结果');
    const check=async (index,line)=>{
      await c.until(()=>c.evaluate(get('[data-word-merge-position] input')+'?.value==="'+(index+1)+'"'),'active recipient '+index);
      const target=prefix=>'.document-body p[data-paragraph="'+ids[prefix]+'"]';
      await c.until(()=>c.evaluate(get(target(1))+'?.innerText.trim()==='+JSON.stringify('致辞：'+expected)),'greeting '+expected);
      const address=await c.evaluate(get(target(0))+'.innerText.trim()');
      assert.equal(address,'投递地址：'+line);
      await d.step('preview',{index,expected,address});await c.shot('greeting-'+index+'-'+expected.length);
    };
    await check(0,'东站\n江南路 1 号\n上海 200000');
    await action('下一收件人');await check(1,'北站\n港湾路 2 号\n三楼\n厦门 361000');
    await action('首记录');
    await c.until(()=>c.evaluate(get('[data-word-merge-position] input')+'?.value==="1"'),'back to first record');
    await action('预览合并结果');
    await paperLine(c,'致辞：«GreetingLine»');
  };
  await preview('Dear Sir or Madam,');
  await action('问候语设置');
  const form='.form-popover form';
  const field=label=>form+' [aria-label="'+label+'"]';
  await d.observe(field('问候语域'));
  await c.valueOf(field('问候语域'),(await greeting()).id);
  await c.valueOf(field('缺少称谓时显示'),defaultGreeting);await c.shot('greeting-settings');
  await c.mouseClick(form+' button[type=submit]');await d.count(3);
  assert.equal((await greeting()).mergeField.fallback,defaultGreeting);
  await d.back('撤销',2);assert.equal((await greeting()).instruction,'GREETINGLINE');
  await d.back('重做',3);assert.equal((await greeting()).mergeField.fallback,defaultGreeting);
  await preview(defaultGreeting);
  await d.save(/^word\/document\.xml$/u);
  assert.equal((await greeting()).mergeField.fallback,defaultGreeting);
  assert.equal((await d.word()).fields.find(f=>f.paragraphId===ids[0]).instruction,'ADDRESSBLOCK');
  c.passed('UI-T315');
}

// Derive the third sheet from a local test workbook. Numeric codes use a
// custom display format. Do not substitute formatted strings for these cells.
function workbookSource(c) {
  const path=join(c.mediaFixture,'__echoink_document_fixtures__','xlsx','xlsx-01-operations-workbook.xlsx');
  const original=readFileSync(path),parts=unzipSync(original);
  const styles='xl/styles.xml',workbook='xl/workbook.xml';
  parts[styles]=strToU8(strFromU8(parts[styles]).replace('formatCode="0.00"','formatCode="000"'));
  parts[workbook]=strToU8(strFromU8(parts[workbook]).replace('name="Readings"','name="Readings" state="hidden"'));
  const text=(ref,v)=>'<x:c r="'+ref+'" t="inlineStr"><x:is><x:t>'+v+'</x:t></x:is></x:c>';
  const row=(n,left,right)=>'<x:row r="'+n+'">'+text('C'+n,left)+right+'</x:row>';
  parts['xl/worksheets/sheet3.xml']=strToU8(
    '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>'+
    row(3,'站点',text('D3','编号'))+values.map(([label],i)=>row(4+i,label,
      '<x:c r="D'+(4+i)+'" s="7"><x:v>'+(1+i)+'</x:v></x:c>')).join('')+'</x:sheetData></x:worksheet>');
  const data=Buffer.from(zipSync(parts));
  const filename='local-merge-stations.xlsx';
  writeFileSync(join(c.project,filename),data,{flag:'wx'});
  if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,filename),data,{flag:'wx'});
  return {filename,verify(){
    assert.deepEqual(readFileSync(path),original);
    assert.deepEqual(readFileSync(join(c.project,filename)),data);
  }};
}

export async function mergeWorkbook(c) {
  const {filename,verify}=workbookSource(c);
  const open=await session();
  for(const [i,name] of stations.entries()){
    if(i)await c.toggleMax(false);
    const d=await setup(c,name,'workbook-'+i,i?bytes=>{
      const s=open(name,bytes);
      try{
        if(s.ast().word.mailMergeSource)s.apply({kind:'word.setMailMergeSource',clear:true});
        return s.save();
      }finally{s.close()}
    }:undefined);
    const p=d.original.blocks.find(b=>b.id && b.text?.length>2);
    await d.clickGlyph('.document-body p[data-paragraph="'+p.id+'"]',1);
    d.action=label=>clickWordRibbon(c,'button[aria-label="'+label+'"]:enabled');
    await c.mouseClick('[data-office-tab="reference"]');await d.action('打开邮件合并');
    const disconnect=selector('断开收件人数据源');
    const unchanged=async()=>{
      await d.count(0);assert.equal((await d.status()).dirty,false);
      assert.equal((await d.word()).mailMergeSource,undefined);await d.observe(disconnect+':disabled');verify();
    };
    await unchanged();await chooseSource(c,d,filename,true);await unchanged();await d.step('file cancelled');
    const form='.form-popover form',field=form+' select[aria-label="工作表"]';
    for(const cancel of [true,false]){
      await chooseSource(c,d,filename);await d.observe(field);
      const sheets=await c.evaluate('Array.from('+get(field)+'.options,o=>[o.textContent,o.value])');
      assert.deepEqual(sheets.map(([name])=>name),['Summary','Stations']);
      await c.valueOf(field,sheets[1][1]);await c.shot('worksheets-'+i+'-'+cancel);
      if(cancel){
        await d.press('Escape','Escape',27);
        await c.until(()=>c.evaluate('!'+get(field)),'cancel worksheet picker');
        await unchanged();await d.step('worksheet cancelled',{sheets});
      }else await c.mouseClick(form+' button[type=submit]');
    }
    const verifyTable=async()=>{
      const x=(await d.word()).mailMergeSource;
      assert.deepEqual(x.columns,['站点','编号']);assert.deepEqual(x.records,values);verify();
      await d.step('snapshot from numeric IDs',{columns:x.columns,records:x.records});
    };
    await d.count(1);await verifyTable();await d.observe(disconnect+':enabled');
    await d.back('撤销',0);await unchanged();await d.back('重做',1);await verifyTable();
    await d.action('收件人表');await d.observe(menu);
    assert.deepEqual(await c.evaluate('Array.from(document.querySelectorAll("[data-word-merge-recipient]"),r=>[r.cells[2].textContent,r.cells[3].textContent])'),values);
    await c.shot('workbook-records-'+i);await d.press('Escape','Escape',27);
    const saved=await d.save(allowed);await verifyTable();
    assert.equal(Object.keys(saved).filter(p=>p.startsWith('word/mailMerge/')).length,1);
    assert.ok(!Object.keys(saved).some(p=>/\.xlsx$/iu.test(p)));
    assert.ok(!strFromU8(saved['word/settings.xml']).includes(c.project));
    assert.deepEqual(saved['word/document.xml'],d.before['word/document.xml']);
  }
  c.passed('UI-S001');
}

export async function mergeDirectory(c){
  for (const i of [0,1]) {
    const d=await selectedTemplate(c,i,'directory'),path=join(c.project,d.name),bytes=readFileSync(path);
    const folder=join(c.project,'separate-'+i),name=n=>d.name.replace(/\.docx$/u,'-recipient-'+n+'.docx');
    mkdirSync(folder);
    // Simulate a prior recipient file, then run the same export twice.
    const existing=name(1),unchanged=Buffer.from('untouched');
    writeFileSync(join(folder,existing),unchanged,{flag:'wx'});
    const picker='.path-picker[open]',address=picker+' .path-picker-toolbar input';
    const complete=async cancel=>{
      await d.action('合并到不同新文档');await d.observe(address);
      await d.observe(picker+' .path-picker-list[aria-busy=false]');
      await c.evaluate('(()=>{const path='+get(address)+';path.value='+JSON.stringify(folder)+';path.form.requestSubmit()})()');
      await c.waitForFolder(folder);
      await c.shot('directory-'+i+'-'+cancel+'-'+readdirSync(folder).length);
      await c.mouseClick(picker+(cancel?' [aria-label="取消"]':' .path-picker-accept:enabled'));
      await c.until(()=>c.evaluate('!'+get(picker)),'close merge directory picker');
      assert.deepEqual(readFileSync(path),bytes);
      assert.deepEqual(readFileSync(join(folder,existing)),unchanged);
      assert.equal((await d.status()).dirty,false);await exclusion(d);
    };
    await complete(true);assert.deepEqual(readdirSync(folder),[existing]);
    await d.step('cancel to directory',{files:readdirSync(folder)});
    const contents=new Map();
    for(const round of [1,2]){
      await complete(false);
      const files=readdirSync(folder).sort();
      assert.equal(files.length,1+2*round);
      const results=[];
      for(const [file,data] of contents)assert.deepEqual(readFileSync(join(folder,file)),data);
      for(const recipient of [1,3]){
        const index=round+(recipient===1?1:0);
        const file=name(recipient).replace(/\.docx$/u,(index===1?'':'-'+index)+'.docx');
        const data=readFileSync(join(folder,file));
        const doc=d.open(file,data);
        try{
          const {word}=doc.ast();
          const lines=word.blocks.map(p=>p.text).filter(t=>t?.startsWith('站点：'));
          assert.deepEqual(lines,['站点：'+values[recipient-1].join(' / ')]);
          assert.equal(word.mailMergeSource,undefined);
          assert.deepEqual((await doc.validateSchema()).issues,[]);
          assert.ok(!Object.keys(unzipSync(data)).some(p=>p.startsWith('word/mailMerge/')));
          contents.set(file,data);results.push({file,lines});
          if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,file),data,{flag:'wx'});
        }finally{doc.close()}
      }
      await d.step('separate documents',{round,files,results});
    }
    await complete(true);
    assert.equal(readdirSync(folder).length,5);
    for(const [file,data] of contents)assert.deepEqual(readFileSync(join(folder,file)),data);
    await d.step('cancel without extra files',{files:readdirSync(folder).sort()});
  }
  c.passed('UI-S012');
}

export async function mergeEnvelope(c){
  const d=await selectedTemplate(c,1,'envelope');
  const src=join(c.project,d.name),initial=readFileSync(src);
  const line='.document-body p[data-paragraph="'+d.point.id+'"]';
  await d.clickGlyph(line,2);await ready(c);
  const caret=await d.cursor();
  assert.equal(caret.offset,2);assert.equal(caret.id,d.point.id);
  await d.action('预览合并结果');await d.verify(0,1,2);
  await d.action('下一收件人');await d.verify(2,2,2);
  await c.shot('selected-envelope');
  const form='.form-popover form',sender=form+' textarea[aria-label="寄件地址"]';
  await captureMergeDownloads(c.evaluate);
  try{
    await d.action('生成信封');await d.observe(sender);
    await c.valueOf(sender,'北湾总部\n一号楼');
    await c.mouseClick(form+' button[type=submit]');
    const output=await c.until(()=>c.evaluate('window.__mergeDownloads[0]'),'envelope DOCX');
    const bytes=Buffer.from(output.base64,'base64'),name='local-station-envelope.docx';
    writeFileSync(join(c.savedChecklistSamples??c.project,name),bytes,{flag:'wx'});
    const s=d.open(name,bytes);
    try {
      const {word}=s.ast(),texts=word.blocks.map(p=>p.text),size=word.sections[0].pageLayout;
      await d.step('generated envelope',{texts,size});
      assert.deepEqual(texts,['北湾总部\n一号楼','丙站\nUnit\nOne\n北湾']);
      assert.deepEqual([size.width,size.height],[684,297]);
      assert.match(strFromU8(unzipSync(bytes)['word/document.xml']),/<w:pgSz w:w="13680" w:h="5940"/u);
      assert.deepEqual((await s.validateSchema()).issues,[]);
    }finally{s.close()}
  }finally{await c.evaluate('window.__restoreMergeDownload()')}
  await d.action('预览合并结果');await d.template();
  const dialog='dialog.word-print-preview[open]',pages=dialog+' .word-print-sheets .office-page';
  await d.action('打印所选收件人');await d.observe(pages);
  const rows=await c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(pages)+'),p=>[...p.querySelectorAll("p[data-paragraph]")].map(n=>n.innerText.trim()).filter(t=>t.startsWith("站点：")))');
  assert.deepEqual(rows.flat(),['站点：甲站 / 001','站点：丙站 / 003']);
  assert.ok(rows.filter(r=>r.length).length===2);await c.shot('envelope-print-order');
  await c.mouseClick(dialog+' button[aria-label="关闭"]');
  await c.until(()=>c.evaluate('!'+get(dialog)),'cancel without printing');
  await d.template();await exclusion(d);await ready(c);
  const focus=await d.cursor();await d.step('print closed',{rows,caret,focus});
  assert.equal(focus?.id,caret.id);assert.equal(focus?.offset,caret.offset);
  assert.equal(focus?.visible,true);assert.equal((await d.status()).dirty,false);
  assert.deepEqual(readFileSync(src),initial);
  c.passed('UI-T318');
}
