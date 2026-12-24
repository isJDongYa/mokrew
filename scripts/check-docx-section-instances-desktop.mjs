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
// DOCX-K-181 uses a private copy of the field report. The original sample
// has one section and no footer. Attach one part, inherited after a restart.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const sectionFieldFixtures=['docx-79-multipage-field-report.docx'];

export function attachPageFields(source,kind='footer') {
  assert.ok(['header','footer'].includes(kind));
  const tag=kind==='header'?'hdr':'ftr';
  const parts=unzipSync(source);
  const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const path='word/'+kind+'1.xml';
  assert.ok(!parts[path]);
  const rewrite=(part,pattern,value)=>{
    const xml=strFromU8(parts[part]);
    assert.match(xml,pattern);
    parts[part]=strToU8(xml.replace(pattern,value));
  };
  rewrite('word/_rels/document.xml.rels',/<\/Relationships>/u,
    '<Relationship Id="rIdK181" Target="'+kind+'1.xml" Type="'+rel+'/'+kind+'"/></Relationships>');
  rewrite('[Content_Types].xml',/<\/Types>/u,
    '<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+kind+'+xml"/></Types>');
  const fields=['PAGE','NUMPAGES','SECTION','SECTIONPAGES'].map(name=>
    '<w:fldSimple w:instr="'+name+'"><w:r><w:t>999</w:t></w:r></w:fldSimple>').join('<w:r><w:t>|</w:t></w:r>');
  parts[path]=strToU8('<w:'+tag+' xmlns:w="'+ns+'"><w:p>'+fields+'</w:p></w:'+tag+'>');
  const layout=strFromU8(parts['word/document.xml']).match(/<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/u)[1];
  assert.match(layout,/w:start="8"/u);
  const first='<w:sectPr><w:'+kind+'Reference w:type="default" r:id="rIdK181"/>'+layout.replace('w:start="8"','w:start="1"')+'</w:sectPr>';
  rewrite('word/document.xml',/<w:body>/u,'<w:body><w:p><w:pPr>'+first+'</w:pPr><w:r><w:t>Front sheet</w:t></w:r></w:p>');
  return zipSync(parts);
}

export async function checkSectionFields(context) {
  if(process.env.MOKREW_DOCX_FIELD_SCOPES==='1')return checkContinuousFieldScopes(context);
  const {project,openOffice,until,evaluate,shot,resize,passed,savedChecklistSamples:out,mouseClick,
    activeDocument,host,workspace,saveDocument,reopenSavedOffice}=context;
  const [name]=sectionFieldFixtures;
  const file=join(project,name);
  const prepared=attachPageFields(readFileSync(file));
  writeFileSync(file,prepared);
  const write=(name,data)=>{if(out)writeFileSync(join(out,name),data)};
  write('two-sections.docx',prepared);
  await resize(1550,936);
  const selector='.office-page footer [data-word-page-field=SECTIONPAGES]';
  await openOffice(name,selector);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await evaluate('Boolean(document.querySelector('+JSON.stringify(edit)+'))'))await mouseClick(edit);
  const results={};
  async function verify(label) {
    const rows=await until(async()=>{
      const list=await evaluate(`[...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(page=>({
        label:page.dataset.pageLabel,section:page.dataset.wordSection,
        fields:Object.fromEntries([...page.querySelectorAll('footer [data-word-page-field]')].map(f=>[f.dataset.wordPageField,f.textContent]))
      }))`);
      if(list.length>2 && list.every(r=>r.fields.SECTIONPAGES && r.fields.PAGE!=='999'))return list;
    },'resolve all footer instances');
    results[label]=rows;
    write('page-instances.json',JSON.stringify(results,null,2)+'\n');
    assert.equal(new Set(rows.map(r=>r.section)).size,2);
    assert.notEqual(rows[0].section,rows[1].section);
    for(const [i,row] of rows.entries()) {
      const number=i?String(i+7):'1';
      assert.equal(row.label,number);
      assert.deepEqual(row.fields,{PAGE:number,NUMPAGES:String(rows.length),SECTION:i?'2':'1',
        SECTIONPAGES:i?String(rows.length-1):'1'},label+' page '+(i+1)+' '+JSON.stringify(row));
    }
    await evaluate("document.querySelectorAll('.document-body .office-page footer')[1].scrollIntoView({block:'center'})");
    await shot('docx-k181-'+label);
  }
  await verify('open');
  const id=await activeDocument();
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{id,...input}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
    assert.ok(result.ok,result.text);
    return JSON.parse(result.text);
  };
  const paragraphId=await evaluate("document.querySelector('.document-body .office-page p[data-paragraph]').dataset.paragraph");
  const before=(await invoke('document_read',{word:{scope:'paragraph',id:paragraphId}})).content.word;
  assert.equal(before.text,'Front sheet');
  await invoke('document_edit',{revision:(await host.runtime.dispatch('document.status',{id})).revision,
    command:{kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:5,text:'Cover'}});
  const changed=async expected=>until(()=>evaluate("document.querySelector('.document-body .office-page p[data-paragraph]').textContent==="+JSON.stringify(expected)),'visible cover '+expected);
  await changed('Cover sheet');
  for(const [action,expected] of [['撤销','Front sheet'],['重做','Cover sheet']]) {
    await mouseClick('.document-ribbon:not([hidden]) button[aria-label="'+action+'"]:enabled');
    await changed(expected);
    await verify(expected==='Front sheet'?'undo':'redo');
  }
  await saveDocument();
  const saved=readFileSync(file);
  write('reopened.docx',saved);
  const part='word/footer1.xml';
  assert.deepEqual(unzipSync(saved)[part],unzipSync(prepared)[part]);
  await reopenSavedOffice(name,selector);
  await changed('Cover sheet');
  await verify('reopened');
  assert.deepEqual(results.reopened,results.open);
  passed('DOCX-K-181');
}

// WF-042/044/045/054/055. A shared page contains two independently
// numbered sections. Drive reflow with native AST edits and commit from the ribbon.
async function checkContinuousFieldScopes(context){
  const {probe}=await import('./check-docx-page-geometry-desktop.mjs');
  const {evaluate,until,shot,passed,hit,host,activeDocument}=context;
  const test=probe(context,sectionFieldFixtures[0]);
  const sec=(type,number='')=>'<w:sectPr><w:type w:val="'+type+'"/><w:pgSz w:w="8640" w:h="10800"/>'+
    '<w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720" w:header="300" w:footer="300" w:gutter="0"/>'+
    number+'</w:sectPr>';
  const fields=keys=>keys.map(key=>'<w:fldSimple w:instr="'+key+'"><w:r><w:t>999</w:t></w:r></w:fldSimple>').join('<w:r><w:t>|</w:t></w:r>');
  const batch=['PAGE','SECTION','SECTIONPAGES','NUMPAGES'];
  const p=(i,runs,section='')=>'<w:p w14:paraId="'+String(40700000+i)+'"><w:pPr><w:snapToGrid w:val="0"/>'+
    '<w:spacing w:before="0" w:after="0" w:line="600" w:lineRule="exact"/>'+section+'</w:pPr>'+runs+'</w:p>';
  const head=p(0,fields([...batch,'PAGEREF Later']),sec('nextPage','<w:pgNumType w:start="8"/>'));
  const next=p(1,fields(batch));
  const rows=Array.from({length:10},(_,i)=>p(i+2,'<w:r><w:t>Detail '+i+'</w:t></w:r>')).join('');
  const foot=p(12,'<w:bookmarkStart w:id="1" w:name="Later"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id="1"/>'+fields(batch));
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+head+next+rows+foot+sec('continuous')+'</w:body>'));
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word;
  const cache=async()=>(await read()).fields.filter(f=>f.sourcePartPath==='word/document.xml').map(f=>f.result);
  const inspect=()=>evaluate("Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),p=>({label:p.dataset.pageLabel,rows:Array.from(p.querySelectorAll('p[data-paragraph]'),n=>[n.dataset.paragraph,...Array.from(n.querySelectorAll('[data-word-page-field]'),f=>f.textContent)])}))");
  const check=async(name,count)=>{
    const pages=await until(async()=>{const pages=await inspect(); if(pages.length===count)return pages;},'actual paper count for '+name);
    test.report(name,pages);
    const labels=Array.from({length:count},(_,i)=>String(i+8));
    assert.deepEqual(pages.map(p=>p.label),labels);
    const expected=[['8','1','1',String(count),labels.at(-1)],['8','2',String(count),String(count)],
      [labels.at(-1),'2',String(count),String(count)]];
    assert.deepEqual(pages.flatMap(p=>p.rows.filter(row=>row.length>1).map(row=>row.slice(1))),expected);
    assert.deepEqual(pages[0].rows.slice(0,2).map(row=>row[0]),['word:para:40700000','word:para:40700001']);
    return expected.flat();
  };
  const history=async label=>{
    const button='.document-ribbon:not([hidden]) button[aria-label="'+label+'"]:enabled';
    await until(()=>evaluate('Boolean(document.querySelector('+JSON.stringify(button)+'))'),label+' is ready');
    await test.history(label);
  };
  await test.open();
  await check('continuous',1);
  for(const section of (await read()).sections){
    await test.edit({kind:'word.setSectionLayout',sectionId:section.id,pageWidth:432,pageHeight:300,orientation:'landscape'});
  }
  await check('smaller-paper',2);
  await test.edit({kind:'word.setParagraphFormat',paragraphId:'word:para:40700012',paragraphFormat:{pageBreakBefore:true}});
  const expected=await check('new-page',3);
  await history('撤销');
  await check('undo-page',2);
  await history('重做');
  await check('redo-page',3);
  const old=await cache();
  assert.deepEqual(old,Array(13).fill('999'));
  await hit('Open References','[role=tab][aria-label="引用"]');
  await hit('Commit the reflowed body fields','.document-ribbon button[aria-label="更新所有正文域"]:not(:disabled)');
  const equals=async values=>JSON.stringify(await cache())===JSON.stringify(values);
  await until(()=>equals(expected),'native cache follows physical page labels');
  await history('撤销');
  await until(()=>equals(old),'field cache undo');
  await history('重做');
  await until(()=>equals(expected),'field cache redo');
  await shot('docx-field-scopes-updated');
  await test.reopen();
  await check('reopened',3);
  assert.deepEqual(await cache(),expected);
  test.report('native-cache',{old,expected});
  passed('WF-042','WF-044','WF-045','WF-054','WF-055');
}
