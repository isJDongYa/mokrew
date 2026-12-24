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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {localDocxDriver,dragWordParagraphText} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {collectWordPrint,checkPrintedSheets} from './check-docx-print-parity-desktop.mjs';
export const files=['docx-12-footnotes-across-pages.docx'];
const main='word/document.xml',foot='word/footnotes.xml',rels='word/_rels/document.xml.rels';
const dest='https://example.invalid/guide/17?mode=direct';
const first='Office ',next='Wider official ',external='affinity café',middle=' / ',internal='index fiancé',note='Footnote naïve coöperate.';
const page1='word:para:2ABCAB81',page2='word:para:2ABCAB82';
function fixture(bytes){
  const parts=unzipSync(bytes);
  const run=text=>'<w:r><w:rPr><w:rFonts w:ascii="Baskerville" w:hAnsi="Baskerville"/><w:sz w:val="32"/>'+
    '<w14:ligatures w14:val="standard"/></w:rPr><w:t xml:space="preserve">'+text+'</w:t></w:r>';
  const opening='<w:p w14:paraId="'+page1.slice(-8)+'">'+run(first)+
    '<w:hyperlink r:id="rIdExtended17">'+run(external)+'</w:hyperlink>'+run(middle)+
    '<w:hyperlink w:anchor="IndexEntry">'+run(internal)+'</w:hyperlink><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
  const closing='<w:p w14:paraId="'+page2.slice(-8)+'"><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="3" w:name="IndexEntry"/>'+
    run('Final résumé')+'<w:bookmarkEnd w:id="3"/></w:p>';
  parts[main]=strToU8(strFromU8(parts[main]).replace(/<w:body>[\s\S]*?<w:sectPr\b/u,'<w:body>'+opening+closing+'<w:sectPr'));
  parts[foot]=strToU8(strFromU8(parts[foot]).replace(/<w:footnote w:id="1">[\s\S]*?<\/w:footnote>/u,
    '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> '+note+'</w:t></w:r></w:p></w:footnote>'));
  parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>','<Relationship Id="rIdExtended17" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="'+dest+'" TargetMode="External"/></Relationships>'));
  return zipSync(parts);
}
const norm=s=>s.normalize('NFKC').replace(/[\s\u200b-\u200f]/gu,'');
export async function checkTextLinks(c){
  const name=files[0],file=join(c.project,name),copy=assertTestCopy(c.project,name);
  assert.ok(copy.hash.startsWith('9d52ea333e1d'));
  const seed=fixture(readFileSync(file));writeFileSync(file,seed);
  const d=localDocxDriver(c),report={source:copy.hash,steps:[]};
  const selector='.document-body .office-page[data-document-page="1"]:not(.word-measure) p[data-paragraph="'+page1+'"]';
  const open='.word-print-preview[open] ',sheet=open+'.word-print-sheets .word-print-paper';
  const inspect=async(step,prefix)=>{
    const text=prefix+external+middle+internal;
    const p=await c.until(async()=>{const p=(await d.word()).blocks[0];return p.text.startsWith(text)&&p},step+' AST text');
    assert.deepEqual(p.runs.filter(r=>r.href).map(r=>[r.text,r.href]),[[external,dest],[internal,'#IndexEntry']]);
    assert.ok(p.runs.some(r=>r.noteReference?.noteId==='1'));
    await c.until(()=>c.evaluate('document.querySelector('+JSON.stringify(selector)+')?.textContent.includes('+JSON.stringify(text)+')'),step+' painted ranges');
    report.steps.push({step,text,cursor:(await d.status()).cursor,runs:p.runs.map(({text,href,noteReference,openType})=>({text,href,noteReference,openType}))});
    d.record('links-print',null,report);await c.shot('links-'+step);
  };
  async function output(label,prefix){
    await c.hit('print linked text',(label==='original-link'?'.document-ribbon':'.document-reading-controls')+':not([hidden]) button[aria-label="打印预览"]');
    const result=await checkPrintedSheets(c,label,report,[[1],[2]]);
    const css=await c.evaluate(`(()=>{
      const page=document.querySelector(${JSON.stringify(sheet)}),rect=page.getBoundingClientRect();
      const rows=[...page.querySelectorAll('a[href]')].map(a=>{
        const b=a.getBoundingClientRect();
        return {text:a.textContent,href:a.getAttribute('href'),x:[(b.left-rect.left)/rect.width,(b.right-rect.left)/rect.width],
          y:[(rect.bottom-b.bottom)/rect.height,(rect.bottom-b.top)/rect.height]};
      });
      return rows;
    })()`);
    const data=readFileSync(join(c.savedChecklistSamples,label+'.pdf'));
    const job=getDocument({data:new Uint8Array(data),verbosity:0,isEvalSupported:false});
    const links=[];
    try{
      const pdf=await job.promise,page=await pdf.getPage(1);
      for(const annot of await page.getAnnotations()){
        const target=typeof annot.dest==='string'?await pdf.getDestination(annot.dest):annot.dest;
        links.push({rect:annot.rect,url:annot.url,page:target?await pdf.getPageIndex(target[0])+1:undefined});
      }
    }finally{await job.destroy()}
    result.css=css;result.links=links;d.record('links-print',null,report);
    const [body,end]=result.items.map(item=>norm(item.text.map(t=>t.s).join('')));
    assert.ok(body.includes(norm(prefix+external+middle+internal)),body);
    assert.ok(body.includes(norm(note)),body);assert.ok(end.includes(norm('Final résumé')),end);
    const [,,w,h]=result.items[0].size;
    for(const [expected,match] of [[external,x=>x.url===dest],[internal,x=>x.page===2]]){
      const box=css.find(r=>r.text===expected);assert.ok(box,JSON.stringify(css));
      const assigned=links.filter(match);assert.equal(assigned.length,1,JSON.stringify(links));
      const rect=assigned[0].rect;
      const coords=[box.x[0]*w,box.y[0]*h,box.x[1]*w,box.y[1]*h];
      assert.ok(rect.every((x,i)=>Math.abs(x-coords[i])<1.5),JSON.stringify({expected,rect,coords}));
    }
    assert.ok(links.some(item=>item.page===1));
    if (label==='original-link') await c.evaluate(`(()=>{
      window.selectionTrace=[];
      const trace=e=>{const s=getSelection();selectionTrace.push([e.type,performance.now(),s.toString().slice(0,50),document.activeElement?.className?.slice(0,70),e.target?.className?.slice(0,35)])};
      for (const k of ['pointerdown','pointermove','pointerup','focus','selectionchange','close','beforetoggle'])addEventListener(k,trace,true);
    })()`);
    await c.hit('close print view',open+'button[aria-label="关闭"]');
    await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close print overlay');
    return links.find(link=>link.url===dest).rect;
  }
  await c.resize(1680,1080);await c.evaluate('('+collectWordPrint.toString()+')()');await d.scenario(name);
  await inspect('source',first);const before=await output('original-link',first);
  try{await dragWordParagraphText(c,selector,first,0,first.length-1)}
  finally{await c.evaluate("new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))");d.record('trace-selection',null,await c.evaluate('selectionTrace'))}
  assert.equal(await c.evaluate('getSelection().toString()'),first.trim());
  await d.typing(next.trim());
  await inspect('changed',next);
  await d.history('撤销');await inspect('undo',first);await d.history('重做');await inspect('redo',next);
  await c.saveDocument();copyFileSync(file,join(c.savedChecklistSamples,'linked-text.docx'));
  const saved=unzipSync(readFileSync(file)),initial=unzipSync(seed);
  for(const path of [foot,rels])assert.deepEqual(saved[path],initial[path]);
  await c.reopenSavedOffice(name,'.office-page');await inspect('cold',next);const after=await output('reopened-link',next);
  assert.ok(after[0]>before[0]+5);
  copy.check();c.passed('FL-35');
}
