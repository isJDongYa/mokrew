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
import { copyFileSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';

const file='pdf-ui-visual-native-backgrounds-20261210.pdf';
export const pdfCoreTextFixtures=[file];
// 23 pt × (2833 − 2111) / 1000 for the declared Type 1 Helvetica-Bold.
const italicX=171.573;
const displacement=23*(2833-2111)/1000;
export const checkPdfKeepTextDesktop=ctx=>scenario(ctx,'preserve-position',italicX);
export const checkPdfFlowTextDesktop=ctx=>scenario(ctx,'inline',italicX-displacement);

async function scenario({activeDocument,openOffice,host,workspace,firstChat,selectChat,rail,ui,project,hit,valueOf,resize,until,
  evaluate,shot,saveDocument,reopenSavedOffice,savedChecklistSamples},flow,expected) {
  const path=join(project,file);
  const canvas='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const button=caption=>'button[aria-label="'+caption+'"]:not(:disabled)';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='.pdf-find-replace[open] ';
  const digest=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const original=digest();
  const widths=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',
    ['-c',`import sys,json,pikepdf
from reportlab.pdfbase.pdfmetrics import stringWidth
with pikepdf.open(sys.argv[1],attempt_recovery=False) as doc:
    font=doc.pages[0].Resources.Font.F2
    assert str(font.BaseFont)=='/Helvetica-Bold' and '/Widths' not in font and '/FontDescriptor' not in font
    assert any(str(a[0])=='/F2' and float(a[1])==23 for a,op in pikepdf.parse_content_stream(doc.pages[0],'Tf'))
    print(json.dumps([round(stringWidth(s,'Helvetica-Bold',23),3) for s in ('BOLD','RED','BOLD PLUS')]))`,path],
    {encoding:'utf8'}));
  assert.deepEqual(widths,[65.159,48.553,132.894]);
  assert.equal(Number((widths[0]-widths[1]).toFixed(3)),displacement);
  const read=async()=>{
    const id=await activeDocument();
    let reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,session:firstChat.id,name:'document_read',input:{id,pdf:{scope:'text'}}});
    if(reply.detailResource) reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok,true,reply.text);
    const {content,document}=JSON.parse(reply.text);
    const italic=content.items.find(item=>item.text==='Italic');
    return {id,revision:document.revision,ast:content.revision,dirty:document.dirty,
      x:italic.x,y:italic.y,text:content.items.map(item=>item.text).join('')};
  };
  await resize(1500,950);
  const session='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if (!await evaluate('Boolean('+ui(session)+')')) await rail('sessions');
  await until(()=>evaluate('Boolean('+ui(session)+')'),'make the editor and Agent use the same session');
  await selectChat(firstChat.id);
  if (!await evaluate('Boolean('+ui('.file-list')+')')) await rail('files');
  // Monotonic observations for the handoff. Keep explicit confirmation,
  // status probing and file verification outside of the edit interval.
  const stages={};
  let start=performance.now();
  const timed=key=>{stages[key]=performance.now()-start;};
  const visible=()=>evaluate('Array.from(document.querySelectorAll(".pdf-stage .pdf-text span"),node=>node.textContent).join("")');
  await openOffice(file,canvas);
  await until(async()=>(await visible()).includes('BOLD'),'visible native title before edit');
  timed('open');
  start=performance.now();
  assert.match(await visible(),/BOLD/);
  timed('read');
  await hit('enter editing',button('编辑')+'.document-mode');
  const before=await read();
  assert.ok(Math.abs(before.x-italicX)<.00001);
  start=performance.now();
  await hit('show PDF search commands',ribbon+'[role=tab][aria-label="开始"]');
  await hit('open native replacement',ribbon+button('查找替换'));
  await valueOf(dialog+'input[aria-label="查找文字"]','BOLD');
  await valueOf(dialog+'input[aria-label="替换为"]',flow==='inline'?'RED':'BOLD PLUS');
  await valueOf(dialog+'select[aria-label="替换排版"]',flow);
  await hit('preview replacement',dialog+button('预览替换范围'));
  timed('prepare');
  start=performance.now();
  await hit('confirm the only matching range',dialog+'input[aria-label="确认第 1 项"]');
  const commit=()=>hit('replace selected letters',dialog+button('替换已确认项目'));
  const effects=dialog+'.pdf-replacement-impact';
  if (flow!=='inline') {
    await until(()=>evaluate(ui(effects)+'.dataset.state==="blocked"'),'report a collision before pressing Apply');
    // Compare integer thousandths, then round to hundredths for the UI.
    const excess=Math.round(widths[2]*1000)-Math.round(widths[0]*1000);
    assert.equal(excess,67735);
    const warning=await evaluate(ui(dialog+'[role=status]')+'.textContent');
    assert.ok(warning.includes('范围 0–4，字符位置 4 起超出。需要 132.89 pt，可用 65.16 pt，多出 '+
      (Math.round(excess/10)/100)+' pt。'),warning);
    assert.deepEqual(await read(),before);
    await commit();
    await until(()=>evaluate("document.querySelector('.pdf-find-replace[open] [role=status]')?.textContent.includes('覆盖相邻文字')"),'show collision before publication');
    assert.deepEqual(await read(),before);
    await shot('pdf-text-conflict');
    await valueOf(dialog+'input[aria-label="替换为"]','RED');
  }
  await until(()=>evaluate(ui(effects)+'.dataset.state==="ready"'),'measure changed glyphs before confirming');
  timed('confirmAndPreview');
  const summary=await evaluate(ui(effects)+'.textContent');
  assert.match(summary,flow==='inline'?/涉及 11 个字形，移位 8 个/:/涉及 4 个字形，移位 1 个/);
  assert.ok(summary.endsWith('最大位移 '+displacement+' pt，替换字体 0 个。'),summary);
  await hit('inspect individual glyph positions',dialog+'.pdf-replacement-glyphs summary');
  const details=await evaluate(ui(dialog+'.pdf-replacement-glyphs ol')+'.textContent');
  assert.equal(details.includes('Times-Italic'),flow==='inline');
  assert.match(details,/Helvetica-Bold.*→/);
  await shot('pdf-k125-'+flow);
  assert.deepEqual(await read(),before);
  start=performance.now();
  await commit();
  await until(async()=>(await visible()).includes('RED'),'visible native title after commit');
  timed('edit');
  const verify=async()=>{
    const after=await read();
    if (after.text!==before.text.replace('BOLD','RED')) return false;
    assert.ok(Math.abs(after.x-expected)<.00001 && Math.abs(after.y-264)<.00001,JSON.stringify(after));
    return after;
  };
  const changed=await until(verify,'Agent sees new native positions');
  assert.equal(digest(),original);
  await shot('pdf-text-'+flow+'-before-save');
  await host.runtime.dispatch('document.command',{id:before.id,workspace:workspace.id,session:firstChat.id,direction:'undo'});
  assert.equal((await read()).text,before.text);
  await host.runtime.dispatch('document.command',{id:before.id,workspace:workspace.id,session:firstChat.id,direction:'redo'});
  const redo=await until(verify,'restore the edit as one command');
  start=performance.now();
  await saveDocument();
  timed('save');
  start=performance.now();
  await reopenSavedOffice(file,canvas);
  await until(async()=>(await visible()).includes('RED'),'physical reopen shows the changed title');
  timed('reopen');
  const reopened=await until(verify,'render the saved replacement');
  assert.notEqual(digest(),original);
  const extracted=execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',
    'import pypdf,sys; print(pypdf.PdfReader(sys.argv[1],strict=True).pages[0].extract_text())',path],{encoding:'utf8'});
  assert.match(extracted,/Plain\s*RED\s*Italic/u);
  assert.doesNotMatch(extracted,/BOLD/u);
  await shot('pdf-text-'+flow+'-reopened');
  if (savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,flow+'.pdf'));
    writeFileSync(join(savedChecklistSamples,flow+'.json'),JSON.stringify({file,original,flow,widths,displacement,before,changed,redo,reopened,summary,details,output:digest(),stages},null,2));
  }
}
