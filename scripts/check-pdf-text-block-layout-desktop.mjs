import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-87-text-block-input.pdf';
export const pdfTextBlockFixtures=[['pdf-87-native-replacement-font.pdf',fixture]];
export async function checkPdfTextBlockDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}=context;
  const source=join(project,fixture), initial=readFileSync(source);
  const dialog='.pdf-text-block-layout[open]';
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden])';
  const paperText='.pdf-stage[data-page="1"] [data-office-pdf-text]';
  const match='LEFT RED TIDE RIGHT';
  const native=async()=>{
    const {content,document}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    return {page:content.pages[0],revision:document.revision};
  };
  await resize(1530,970);
  await openOffice(fixture,canvas);
  await hit('activate native editing','button.document-mode[aria-label="编辑"]');
  await hit('select PDF edit tab',ribbon+' [role=tab][aria-label="编辑"]');
  const before=await native();
  await until(()=>evaluate('[...document.querySelectorAll('+JSON.stringify(paperText)+')].some(run=>run.textContent==='+JSON.stringify(match)+')'),'show the original PDF text block');
  await evaluate(`(() => {
    const span=[...document.querySelectorAll(${JSON.stringify(paperText)})].find(run=>run.textContent===${JSON.stringify(match)});
    const range=document.createRange(); range.setStart(span.firstChild,0); range.setEnd(span.firstChild,span.firstChild.length);
    getSelection().removeAllRanges(); getSelection().addRange(range);
    const r=range.getBoundingClientRect();
    span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+4,clientY:r.top+r.height/2}));
  })()`);
  await hit('open editable native text layout',ribbon+' button[aria-label="原生文字块排版"]:not(:disabled)');
  const status=dialog+' [role=status]';
  const commit=dialog+' button[aria-label="应用排版"]';
  await valueOf(dialog+' textarea','NORTH DOCK EAST WEST SOUTH BAY');
  for(const [label,value] of [['块宽度（pt）','218'],['块高度（pt）','26'],['基线行距（pt）','29'],['首行缩进（pt）','16']]) {
    await valueOf(dialog+' input[aria-label='+JSON.stringify(label)+']',value);
  }
  await valueOf(dialog+' select','justify');
  await hit('review overflow against the chosen dimensions',dialog+' button[aria-label="预览文字范围"]');
  await until(()=>evaluate(ui(status)+'?.textContent.includes("文字超出边界") && Boolean('+ui(dialog+' [data-overflow] .pdf-text-block-overflow')+')'),
    'show text visibly extending outside the measured native bounds');
  assert.equal(await evaluate(ui(commit)+'.disabled'),true);
  const prior=await native();
  assert.equal(prior.revision,before.revision);
  await shot('checklist-pdf-text-block-overflow');
  await valueOf(dialog+' input[aria-label="块高度（pt）"]','100');
  await hit('preview the revised block that fits',dialog+' button[aria-label="预览文字范围"]');
  await until(()=>evaluate(ui(status)+'?.textContent.includes("文字位于指定边界内") && !'+ui(commit)+'.disabled'),
    'show fitting text and enable native apply');
  await shot('checklist-pdf-text-block-fits');
  await hit('apply the chosen paragraph geometry',commit+':not(:disabled)');
  const edited=await until(async()=>!await evaluate('Boolean('+ui(dialog)+')') && (await native()).page,'apply reflow to native AST');
  const footer=page=>page.textItems.find(run=>run.text==='Unchanged footer');
  const footerGeometry=page=>{const {text,x,y,width,fontSize}=footer(page); return {text,x,y,width,fontSize};};
  assert.deepEqual(footerGeometry(edited),footerGeometry(before.page));
  const runs=edited.textItems.filter(run=>run.text!=='Unchanged footer');
  assert.ok(runs.some(run=>Math.abs(run.x-52)<.01));
  assert.ok(runs.some(run=>Math.abs(run.y-116)<.01));
  assert.equal(runs.map(run=>run.text).join(' ').replace(/\s+/gu,' ').trim(),'NORTH DOCK EAST WEST SOUTH BAY');
  await saveDocument();
  assert.deepEqual(readFileSync(source).subarray(0,initial.length),initial);
  await reopenSavedOffice(fixture,canvas);
  const reopened=(await native()).page;
  assert.deepEqual(reopened.textItems.map(({text,x,y})=>[text,x,y]),edited.textItems.map(({text,x,y})=>[text,x,y]));
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(source,join(savedChecklistSamples,'pdf-87-block-layout-desktop-reopened.pdf'));
  }
  await shot('checklist-pdf-text-block-native-after-reopen');
  passed('PDF-E056','PDF-E057','PDF-E068','PDF-E069','PDF-E070');
}
