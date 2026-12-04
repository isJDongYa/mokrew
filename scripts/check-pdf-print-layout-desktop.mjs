import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-59-canal-print-range-and-paper.pdf';
export const pdfPrintLayoutFixtures = [fixture];
const preview = 'dialog.pdf-print-preview[open]';
const sheet = page => preview + ` [data-pdf-print-page="${page}"]`;
const btn = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const rendered = '.pdf-stage[data-page="1"] canvas.pdf-page';
const pageSizes = file => [...execFileSync('pdfinfo',['-f','1','-l','3','-box',file],{encoding:'utf8'}).matchAll(/^Page\s+\d+ size:\s+([\d.]+) x ([\d.]+) pts/gm)].map(result => result.slice(1,3).map(Number));

export async function checkPdfPrintLayoutDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, call, waitForForm } = context;
  const original = readFileSync(join(project,fixture));
  const openPrint = () => hit('open actual PDF print preview','.document-reading-controls:not([hidden]) '+btn('打印预览'));
  const toolbar = caption => hit(caption,preview+' .panel-toolbar '+btn(caption)+':not(:disabled)');
  const current = page => evaluate(ui(sheet(page))+'?.getBoundingClientRect().toJSON()');
  const ready = count => until(() => evaluate(`document.querySelectorAll(${JSON.stringify(preview+' [data-pdf-print-page]')}).length === ${count}
    && !${ui(preview+' '+btn('打印'))}?.disabled`),'preview settles at the actual chosen page count');
  const measure = (actual, expected) => assert.ok(Math.abs(actual-expected)<1.1,actual+' differs from '+expected);
  const annotation = () => evaluate(`(() => {
    const image = ${ui(sheet(2)+' img')};
    if (!image?.complete || !image.naturalWidth) return null;
    const canvas = document.createElement('canvas'); canvas.width=image.naturalWidth; canvas.height=image.naturalHeight;
    const ctx = canvas.getContext('2d'); ctx.drawImage(image,0,0);
    return [...ctx.getImageData(Math.floor(canvas.width * ${(385+27)/540}),Math.floor(canvas.height * ${1-(62+27)/320}),1,1).data];
  })()`);
  const expectedSizes = {
    actual: [[540,320],[800,1000]],
    letter: [[792,612],[612,792]],
  };
  const downloads = join(project,'print-output'); mkdirSync(downloads,{recursive:true});
  const filename = fixture.replace(/\.pdf$/u,'-print.pdf');
  async function download(name, sizes) {
    const output = join(downloads,filename);
    await toolbar('导出打印版 PDF');
    await until(() => existsSync(output), 'download Chromium print-ready PDF for '+name,30000);
    const found = pageSizes(output);
    assert.equal(found.length,sizes.length);
    found.forEach((box,index) => { measure(box[0],sizes[index][0]); measure(box[1],sizes[index][1]) });
    const saved = join(downloads,name+'.pdf');
    copyFileSync(output,saved);
    const { unlinkSync } = await import('node:fs');
    unlinkSync(output);
    return saved;
  }
  await resize(1470,930);
  await openOffice(fixture,rendered);
  await openPrint();
  await ready(3);
  measure((await current(1)).width,240 * 4/3);
  measure((await current(2)).width,540 * 4/3);
  measure((await current(3)).height,1000 * 4/3);
  const range = preview+' input[aria-label="打印页码范围"]';
  await valueOf(range,'3–2');
  await toolbar('应用打印范围和设置');
  await until(() => evaluate(ui(preview+' [role=status]')+'?.textContent === "页码范围无效"'),'reject a reversed print range');
  await valueOf(range,'2–3');
  await toolbar('应用打印范围和设置');
  await ready(2);
  assert.equal(await current(1),undefined);
  await until(async () => { const pixel=await annotation(); return pixel?.[0]>248 && pixel[1]<5 && pixel[2]>248 && pixel[3]===255 },'actual print layer paints the printable annotation');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  const actual = await download('actual-size',expectedSizes.actual);
  const comment = preview+' input[aria-label="打印批注"]';
  await hit('disable printable review comments',comment);
  await ready(2);
  await until(async () => { const pixel = await annotation(); return pixel && (pixel[3]===0 || pixel[1] > 250) },'print comments are omitted by the native projection');
  await valueOf(preview+' select[aria-label="输出纸张"]','letter');
  await ready(2);
  const landscape = await current(2), portrait = await current(3);
  measure(landscape.width,11*96); measure(landscape.height,8.5*96);
  measure(portrait.width,8.5*96); measure(portrait.height,11*96);
  const artwork = await evaluate(ui(sheet(2)+' img')+'.getBoundingClientRect().toJSON()');
  measure(artwork.width,landscape.width); measure(artwork.width/artwork.height,540/320);
  await shot('checklist-pdf-59-selected-letter-print-layout');
  const letter = await download('letter-no-comments',expectedSizes.letter);
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await toolbar('关闭');
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await hit('enter the original native editor','button.document-mode[aria-label="编辑"]');
  await hit('show edit tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await hit('write a native source text witness','.document-ribbon button[aria-label="添加文字"]');
  await valueOf('.form-popover input[aria-label="文字"]','Print flow native proof');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(fixture,'canvas.pdf-page');
  const saved = await host.runtime.dispatch('document.preview',{ id:await activeDocument(),page:1 });
  assert.ok(saved.content.pages[0].textItems.some(item => item.text==='Print flow native proof'));
  assert.equal(saved.content.pages[0].width,240);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    for (const [source,name] of [[actual,'pdf-59-actual-print-pages.pdf'],[letter,'pdf-59-letter-print-no-comments.pdf'],
      [join(project,fixture),'pdf-59-native-source-reopened.pdf']]) copyFileSync(source,join(savedChecklistSamples,name));
  }
  passed('PDF-R081','PDF-R084','PDF-E258','PDF-E259','PDF-E260','PDF-E261','PDF-V139');
}
