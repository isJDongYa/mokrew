import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';

const fixture='pdf-88-tagged-and-inferred-word-conversion.pdf';
const converted=fixture.replace(/\.pdf$/u,'.docx');
export const pdfDocxConversionFixtures=[fixture];

export async function checkPdfDocxConversionDesktop({openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,
  shot,toggleMax,resize,passed,savedChecklistSamples,workspace}) {
  const nativePdf='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-docx-conversion[open]';
  const preview=modal+' .pdf-docx-conversion-pages .office-page';
  const paper='.document-pages[data-word-pages] .office-page';
  const expected=['Harbor operations','Gate 2 stays closed until the second watch arrives.','Departure','Proceed at slack tide.',
    'Maritime clearance granted.','The untagged second page has two physical lines in one paragraph.','This line starts a new paragraph.'];
  await resize(1530,950);
  await openOffice(fixture,nativePdf);
  await hit('switch the PDF to native editing','button.document-mode[aria-label="编辑"]');
  await hit('select the conversion ribbon',ribbon+'[role=tab][aria-label="转换"]');
  await hit('choose the PDF Word text conversion',ribbon+'button[aria-label="预览文字转 Word"]');
  await valueOf('.form-popover input[aria-label="转换页码范围"]','1-2');
  await hit('preview text flow from both PDF pages','.form-popover button[type=submit]');
  await waitForForm();
  await until(()=>evaluate('Boolean('+ui(preview)+')'),'render the actual Word page in the PDF conversion dialog');
  const rendered=selector=>evaluate(String.raw`(() => {
    const page=${ui(selector)};
    const text=page.innerText.replace(/\s+/g,' ');
    const index=words=>words.map(word=>text.indexOf(word));
    const paragraphs=[...page.querySelectorAll('.office-paragraph,.word-paragraph,p')];
    const heading=paragraphs.find(p=>p.textContent.includes('Harbor operations'));
    const body=paragraphs.find(p=>p.textContent.includes('Gate 2 stays closed'));
    return {positions:index(${JSON.stringify(expected)}),text,
      heading:heading?.firstElementChild && getComputedStyle(heading.firstElementChild).fontWeight,
      body:body?.firstElementChild && getComputedStyle(body.firstElementChild).fontWeight};
  })()`);
  const convertedPage=await rendered(preview);
  assert.ok(convertedPage.positions.every((value,index)=>value>=0 && (!index || value>convertedPage.positions[index-1])));
  assert.doesNotMatch(convertedPage.text,/ARTIFACT|all clear token/u);
  assert.equal(convertedPage.heading,'700');
  assert.equal(convertedPage.body,'400');
  await shot('pdf-88-native-docx-reflow-preview');
  const saved=join(project,converted);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download the actual DOCX that was rendered',modal+' button[aria-label="下载 DOCX"]');
  await until(()=>existsSync(saved),'save the converted native Word file');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await hit('close conversion preview',modal+' button[aria-label="关闭"]');
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await openOffice(converted,paper);
  const native=(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.word;
  assert.deepEqual(native.blocks.map(p=>p.text),expected);
  assert.deepEqual(native.outline.map(p=>[p.level,p.text]),[[0,expected[0]],[1,expected[2]]]);
  const reopened=await rendered(paper);
  assert.deepEqual(reopened.positions,convertedPage.positions);
  await shot('pdf-88-downloaded-word-native-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(saved,join(savedChecklistSamples,converted));
  }
  await toggleMax(false);
  passed('PDF-E213');
}
