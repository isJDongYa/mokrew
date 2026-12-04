import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const fixture='comparison-96-unprofiled-archive-source.pdf';
const invalid='comparison-53-verapdf-a4-font-missing.pdf';
export const pdfConformanceCopyFixtures=[fixture,invalid];

export async function checkPdfConformanceCopyDesktop({openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,
  shot,toggleMax,resize,passed,savedChecklistSamples,workspace}) {
  const canvas='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-conformance-copy[open]';
  const status=modal+' [role=status]';
  const save=modal+' button[aria-label="下载 PDF/A 副本"]';
  const selected=modal+' select[aria-label="PDF/A 配置"]';
  const generated=fixture.replace(/\.pdf$/u,'-PDF-A-4.pdf');
  const output=join(project,generated);
  const before=readFileSync(join(project,fixture));
  const open=async name=>{
    await openOffice(name,canvas);
    await hit('switch the PDF to native editing','button.document-mode[aria-label="编辑"]');
    await hit('select the conversion ribbon',ribbon+'[role=tab][aria-label="转换"]');
    await hit('open the bounded PDF/A copy dialog',ribbon+'button[aria-label="保存 PDF/A 副本"]');
    await until(()=>evaluate('Boolean('+ui(selected+':not(:disabled)')+')'),'detect the actual local veraPDF program');
  };
  const validate=result=>hit('run the exact selected profile',modal+' button[aria-label="验证副本"]')
    .then(()=>until(()=>evaluate('Boolean('+ui(status+'[data-validation='+JSON.stringify(result)+']')+')'),'show the exact veraPDF conclusion',30000));
  const close=()=>hit('close archive preview',modal+' button[aria-label="关闭"]');
  await resize(1540,950);
  await open(fixture);
  assert.deepEqual(await evaluate('Array.from('+ui(selected)+'.options,option=>option.value)'),['4','4e','4f']);
  await valueOf(selected,'4');
  await validate('valid');
  assert.equal(await evaluate(ui(status)+'.textContent'),'验证通过 · PDF/A-4');
  await shot('pdf-96-archive-copy-fully-validated');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download the validated native bytes',save+':not(:disabled)');
  await until(()=>existsSync(output),'receive the exact validated PDF/A copy');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.deepEqual(readFileSync(join(project,fixture)),before);
  await close();
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await openOffice(generated,canvas);
  const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
  assert.equal(content.profileDeclarations.find(profile=>profile.family==='PDF/A').label,'PDF/A-4');
  await shot('pdf-96-validated-archive-copy-native-reopened');
  await toggleMax(false);
  await open(invalid);
  await validate('failed');
  assert.match(await evaluate(ui(status)+'.textContent'),/1 条规则未通过/u);
  assert.equal(await evaluate(ui(save)+'.disabled'),true);
  assert.ok(await evaluate(ui(modal+' .pdf-conformance-copy-rules')+'.textContent.includes("6.2.10.4.1")'));
  await shot('pdf-96-invalid-candidate-blocks-download');
  await close();
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(output,join(savedChecklistSamples,generated));
  }
  await toggleMax(false);
  passed('PDF-E264');
}
