import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {copyFileSync,existsSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-64-passive-action-trigger-atlas.pdf';
const generated=file.replace('.pdf','-web.pdf');
export const pdfFastWebFixtures=[file];

export async function checkPdfFastWebDesktop(context) {
  const {openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,shot,toggleMax,resize,passed,savedChecklistSamples}=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='dialog[data-pdf-fast-web][open]';
  const source=join(project,file);
  const original=readFileSync(source);
  const exports=join(project,'optimized-pdf');
  mkdirSync(exports,{recursive:true});
  const environment=await host.runtime.dispatch('environment.list',{});
  assert.ok(environment.groups.find(group=>group.kind==='qpdf').programs.some(program=>program.source==='runtime' && program.version==='12.4.2'));
  await resize(1540,950);
  await openOffice(file,canvas);
  await hit('edit native source','button.document-mode[aria-label="编辑"]');
  await hit('open PDF editing tab',ribbon+'[role=tab][aria-label="编辑"]');
  await hit('append an unsaved native text operation',ribbon+'button[aria-label="添加文字"]');
  await valueOf('.form-popover input[aria-label="文字"]','WEB COPY RETAINS PENDING NATIVE EDIT');
  await hit('submit native edit','.form-popover button[type=submit]');
  await waitForForm();
  const doc=await activeDocument();
  const {content:options}=await host.runtime.dispatch('document.preview',{id:doc,view:'fast-web-options'});
  assert.equal(options.available,true);
  assert.equal(options.version,'12.4.2');
  await hit('open PDF conversion tab',ribbon+'[role=tab][aria-label="转换"]');
  await hit('show fast web settings',ribbon+'button[aria-label="快速 Web 查看"]');
  const download=dialog+' button[aria-label="下载优化的 PDF"]';
  await until(()=>evaluate('Boolean('+ui(download+':not(:disabled)')+')'),
    'the verified QPDF is available to the PDF conversion dialog');
  await shot('checklist-pdf-fast-web-copy');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:exports});
  const saved=join(exports,generated);
  await hit('download the optimized native AST copy',download);
  await until(()=>existsSync(saved),'receive the generated local PDF');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.deepEqual(readFileSync(source),original);
  assert.match(execFileSync('pdfinfo',[saved],{encoding:'utf8'}),/Pages:\s+2[\s\S]*Optimized:\s+yes/u);
  const reopened=await host.runtime.dispatch('document.open',{workspace:context.workspace.id,path:saved});
  const {content}=await host.runtime.dispatch('document.preview',{id:reopened.id,view:'search',query:'WEB COPY RETAINS PENDING NATIVE EDIT'});
  assert.equal(content.matches.length,1);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(saved,join(savedChecklistSamples,generated));
  }
  await toggleMax(false);
  passed('PDF-E219');
}
