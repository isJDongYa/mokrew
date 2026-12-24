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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {action,editReady} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep,key} from './check-pdf-local-desktop.mjs';
import {includeSources} from './check-pdf-source-pages-desktop.mjs';

const file='pdf-09-page-organization.pdf';
export const fileScopeFixtures=[file];
export async function checkFileScope(ctx){
  const {hit,until,evaluate,ui,shot,project,host,activeDocument,saveDocument,reopenSavedOffice,savedChecklistSamples:dir}=ctx;
  const positive='docx-72-inspection-appendix.docx';
  const verify=includeSources(ctx,['__echoink_document_fixtures__/docx/'+positive]);
  // Suffix probes only. Neither source is submitted to a CAD converter.
  const probes=['file-filter.dwg','file-filter.dxf'];
  for(const name of probes)copyFileSync(join(project,positive),join(project,name));
  const original=readFileSync(join(project,file));
  await editReady(ctx,file,1);
  const picker='.path-picker[open] ';
  const row=name=>picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']';
  const select=async (tab,cmd)=>{
    await hit('select '+tab,'.document-ribbon [role=tab][aria-label="'+tab+'"]');
    await hit(cmd,'.document-ribbon '+action(cmd)+':enabled');
  };
  for(const [i,[tab,cmd,allowed]] of [['页面','从文件插入页面',positive],['页面','从 PDF 插入页面',file],
    ['转换','批量转为 PDF',positive]].entries()){
    await select(tab,cmd);
    await until(()=>evaluate('!!'+ui(row(allowed))),'allowed file in '+cmd);
    for(const name of probes)assert.equal(await evaluate('!!'+ui(row(name))),false);
    console.log('listed',cmd,allowed,'excluded',probes);
    await shot('pdf-scope-picker-'+i);
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(picker.trim())),'cancel source picker');
  }
  const check=async n=>{
    const data=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    assert.equal(data.pageCount,6);assert.equal(data.attachments.length,n);
  };
  for(const [i,name] of probes.entries()){
    await select('工具','添加附件');
    await hit('attach opaque payload',row(name));
    await hit('retain bytes',picker+'.path-picker-accept:enabled');
    await until(async()=>{
      const state=await host.runtime.dispatch('document.status',{id:await activeDocument()});
      return state.cursor===i+1;
    },'record attachment only');
    await check(i+1);
    await historyStep(ctx,'撤销',i);await check(i);
    await historyStep(ctx,'重做',i+1);await check(i+1);
  }
  verify[0]();
  assert.deepEqual(readFileSync(join(project,file)),original);
  await saveDocument();await reopenSavedOffice(file,'canvas.pdf-page');
  await check(2);
  const output=join(dir,'opaque-attachments.pdf');
  copyFileSync(join(project,file),output);
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import pikepdf,sys,hashlib
with pikepdf.open(sys.argv[1]) as pdf:
 for name in sys.argv[3:]:
  data=pdf.attachments[name].get_file().read_bytes()
  assert data==open(sys.argv[2],'rb').read()
  print('opaque name and original bytes',name,len(data),hashlib.sha256(data).hexdigest())
`,output,join(project,positive),...probes],{encoding:'utf8'}));
  await shot('pdf-scope-opaque-reopened');
}
