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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
const fixture='pdf-core-mokrew-k195-198-duplicated-private-20261214-8e32.pdf';
export const pdfCoreCleanFixtures=[fixture];
export async function checkPdfCoreCleanDesktop({activeDocument,openOffice,until,ui,hit,evaluate,project,host,resize,toggleMax,shot,savedChecklistSamples}){
  const canvas='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const original=readFileSync(join(project,fixture));
  await resize(1480,980);
  await openOffice(fixture,canvas);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  await evaluate(`${ui('button.document-mode[aria-label="编辑"]')}?.click()`);
  await until(async()=>(await status()).mode==='edit','finish changing to edit mode');
  const before=await status();
  await hit('show document protection','[role=tab][aria-label="保护"]');
  await hit('open cleanup scope','button[aria-label="生成清理副本"]');
  const dialog='.pdf-clean-copy[open]';
  for(const key of ['hiddenLayers','discussion','javascript','formValues']){
    const selector=dialog+' input[name="scope"][value="'+key+'"]';
    await until(()=>evaluate(`${ui(selector)}?.checked===false`),'opt in to '+key);
    await evaluate(`${ui(selector)}.click()`);
    assert.ok(await evaluate(`${ui(selector)}.checked`));
  }
  await shot('whole-document-scope');
  await evaluate(`(() => {
    const button=document.querySelector('.pdf-clean-copy[open] footer button');
    if(button.scrollWidth>button.clientWidth+1||button.clientHeight>48)throw new Error('clipped download control');
    const original=HTMLAnchorElement.prototype.click;
    const make=URL.createObjectURL;
    const assets=new Map();
    URL.createObjectURL=function(blob){
      const url=make.call(URL,blob);
      if(blob.type==='application/pdf')assets.set(url,blob);
      return url;
    };
    HTMLAnchorElement.prototype.click=function(){
      if(!this.download.endsWith('-clean.pdf'))return original.call(this);
      HTMLAnchorElement.prototype.click=original;
      URL.createObjectURL=make;
      const name=this.download,blob=assets.get(this.href);
      if(!blob)throw new Error('missing PDF Blob');
      const reader=new FileReader();
      reader.onload=()=>window.cleanDocument={name,base64:reader.result.split(',')[1]};
      reader.readAsDataURL(blob);
    };
  })()`);
  await hit('download a cleaned document',dialog+' button[aria-label="下载 PDF 副本"]');
  const receipt=await until(()=>evaluate('window.cleanDocument'),'capture downloaded bytes');
  assert.equal(receipt.name,fixture.replace('.pdf','-clean.pdf'));
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  const bytes=Buffer.from(receipt.base64,'base64');
  const path=join(project,receipt.name);
  writeFileSync(path,bytes,{flag:'wx'});
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,receipt.name),bytes);
  await toggleMax(false);
  await openOffice(receipt.name,canvas);
  const opened=await activeDocument();
  assert.notEqual(opened,id);
  const preview=async view=>(await host.runtime.dispatch('document.preview',{id:opened,view,page:1})).content;
  const inspected=await preview('clean-copy-options');
  assert.deepEqual(inspected.scopes,{hiddenLayers:0,discussion:0,javascript:0,formValues:0});
  assert.ok(inspected.metadataKeys.includes('Author'));
  execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',`
import pikepdf as pk,sys
pdf=pk.open(sys.argv[1],attempt_recovery=False)
assert not pdf.check_pdf_syntax()
assert str(pdf.Root.AcroForm.Fields[0].T)=='Order number'
assert '/V' not in pdf.Root.AcroForm.Fields[0]
assert len(pdf.pages[0].Annots)==2 and '/OpenAction' not in pdf.Root
s=open(sys.argv[1],'rb').read()+b''.join(o.read_bytes() for o in pdf.objects if isinstance(o,pk.Stream))
for token in ['NOTE-198','KEY-198','SCRIPT-198','DEFAULT-198','APPEARANCE-198','KEEP-HIDDEN-195']:assert token.encode() not in s,token
assert b'PUBLIC-195' in s and b'PRESERVED-198' in s
`,path]);
  await shot('scope-copy-reopened');
}
