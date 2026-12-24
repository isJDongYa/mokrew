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
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {mkdirSync,readdirSync,readFileSync,writeFileSync} from 'node:fs';
import {owner,tool,page,action} from './check-pdf-core-metrics-desktop.mjs';

const signed='comparison-38-certified-with-later-annotation.pdf';
const plain='arch07-R417-6664a25f.pdf';
export const copyChoicesFixtures=[plain,signed];
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function checkCopyChoices(ctx){
  const {resize,openOffice,host,ui,evaluate,activeDocument,hit,until,call,tree,project,shot,savedChecklistSamples:out}=ctx;
  await owner(ctx);
  await resize(1630,992);
  const directory=join(project,'cancelled');
  mkdirSync(directory,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:directory});
  const dialog='.pdf-clean-copy[open]';
  const report={build:sha(readFileSync(join(tree,'tree-lock.json'))),steps:[]};
  for(const file of [plain,signed]){
    if(file===signed)await ctx.toggleMax(false);
    await openOffice(file,page(1));
    const id=await activeDocument(),path=join(project,file);
    const status=()=>host.runtime.dispatch('document.status',{id});
    const preview=view=>host.runtime.dispatch('document.preview',{id,view});
    const inspect=async()=>{
      const {revision,cursor,historyNode,dirty}=await status();
      const {content}=await tool(ctx,'document_read',{id,pdf:{scope:'compilation',mode:'full'}});
      return {revision,cursor,historyNode,dirty,plan:content.snapshot,digest:sha(readFileSync(path))};
    };
    const initial=await inspect();
    const policy=(await preview('clean-copy-options')).content;
    const isSigned=file===signed;
    assert.equal(policy.signatureImpact,isSigned?'invalidated':undefined);
    if(isSigned){
      await until(()=>evaluate(ui('button.document-mode[aria-label="编辑"]')+'?.disabled===true'),'signed PDF stays read only');
    }else{
      await hit('document tools','button.document-mode[aria-label="编辑"]:enabled');
      await until(async()=>(await status()).mode==='edit','current document edits enabled');
    }
    const before=await inspect();
    if(isSigned)await hit('inspect cleanup impact in the reader',action('检查清理影响'));
    else{
      await hit('protect','[role=tab][aria-label="保护"]');
      await hit('check copy options','.document-ribbon '+action('生成清理副本')+':enabled');
    }
    const text=await until(()=>evaluate(ui(dialog)+'?.innerText'),'cleanup scope confirmation');
    const disabled=await evaluate(ui(dialog+' '+action('下载 PDF 副本'))+'.disabled');
    assert.equal(disabled,isSigned);
    if(isSigned){
      assert.match(text,/现有签名失效/);
      await assert.rejects(preview('clean-copy'),/签名|signature/iu);
    }else{
      assert.match(text,/源文件保留/);
      await hit('choose title',dialog+' input[name="metadata"][value="Title"]');
    }
    await shot(isSigned?'signature-impact':'uncommitted-metadata');
    await hit('cancel before export',dialog+' '+action('关闭'));
    await until(()=>evaluate('!'+ui(dialog)),'close without publishing');
    assert.deepEqual(await inspect(),before);
    assert.deepEqual(readdirSync(directory),[]);
    assert.equal(before.digest,initial.digest);
    report.steps.push({file,policy,disabled,text,before,cancelled:true});
    writeFileSync(join(out,'loss.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Cancelled',file);
  }
}
