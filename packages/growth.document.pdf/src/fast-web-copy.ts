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
import { randomUUID } from 'node:crypto';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { managedPrograms } from '@mokrew/contracts/domain';
import type { inspectPdfContainerFields } from './engine/pdfRuntime/document/pdfContainerFields.js';
import { planPdfLinearizedFirstWindow } from './engine/pdfRuntime/document/pdfLinearizedWindow.js';
import { compilePdfDocumentAst, parsePdfDocumentAst } from './engine/pdfRuntime/document/pdfDocumentAst.js';

const limit=128*1024*1024;
type Files=Pick<FileEnvironment,'mkdirSync'|'atomicWrite'|'rmSync'>;
type Programs=NonNullable<typeof managedPrograms.contract>;

function checkCopy(spawn:ProcessEnvironment['spawn'],path:string,input:string,signal:AbortSignal):Promise<void> {
  const cancel=AbortSignal.any([signal,AbortSignal.timeout(60_000)]);
  cancel.throwIfAborted();
  return new Promise((accept,reject)=>{
    const env=Object.fromEntries(['SystemRoot','WINDIR','HOME','USERPROFILE','TEMP','TMP','TMPDIR'].map(key=>[key,process.env[key]]));
    const child=spawn(path,['--check-linearization',input],{
      stdio:['ignore','pipe','pipe'],signal:cancel,killSignal:'SIGKILL',windowsHide:true,env,cwd:tmpdir(),
    });
    let details='';
    // Validation is read-only. The helper cannot supply any bytes to the document.
    child.stdout.resume();
    child.stderr.on('data',(chunk:Buffer)=>{
      if (details.length<1500) details+=chunk.toString('utf8').slice(0,1500-details.length);
    });
    let processError:Error|undefined;
    child.once('error',error=>{processError=error});
    child.once('close',(code,termination)=>{
      try { cancel.throwIfAborted() } catch (error) { reject(error); return }
      if (processError || code!==0) {
        const diagnostic=details.trim().replaceAll(input,basename(input));
        const status=termination??('退出码 '+String(code));
        reject(Object.assign(new Error('QPDF 独立检查失败（'+status+'）。当前文档未更改，可以重新导出。'+diagnostic,
          {cause:processError}),{code:'PDF_HELPER_FAILED',stage:'check-linearization',helper:'qpdf',
          exitCode:code,termination,recovery:'retry-copy'}));
        return;
      }
      accept();
    });
  });
}

export function pdfFastWebCopy(files:Files,spawn:ProcessEnvironment['spawn'],programs:Programs,temporaryRoot=tmpdir()) {
  async function choose(signal:AbortSignal) {
    try {
      return await programs.resolveProgram('qpdf',signal);
    } catch { signal.throwIfAborted() }
    return undefined;
  }
  return {
    async options(signal:AbortSignal) {
      const tool=await choose(signal);
      return {available:true,source:'native',checkVersion:tool?.version};
    },
    async copy(ast:ReturnType<typeof parsePdfDocumentAst>,signal:AbortSignal) {
      signal.throwIfAborted();
      if(ast.baseModel.originalBytes.length>limit)throw new RangeError('快速 Web 查看支持最大 128 MB 的 PDF。');
      // Full rewriting assigns a new pair of file identifiers if the input had none.
      const issues:ReturnType<typeof inspectPdfContainerFields>=ast.source.containerIssues;
      const invalid=issues?.find(issue=>
        !(issue.objectRef==='trailer' && issue.field==='ID' && issue.reason==='missing-required'));
      if(invalid)throw new Error('源文件无法通过结构校验。'+invalid.objectRef+' /'+invalid.field+' ('+invalid.reason+')');
      const bytes=compilePdfDocumentAst(ast,{mode:'full',linearized:true});
      const verified=parsePdfDocumentAst(bytes,{repairPageTree:false,strictPageTree:true,strictContainers:true,strictLinearization:true,signal});
      const linearization=verified.source.linearization;
      if(!linearization || linearization.status!=='valid' || !('firstPage' in linearization)
        || linearization.pageCount!==ast.model.getPages().length || verified.model.objectReferences.unresolved.length)
        throw new Error('线性化副本的页数、对象引用或首页提示表校验失败。');
      // Reopen the first range in isolation. Parsing the whole file can otherwise
      // hide a missing first-page dependency by resolving it in a later section.
      const end = linearization.firstPage.endOffset;
      const prefix = bytes.subarray(0, Math.max(1024, end));
      const window = planPdfLinearizedFirstWindow(prefix, bytes.length, {signal});
      if (window.kind !== 'first-page' || window.end !== end || window.pageCount !== linearization.pageCount)
        throw new Error('线性化副本无法从首段独立解析首页。');
      const tool=await choose(signal);
      signal.throwIfAborted();
      if(tool){
        const stop=programs.track('qpdf',tool);
        const temporary=join(temporaryRoot,randomUUID());
        let created=false;
        try {
          files.mkdirSync(temporary,{recursive:true,mode:0o700});
          created=true;
          const copy=join(temporary,'linearized.pdf');
          files.atomicWrite(copy,bytes);
          await checkCopy(spawn,tool.path,copy,signal);
        } finally {
          try { if (created) files.rmSync(temporary,{recursive:true,force:true}) }
          finally { stop() }
        }
      }
      signal.throwIfAborted();
      return {base64:bytes.toString('base64'),size:bytes.length,pages:linearization.pageCount,
        firstPageBytes:linearization.firstPage.endOffset};
    },
  };
}
