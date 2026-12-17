import { randomUUID } from 'node:crypto';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { managedPrograms } from '@mokrew/contracts/domain';
import { parsePdfDocumentModel } from './engine/pdfRuntime/document/pdfDocumentModel.js';
import { inspectPdfLinearization } from './engine/pdfRuntime/document/pdfLinearization.js';

const limit=128*1024*1024;
type Files=Pick<FileEnvironment,'mkdirSync'|'atomicWrite'|'rmSync'>;
type Programs=NonNullable<typeof managedPrograms.contract>;

function execute(spawn:ProcessEnvironment['spawn'],path:string,input:string,signal:AbortSignal):Promise<Buffer> {
  const cancel=AbortSignal.any([signal,AbortSignal.timeout(60_000)]);
  cancel.throwIfAborted();
  return new Promise((accept,reject)=>{
    const env=Object.fromEntries(['SystemRoot','WINDIR','HOME','USERPROFILE','TEMP','TMP','TMPDIR'].map(key=>[key,process.env[key]]));
    const child=spawn(path,['--linearize','--min-version=1.2','--stream-data=preserve','--preserve-unreferenced',input,'-'],{
      stdio:['ignore','pipe','pipe'],signal:cancel,killSignal:'SIGKILL',windowsHide:true,env,cwd:tmpdir(),
    });
    const chunks:Buffer[]=[];
    let size=0,details='';
    child.stdout.on('data',(chunk:Buffer)=>{
      size+=chunk.length;
      if (size<=2*limit) chunks.push(chunk);
      else child.kill('SIGKILL');
    });
    child.stderr.on('data',(chunk:Buffer)=>{
      if (details.length<1500) details+=chunk.toString('utf8').slice(0,1500-details.length);
    });
    let processError:Error|undefined;
    child.once('error',error=>{processError=error});
    child.once('close',(code,termination)=>{
      if (cancel.aborted) { reject(cancel.reason); return }
      if (size>2*limit) { reject(new Error('线性化后的 PDF 超出输出大小限制。')); return }
      if (processError || code!==0 || size<1) {
        const diagnostic=details.trim().replaceAll(input,basename(input));
        const status=termination??(code===0?'输出为空':'退出码 '+String(code));
        reject(Object.assign(new Error('QPDF 线性化失败（'+status+'）。当前文档未更改，可以重新导出。'+diagnostic,
          {cause:processError}),{code:'PDF_HELPER_FAILED',stage:'linearize',helper:'qpdf',
          exitCode:code,termination,recovery:'retry-copy'}));
        return;
      }
      accept(Buffer.concat(chunks,size));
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
      return tool ? {available:true,version:tool.version,source:tool.source==='runtime' ? 'bundled' : 'managed'} : {available:false};
    },
    async copy(input:Uint8Array,signal:AbortSignal) {
      if (!input.byteLength || input.byteLength>limit) throw new RangeError('快速 Web 查看支持最大 128 MB 的 PDF。');
      const tool=await choose(signal);
      if (!tool) throw new Error('快速 Web 查看需要 QPDF 12.4.2 或更高版本，可在管理中心的环境页检查可用程序。');
      const stop=programs.track('qpdf',tool);
      const temporary=join(temporaryRoot,randomUUID());
      let created=false;
      try {
        files.mkdirSync(temporary,{recursive:true,mode:0o700});
        created=true;
        const source=join(temporary,'source.pdf');
        files.atomicWrite(source,input);
        const bytes=await execute(spawn,tool.path,source,signal);
        const model=parsePdfDocumentModel(bytes);
        const linearization=inspectPdfLinearization(model);
        if (!linearization || linearization.status!=='valid' || !('firstPage' in linearization))
          throw new Error('线性化输出的首页或提示表校验失败。');
        return {base64:bytes.toString('base64'),size:bytes.length,pages:linearization.pageCount,
          firstPageBytes:linearization.firstPage.endOffset};
      } finally {
        try { if (created) files.rmSync(temporary,{recursive:true,force:true}) }
        finally { stop() }
      }
    },
  };
}
