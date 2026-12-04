import { randomUUID } from 'node:crypto';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { EnvironmentCandidate } from '@mokrew/contracts/programs';
import type { managedPrograms } from '@mokrew/contracts/domain';

type Files=Pick<FileEnvironment,'mkdirSync'|'atomicWrite'|'rmSync'>;
type Programs=NonNullable<typeof managedPrograms.contract>;
const maximumPng=16*1024*1024;
const maximumInput=128*1024*1024;
const pngHeader=Buffer.from([0x89,0x50,0x4e,0x47,0x0d,0x0a,0x1a,0x0a]);

function render(spawn:ProcessEnvironment['spawn'],program:EnvironmentCandidate,directory:string,source:string,icc:string,page:number,signal:AbortSignal) {
  const [major=0,minor=0]=(program.version ?? '').split('.').map(Number);
  const option=major>1 || minor>=28 ? '-M' : '-O';
  const timeout=AbortSignal.any([signal,AbortSignal.timeout(60_000)]);
  timeout.throwIfAborted();
  return new Promise<Buffer>((resolve,reject)=>{
    const env=Object.fromEntries(['SystemRoot','WINDIR','HOME','USERPROFILE','TEMP','TMP','TMPDIR'].map(key=>[key,process.env[key]]));
    const task=spawn(program.path,['draw','-q','-F','png','-o','-','-r','144','-w','1400','-h','1400','-c','rgb','-L',
      '-m',String(512*1024*1024),option,'1','-e',icc,source,String(page)],{
      stdio:['ignore','pipe','pipe'],signal:timeout,killSignal:'SIGKILL',windowsHide:true,cwd:directory,env,
    });
    const chunks:Buffer[]=[];
    let size=0;
    let details='';
    let cause:Error|undefined;
    task.stdout.on('data',(chunk:Buffer)=>{
      size+=chunk.length;
      if (size<=maximumPng) chunks.push(chunk);
      else task.kill('SIGKILL');
    });
    task.stderr.on('data',(chunk:Buffer)=>{ if (details.length<1000) details+=chunk.toString('utf8').slice(0,1000-details.length) });
    task.once('error',error=>{cause=error});
    task.once('close',code=>{
      if (timeout.aborted) { reject(timeout.reason); return }
      if (cause) { reject(cause); return }
      if (size>maximumPng) { reject(new Error('叠印预览超出输出大小限制。')); return }
      if (code!==0 || size<25) {
        reject(new Error(details.replaceAll(directory,'').trim() || 'MuPDF 未能生成叠印预览。'));
        return;
      }
      const bytes=Buffer.concat(chunks,size);
      if (!bytes.subarray(0,pngHeader.length).equals(pngHeader)) { reject(new Error('MuPDF 叠印预览没有生成有效的 PNG。')); return }
      resolve(bytes);
    });
  });
}

export function pdfOverprintProof(files:Files,spawn:ProcessEnvironment['spawn'],programs:Programs,temporaryRoot=tmpdir()) {
  async function choose(signal:AbortSignal) {
    try { return await programs.resolveProgram('mutool',signal) }
    catch { signal.throwIfAborted(); return undefined }
  }
  return {
    async options(signal:AbortSignal) {
      const program=await choose(signal);
      return program ? {available:true,version:program.version} : {available:false};
    },
    async draw(pdf:Uint8Array,icc:Uint8Array,page:number,signal:AbortSignal) {
      if (!pdf.byteLength || pdf.byteLength>maximumInput) throw new RangeError('叠印预览支持最大 128 MB 的 PDF。');
      if (!icc.byteLength || icc.byteLength>16*1024*1024) throw new RangeError('ICC 配置超出叠印预览的大小限制。');
      const program=await choose(signal);
      if (!program) throw new Error('叠印预览需要管理中心已识别的 MuPDF mutool 1.26.1 或更高版本。');
      const done=programs.track('mutool',program);
      const directory=join(temporaryRoot,randomUUID());
      let created=false;
      try {
        files.mkdirSync(directory,{recursive:true,mode:0o700});
        created=true;
        const proof=join(directory,'proof.icc');
        const source=join(directory,'preview.pdf');
        files.atomicWrite(source,pdf);
        files.atomicWrite(proof,icc);
        return await render(spawn,program,directory,source,proof,page,signal);
      } finally {
        try { if (created) files.rmSync(directory,{recursive:true,force:true}) }
        finally { done() }
      }
    },
  };
}
