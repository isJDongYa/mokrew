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
import { choice } from '@mokrew/contracts/response-checks';
import { object, isList, itemAt } from '@mokrew/contracts/field-values';
import {randomUUID} from 'node:crypto';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import type {FileEnvironment,ProcessEnvironment} from '@mokrew/contracts/environment';
import type {managedPrograms} from '@mokrew/contracts/domain';
import {applyPdfDocumentAstMutation,compilePdfDocumentAst,parsePdfDocumentAst} from './engine/pdfRuntime/document/pdfDocumentAst.js';
type PdfTree=ReturnType<typeof parsePdfDocumentAst>;
import {writePdfa4Identification,readPdfXmpPacket} from './engine/pdfRuntime/document/pdfXmpPacket.js';
import {countPdfSignatures} from './engine/pdfRuntime/editing/pdfSignatureEditingPolicy.js';
import { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import {isPdfRef,isPdfStream} from '@mokrew/document/pdf/syntax/pdfValues';
import {decodePdfStreamData} from './engine/pdfRuntime/filters/pdfFilters.js';

const flavors=['4','4e','4f'] as const;
type Flavor=typeof flavors[number];
type Programs=NonNullable<typeof managedPrograms.contract>;
type Files=Pick<FileEnvironment,'mkdirSync'|'atomicWrite'|'rmSync'>;
const inputLimit=128*1024*1024;
const reportLimit=8*1024*1024;
const rows=(value:unknown)=>isList(value)?value.map(object):[];
const validFlavor=choice(...flavors);
function profile(input:unknown):Flavor {
  if(!validFlavor(input)) throw new RangeError('请选择受支持的 PDF/A-4 配置。');
  return input;
}

export function pdfA4ConformanceCandidate(input:Uint8Array|PdfTree,selected:Flavor) {
  const size=input instanceof Uint8Array ? input.byteLength : input.baseModel.originalBytes.byteLength;
  if(!size||size>inputLimit) throw new RangeError('PDF/A 验证支持最大 128 MB 的 PDF。');
  const ast=input instanceof Uint8Array ? parsePdfDocumentAst(input) : input;
  const source=ast.model;
  const root=source.trailer.entries.Root;
  if(!isPdfRef(root)||source.trailer.entries.Encrypt!==undefined||countPdfSignatures(source)) {
    throw new Error('请使用可读取且未签名的 PDF 生成归档副本。');
  }
  const catalog={...source.catalog.entries};
  const resolved=source.resolve(catalog.Metadata);
  const old=isPdfStream(resolved)?resolved:undefined;
  if(catalog.Metadata!==undefined&&!old) throw new Error('PDF Catalog metadata is not a stream');
  const packet=old?decodePdfStreamData(old.data,old.dict):undefined;
  const declarations=packet?readPdfXmpPacket(packet).declarations:[];
  if(declarations.some(value=>value.label==='PDF/A-'+selected&&'revision' in value&&value.revision==='2020')) {
    return compilePdfDocumentAst(ast);
  }
  const metadata=pdfRef(maxPdfObjectNumber(source)+1);
  const entries: import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue['entries']={...old?.dict.entries,Type:pdfName('Metadata'),Subtype:pdfName('XML')};
  for(const key of ['Filter','DecodeParms','DL','Length']) delete entries[key];
  return compilePdfDocumentAst(applyPdfDocumentAstMutation(ast,{objects:[
    {ref:metadata,value:pdfStream(writePdfa4Identification(packet,selected),entries)},
    {ref:root,value:pdfDict({...catalog,Metadata:metadata})},
  ]}));
}

function run(openPipe:ProcessEnvironment['openPipe'],program:string,selected:Flavor,input:string,folder:string,signal:AbortSignal):Promise<unknown> {
  const cancel=AbortSignal.any([signal,AbortSignal.timeout(60_000)]);
  cancel.throwIfAborted();
  return new Promise((resolve,reject)=>{
    const env=Object.fromEntries(['PATH','Path','JAVA_HOME','SystemRoot','WINDIR','HOME','USERPROFILE','TEMP','TMP','TMPDIR'].map(key=>[key,process.env[key]]));
    const {child,close}=openPipe(program,['--format','json','--flavour',selected,input],folder,env);
    const stop=()=>{void close()};
    cancel.addEventListener('abort',stop,{once:true});
    child.stdin.end();
    const chunks:Buffer[]=[];
    let bytes=0,error:Error|undefined;
    child.stdout.on('data',(data:Buffer)=>{
      bytes+=data.length;
      if(bytes<=reportLimit) chunks.push(data);
      else stop();
    });
    child.stderr.resume();
    child.once('error',problem=>{error=problem});
    child.once('close',code=>{
      cancel.removeEventListener('abort',stop);
      try { cancel.throwIfAborted() } catch (error) { reject(error); return }
      if(error) { reject(error); return }
      if(bytes===0||bytes>reportLimit) { reject(new Error('veraPDF 未能生成可读取的验证报告。')); return }
      try {
        const report:unknown=JSON.parse(Buffer.concat(chunks,bytes).toString('utf8'));
        if(code!==0&&code!==1) throw new Error('veraPDF 未能完成文件验证。');
        resolve(report);
      } catch(error) { reject(error) }
    });
  });
}

export function readPdfConformanceReport(value:unknown,selected:Flavor) {
  const root=object(object(value).report);
  const jobs=rows(root.jobs);
  if(jobs.length!==1) throw new Error('veraPDF 报告不包含所请求的单个文件。');
  const result=itemAt(jobs, 0).validationResult;
  const reports=isList(result)?result.map(object):[object(result)];
  const exact=reports.find(entry=>entry.profileName==='PDF/A-'+selected+' validation profile');
  const summary=object(root.batchSummary);
  const checks=object(summary.validationSummary);
  if(!exact||typeof exact.compliant!=='boolean'||summary.failedParsingJobs!==0||summary.failedEncryptedJobs!==0
    ||summary.outOfMemory!==0||summary.veraExceptions!==0||checks.failedJobCount!==0) {
    throw new Error('veraPDF 未完成所选 PDF/A 配置的完整验证。');
  }
  const details=object(exact.details);
  const ruleFailures=Number(details.failedRules);
  if(!Number.isSafeInteger(ruleFailures)||ruleFailures<0||exact.compliant&&ruleFailures!==0) {
    throw new Error('veraPDF 验证报告的规则计数无效。');
  }
  const failures=rows(details.ruleSummaries).filter(rule=>rule.ruleStatus==='FAILED').slice(0,30).map(rule=>({
    clause:String(rule.clause??''),test:String(rule.testNumber??''),description:String(rule.description??'').slice(0,600),
  }));
  return {profile:'PDF/A-'+selected,compliant:exact.compliant,ruleFailures,failures};
}

export function pdfConformanceCopy(files:Files,openPipe:ProcessEnvironment['openPipe'],programs:Programs,temporaryRoot=tmpdir()) {
  async function choose(signal:AbortSignal) {
    try { return await programs.resolveProgram('verapdf',signal); }
    catch { signal.throwIfAborted(); return undefined; }
  }
  return {
    async options(signal:AbortSignal) {
      const tool=await choose(signal);
      return {available:!!tool,version:tool?.version,profiles:flavors};
    },
    async copy(source:Uint8Array|PdfTree,requested:unknown,signal:AbortSignal) {
      const selected=profile(requested);
      const tool=await choose(signal);
      if(!tool) throw new Error('PDF/A 副本验证需要在管理中心识别 veraPDF。');
      const bytes=pdfA4ConformanceCandidate(source,selected);
      if (bytes.length>inputLimit) throw new RangeError('PDF/A 验证支持最大 128 MB 的 PDF。');
      signal.throwIfAborted();
      const folder=join(temporaryRoot,randomUUID());
      const stop=programs.track('verapdf',tool);
      let created=false;
      try {
        files.mkdirSync(folder,{recursive:true,mode:0o700});
        created=true;
        const file=join(folder,'candidate.pdf');
        files.atomicWrite(file,bytes);
        const report=readPdfConformanceReport(await run(openPipe,tool.path,selected,file,folder,signal),selected);
        if(!report.compliant) return report;
        return {...report,base64:Buffer.from(bytes).toString('base64'),size:bytes.byteLength};
      } finally {
        try { if(created) files.rmSync(folder,{recursive:true,force:true}) }
        finally { stop() }
      }
    },
  };
}
