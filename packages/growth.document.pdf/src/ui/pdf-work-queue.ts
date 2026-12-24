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
export type PdfWork='input'|'visible'|'prefetch'|'search'|'ocr'|'export';
type Job={kind:PdfWork;page?:number;start:()=>void};
const priority:Record<PdfWork,number>={input:0,visible:1,search:2,ocr:3,export:4,prefetch:5};
const background=(kind:PdfWork)=>kind==='search'||kind==='ocr'||kind==='export';

// A long OCR request and an export must leave capacity for the focused page.
// Only waiting work is reordered. In-flight reads retain their own abort signal.
export class PdfWorkQueue{
  private pending:Job[]=[];
  private running=new Set<Job>();
  private page=1;
  private scheduled=false;
  focus(page:number){
    if(this.page===page)return;
    this.page=page;
    this.schedule();
  }
  run<T>(kind:PdfWork,page:number|undefined,signal:AbortSignal|undefined,read:(signal?:AbortSignal)=>Promise<T>):Promise<T>{
    if(kind==='input'){
      try {signal?.throwIfAborted()} catch(error) {return Promise.reject(error)}
      return read(signal);
    }
    return new Promise<T>((resolve,reject)=>{
      const end=()=>{
        signal?.removeEventListener('abort',abort);
        this.running.delete(job);
        this.schedule();
      };
      const abort=()=>{
        const index=this.pending.indexOf(job);
        if(index>=0)this.pending.splice(index,1);
        try {
          signal?.throwIfAborted();
          reject(new DOMException('Cancelled','AbortError'));
        } catch(error) {
          reject(error??new DOMException('Cancelled','AbortError'));
        }
        end();
      };
      const job:Job={kind,...(page !== undefined && { page }),start:()=>{
        this.running.add(job);
        void Promise.resolve().then(()=>{
          signal?.throwIfAborted();
          return read(signal);
        }).then(value=>{
          signal?.throwIfAborted();
          resolve(value);
        }).catch(reject).finally(end);
      }};
      if(signal?.aborted){abort();return}
      signal?.addEventListener('abort',abort,{once:true});
      this.pending.push(job);
      this.schedule();
    });
  }
  private schedule(){
    if(this.scheduled)return;
    this.scheduled=true;
    queueMicrotask(()=>{
      this.scheduled=false;
      const rank=(job:Job)=>job.kind==='prefetch'&&job.page===this.page?1:priority[job.kind];
      const distance=(job:Job)=>Math.abs((job.page??this.page)-this.page);
      this.pending.sort((a,b)=>rank(a)-rank(b)||distance(a)-distance(b));
      for(const job of [...this.pending]){
        if(this.running.size>=4)break;
        if(job.kind==='prefetch'&&this.running.size>=2)continue;
        if(background(job.kind)&&[...this.running].filter(item=>background(item.kind)).length>=2)continue;
        this.pending.splice(this.pending.indexOf(job),1);
        job.start();
      }
    });
  }
}

export function pdfWorkFor(request:Record<string,unknown>):PdfWork{
  const view=String(request.view??'');
  if(view==='search'||view==='search-matches')return 'search';
  if(view==='ocr')return 'ocr';
  if(request.print===true||view==='text'||view.endsWith('-conversion')||view.endsWith('-copy')||
      ['output-proof','scan-export','compare-pdf','page-image'].includes(view))return 'export';
  if(view==='pdf-accessible-page'||(!view&&request.page!==undefined))return 'visible';
  return 'input';
}
