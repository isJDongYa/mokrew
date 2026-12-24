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
// Instrument version checks and real writes only inside the isolated test host.
// Register before importing the built runtime. Never modify its files on disk.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {registerHooks,syncBuiltinESMExports} from 'node:module';
const installed=new Set();
export function installPptxSaveProbe(){
  // Runtime modules use frozen native sessions and bound provider methods.
  // Instrument their synchronous stage boundaries in memory, preserving the
  // actual dispatch path and all version, archive, backup and disk checks.
  registerHooks({load(url,context,next){
    const raw=next(url,context);
    let names;
    if(url.endsWith('/growth.document.pptx/dist/engine/pptxRuntime/session.js')) names=['serializePackage','acceptSaved'];
    if(url.endsWith('/growth.documents/dist/documents.js')) names=['assertSaveRevision','validate'];
    if(url.endsWith('/growth.documents/dist/storage/versions.js')){
      // Include both metadata reads and content hashing. A raw read alone understates conflict checks.
      const source=Buffer.from(raw.source).toString('utf8').replace(
        /export function readFileVersion\(path, files\) \{([\s\S]*?)\n\}/,
        (_,body)=>{
          installed.add('disk-version');
          return 'export function readFileVersion(path, files) {\n'+
            'const finishStage=globalThis.__pptxSaveStart?.("disk-version", path);try{'+body+
            '\n}finally{finishStage?.()}\n}';
        });
      return {...raw,source};
    }
    if(!names)return raw;
    let source=Buffer.from(raw.source).toString('utf8');
    for(const name of names){
      const expression=new RegExp('^( +)const '+name+' = [^\\n]+=> \\{([\\s\\S]*?)\\n\\1\\};','gm');
      source=source.replace(expression,(whole,indent,body)=>{
        installed.add(name);
        const at=whole.indexOf('=> {')+4;
        return whole.slice(0,at)+'const finishStage=globalThis.__pptxSaveStart?.("'+name+'");try{'+body+
          '\n} finally {finishStage?.()}'+ '\n'+indent+'};';
      });
    }
    return {...raw,source};
  }});
}

export function observePptxSave(service,target,event,t0,failure){
    const files=service.files;
    const clock=()=>performance.now();
    assert.equal(installed.size,5);
    assert.equal(globalThis.__pptxSaveStart,undefined);
    const prev={};
    const startStage=(name,path)=>{
      if(path!==undefined&&path!==target)return;
      const item={name,at:clock()-t0};
      event.stages.push(item);
      return ()=>{item.end=clock()-t0;};
    };
    function span(name,fn){
      const end=startStage(name);
      try{
        const result=fn();
        if(result?.then) return result.finally(end);
        end();return result;
      }catch(error){end();throw error;}
    }
    let active=false,fd=-1,hit=false;
    const fail=()=>{
      hit=true;event.rejectedAt=clock()-t0;
      throw Object.assign(Error('controlled '+failure),{code:failure==='partial'?'ENOSPC':'EACCES'});
    };
    for(const name of ['openSync','writeFileSync','fsyncSync','renameSync','linkSync']){
      const originalFn=fs[name];prev[name]=originalFn;
      fs[name]=function(...values){
        if(!active)return originalFn(...values);
        if(name==='openSync'&&String(values[0]).endsWith('.tmp')&&values[1]==='wx'){
          fd=span('stage-open',()=>originalFn(...values));return fd;
        }
        if(name==='writeFileSync'&&values[0]===fd)return span('stage-write',()=>{
          if(failure==='partial'){originalFn(fd,values[1].subarray(0,63));fail();}
          return originalFn(...values);
        });
        if(name==='fsyncSync'&&values[0]===fd)return span('fsync',()=>originalFn(...values));
        if(['renameSync','linkSync'].includes(name)&&values[1]===target)return span(name,()=>{
          if(failure==='replace')fail();
          return originalFn(...values);
        });
        return originalFn(...values);
      };
    }
    syncBuiltinESMExports();
    globalThis.__pptxSaveStart=startStage;
    const restore=[];
    for(const name of ['save','copyPresentationFile']){
      const original=service[name];
      const descriptor=Object.getOwnPropertyDescriptor(service,name);
      service[name]=function(...args){
        return span('service-'+name,()=>original.apply(this,args));
      };
      restore.push(()=>descriptor?Object.defineProperty(service,name,descriptor):delete service[name]);
    }
    const wrapAtomic=fn=>(file,data,permissions,check)=>{
      if(file!==target)return fn(file,data,permissions,check);
      active=true;
      try {
        return span('atomic',()=>fn(file,data,permissions,check&&((...args)=>span('pre-publish',()=>check(...args)))));
      } finally {active=false;}
    };
    service.files={...files,atomicWrite:wrapAtomic(files.atomicWrite),atomicWriteNew:wrapAtomic(files.atomicWriteNew),
      readFileSync(file,...rest){
        if(file!==target)return files.readFileSync(file,...rest);
        return span('target-read',()=>files.readFileSync(file,...rest));
      }};
    return {hit:()=>hit,close(){
      restore.forEach(reset=>reset());
      service.files=files; delete globalThis.__pptxSaveStart;
      Object.assign(fs,prev);syncBuiltinESMExports();
    }};
}
