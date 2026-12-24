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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { resolve,join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output=resolve(process.argv[3]??'dist/test-results/'+process.argv[1].split('/').at(-1).replace('.mjs',''));
const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const hash=data=>createHash('sha256').update(data).digest('hex');
const evidence={build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),files:[]};
mkdirSync(output,{recursive:true});
const select=(doc,scope,target)=>doc.preview({view:'pptx-agent-ast',selector:{scope,page:1,detail:true,...target}}).pptx;
const shape=(doc,id='2')=>select(doc,'shape',{shapeId:id}).shape;
const slide=(doc,page=1)=>doc.ast().presentation.slides[page-1];
const bytes=file=>readFileSync(join(fixtures,file));
const cmd=(kind,shapeId,fields)=>({kind:'presentation.'+kind,slideId:'256',shapeId,...fields});
const switchProperty=(extension,operation='show',id='2',host)=>cmd('setDrawingExtension',id,{extension,operation,host});
const batch=commands=>({kind:'document.batch',commands});
function apply(doc,command,old,next) {
  old();assert(doc.apply(command).changed);next();assert(doc.undo());old();assert(doc.redo());next();
}
function round(file,label,ids,input,prepare,check,verify,onlyPage=true) {
  const original=bytes(file),source=input??original;
  if(input)writeFileSync(join(output,label+'-in.pptx'),input);
  const pkg=unzipSync(source);
  const doc=open(label+'.pptx',source);
  const run={file,label,ids,derived:!!input,source:hash(source),outputs:[]};
  try {
    run.details=prepare(doc,pkg);
    check(doc,run.details);
    for(const archiveMode of ['full','incremental']) {
      const path=join(output,label+'-'+archiveMode+'.pptx');
      writeFileSync(path,doc.serialize({archiveMode}));
      const written=readFileSync(path),parts=unzipSync(written);
      const changed=[...new Set([...Object.keys(pkg),...Object.keys(parts)])].filter(path=>!path.endsWith('/')&&
        (!pkg[path]||!parts[path]||!Buffer.from(pkg[path]).equals(parts[path])));
      if(onlyPage)assert.deepEqual(changed,[slide(doc).partPath]);
      const reload=open(path,written);
      try {check(reload,run.details);verify(parts,pkg,run.details,reload)}finally{reload.close()}
      run.outputs.push({archiveMode,sha256:hash(written),changed});
    }
  } finally {doc.close()}
  assert.equal(hash(bytes(file)),hash(original));
  evidence.files.push(run);console.log(ids,label);
}
function finish(name) { writeFileSync(join(output,name+'.json'),JSON.stringify(evidence,null,2)+'\n'); }
export const saved=path=>readFileSync(join(output,path));
export {open,hash,evidence,select,shape,slide,bytes,cmd,switchProperty,batch,apply,round,finish};
