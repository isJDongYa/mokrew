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
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

// Exercise the real preloader in isolated processes. Catching a deliberate
// fault inside the application must not make a forbidden call disappear.
const root = fileURLToPath(new URL('../../',import.meta.url));
const samples = resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR );
const sample = join(samples,'__echoink_document_fixtures__','docx','docx-08-long-document-breaks.docx');
const script = `
  import { readFileSync } from 'node:fs';
  import { channel } from 'node:diagnostics_channel';
  import { installed } from './scripts/document-check.mjs';
  const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
  const { rememberDocxLayout } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/layout.js');
  const { readDocxAgentView, readDocxAgentOverview } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
  const [input,mode] = process.argv.slice(1);
  const s = createDocxDocumentSession(input,readFileSync(input));
  const p = s.ast().word.blocks.find(b=>b.type==='paragraph' && b.text);
  const change={kind:'word.editTextSelection',paragraphId:p.id,startOffset:0,endOffset:0,text:'核'};
  s.apply(change);
  const forbidden=()=>{try{s.serialize()}catch{}};
  let attempted = false;
  const trap = () => {
    if (attempted) return;
    attempted = true;
    if(mode==='async') queueMicrotask(forbidden);
    else forbidden();
  };
  const ast=new Proxy(s.ast(),{get(target,key) {
    if (key==='word' && mode!=='clean') trap();
    return Reflect.get(target,key);
  }});
  if(mode==='batch') {
    const hooked={...change,get text(){trap();return '验'}};
    s.apply({kind:'document.batch',commands:[change,hooked]});
  } else if(mode==='resource') {
    channel('mokrew.docx.engine').subscribe(({stage,detail})=>{
      if(stage==='read-start' && detail==='preview-resource') trap();
    });
    try{s.readPreviewResource('absent.png')}catch{}
  } else if(mode==='selection'){
    const address={paragraphId:p.id,offset:0};
    rememberDocxLayout(ast,'current',{serial:1,environment:'fault-test',pages:[{label:'1',spans:[{...address,start:0}]}],
      selection:{start:address,end:{...address,offset:1}}});
    readDocxAgentView(ast,{scope:'selection'},'current');
  } else if(mode==='default') readDocxAgentOverview(ast,'current');
  else readDocxAgentView(ast,{scope:'paragraph',id:p.id},'current');
  await Promise.resolve();
  s.serialize(); // Allowed after the read or write.
`;

for(const [mode,origin] of [['clean',null],['default','read.'],['paragraph','read.paragraph'],
  ['resource','read.preview-resource'],['selection','read.selection'],['batch','word.editTextSelection'],['async','read.paragraph']]){
  test('DOCX-K-057/257 boundary probe '+mode,()=>{
    const folder=process.argv[3]?join(resolve(process.argv[3]),mode):mkdtempSync(join(tmpdir(),'docx-fault-'));
    mkdirSync(folder,{recursive:true});
    try {
      const result=spawnSync(process.execPath,['--import=./scripts/docx-command-trace.mjs','--input-type=module','-e',script,sample,mode],
        {cwd:root,env:{...process.env,NODE_OPTIONS:'',MOKREW_DOCX_TRACE_DIR:folder,MOKREW_DOCX_VERIFY_AST:'1'},encoding:'utf8',timeout:30000});
      assert.equal(result.status,origin?1:0,result.stderr || result.error?.message);
      const files=readdirSync(folder).filter(f=>f.endsWith('.json'));
      const reports=files.map(f=>JSON.parse(readFileSync(join(folder,f))));
      assert.ok(reports.length);
      for(const {unbalanced,missingProbe,violations,instrumented} of reports){
        assert.equal(unbalanced,false);
        assert.equal(missingProbe,false);
        assert.equal(instrumented.length,6);
        if(!origin){assert.deepEqual(violations,[]);continue}
        assert.ok(violations.length>0);
        assert.ok(violations[0].includes('DOCX AST boundary: '+origin),violations[0]);
        assert.match(violations[0],/serializeOoxmlXml|writeOoxmlArchive/u);
        assert.match(violations[0],/session\.js/u);
      }
    }finally {
      if(!process.argv[3])rmSync(folder,{recursive:true,force:true});
    }
  });
}
