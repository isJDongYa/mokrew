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
import { buildId, installed } from '../document-check.mjs';
// Direct supported edits and same-kind untouched controls.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
import {sha,main,readSource} from '../docx-edition-inputs.mjs';
import {makePackage} from '../docx-wml-roots.mjs';
import {scope} from './vml-cases.mjs';
const [root,dir]=process.argv.slice(2).map(p=>resolve(p));
mkdirSync(dir,{recursive:true});
const source=readSource(root);
const report={source:sha(source),build:buildId(),rows:[]};
for(const name of ['shape','group','arc','curve','image','line','oval','polyline','rect','roundrect']){
  const drawing=id=>'<w:p><w:r><w:pict><v:'+name+' id="'+id+'" title="Example" style="width:72pt;height:48pt" fillcolor="#123ABC"/></w:pict></w:r></w:p>';
  const pkg=makePackage(source,'transitional','document','<w:body>'+drawing('selected')+drawing('control')+'</w:body>','correct',scope);
  const s=open('drawing.docx',pkg.bytes);
  const row={name,source:sha(pkg.bytes),outputs:[]};
  const command={kind:'word.updateDrawing',drawingId:'selected',width:108,height:60,name:'Marked',fillColor:'#135ABC'};
  const check=(session,after)=>{
    const items=session.ast().word.blocks.filter(b=>b.drawingId).map(b=>[b.drawingId,b.width,b.height,b.name]);
    assert.deepEqual(items,[[ 'selected',...after?[108,60,'Marked']:[72,48,'Example']],['control',72,48,'Example']]);
    return items;
  };
  try{
    const original=s.ast();
    assert.equal((await s.validateSchema()).invalidParts,0);
    if(name==='image'){
      // v:image is preserved, not a supported shape-editing command.
      const state=s.state();
      assert.throws(()=>s.apply(command),e=>{row.rejected=e.message;return /legacy drawing was not found/u.test(e.message)});
      assert.strictEqual(s.ast(),original);assert.deepEqual(s.state(),state);
      assert.ok(s.serialize().equals(pkg.bytes));
    }else{
      row.before=check(s,false);
      assert.ok(s.apply(command).changed);
      const changed=s.ast();
      assert.ok(s.undo());assert.strictEqual(s.ast(),original);
      assert.ok(s.redo());assert.strictEqual(s.ast(),changed);
      for(const mode of ['incremental','full']){
        const path=join(dir,'drawing-'+mode+'.docx');
        writeFileSync(path,compileDocxArchive(changed,readOoxmlArchive(pkg.bytes),mode));
        const bytes=readFileSync(path),cold=open('saved.docx',bytes);
        try{
          const read=check(cold,true);
          const xml=strFromU8(unzipSync(bytes)[main]);
          assert.ok(xml.includes(drawing('control').slice(5,-6)));
          assert.equal(xml.match(/fillcolor="#135ABC"/gu)?.length,1);
          assert.equal((await cold.validateSchema()).invalidParts,0);
          row.outputs.push({mode,read,sha:sha(bytes)});
        }finally{cold.close()}
      }
    }
    report.rows.push(row);
  }catch(e){console.error(name);throw e}finally{s.close()}
}
assert.equal(sha(readSource(root)),report.source);
writeFileSync(join(dir,'drawing.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.rows.length,'VML drawing commands');
