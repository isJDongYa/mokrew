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
import { installed } from '../document-check.mjs';
// Run with the directory of 4 x 4 source tables produced by check-docx-table-look.mjs.
import assert from 'node:assert/strict';
import { join, resolve } from 'node:path';
import { writeFileSync } from 'node:fs';
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
import { tableDeclarationProbe } from '../docx-table-declarations.mjs';

const output=resolve(process.argv[2] ?? 'dist/test-results/docx-table-look');
const table=s=>s.ast().word.blocks.find(b=>b.type==='table');
const rows=/<w:tr\b.*?<\/w:tr>/su,cells=/<w:tc\b.*?<\/w:tc>/su;
const xml=child=>'<w:customXml w:element="Band"><w:customXmlPr/>'+child+'</w:customXml>';
const control=(child,lock)=>'<w:sdt><w:sdtPr>'+(lock?'<w:lock w:val="'+lock+'"/>':'')+'</w:sdtPr><w:sdtContent>'+child+'</w:sdtContent></w:sdt>';
const params=(pattern,wrap)=>({transform:doc=>doc.replace(pattern,child=>wrap(child))});
function band(t,axis,action,index,reference=0) {
  const tableId=t.id, row=t.rows[index],cell=t.rows[reference].cells[index];
  return axis==='row'
    ? action==='add'?{kind:'word.insertTableRow',tableId,referenceRowId:row.id,position:'before'}:{kind:'word.deleteTableRow',tableId,rowId:row.id}
    : action==='add'?{kind:'word.insertTableColumn',tableId,referenceCellId:cell.id,gridOffset:0}:{kind:'word.deleteTableColumn',tableId,cellId:cell.id};
}
const ids=t=>t.rows.map(r=>r.cells.map(c=>c.id));
const mapping=(t,src)=>ids(t).map(r=>r.map(id=>src.indexOf(id)));
const indexed=Array.from({length:4},(_,i)=>Array.from({length:4},(_,j)=>4*i+j));
function expected(axis,action,index) {
  const result=indexed.map(row=>[...row]);
  const update=(arr,item)=>action==='add'?arr.splice(index,0,item):arr.splice(index,1);
  if(axis==='row') update(result,[-1,-1,-1,-1]);
  else for(const row of result) update(row,-1);
  return result;
}
async function run(family) {
  const {edit,session,report}=tableDeclarationProbe(output,family);
  for(const [level,pattern] of [['row',rows],['cell',cells]]){
    for(const [wrapper,wrap] of [['xml',xml],['sdt',control],['both',node=>control(xml(node))]]){
      const input=params(pattern,wrap);
      for(const [axis,action,index] of [['column','add',0],['column','add',1],['column','delete',0],['column','delete',1],
        ['row','add',0],['row','add',1],['row','delete',0],['row','delete',1]]){
        let src;
        const label=['bands',level,wrapper,axis,action,index].join('-');
        await edit(label,['WM-06'],input,(s,t)=>{
          src=ids(t).flat();
          s.apply(band(t,axis,action,index));
          assert.deepEqual(mapping(table(s),src),expected(axis,action,index),label);
          s.undo();
          assert.deepEqual(mapping(table(s),src),indexed,label+' undo');
          s.redo();
        },(t,doc,s)=>{
          const got=mapping(t,src);
          assert.deepEqual(got,expected(axis,action,index),label+' reopen');
          assert.equal(t.columnWidths.length,got[0].length);
          assert.equal(readDocxAgentView(s.ast(),{scope:'table',id:t.id}).word.gridIssues,undefined);
          const surviving=!(action==='delete'&&index===0&&(axis==='row'||level==='cell'));
          if(wrapper!=='sdt') assert.equal(doc.includes('w:element="Band"'),surviving||axis==='column'||level==='row');
          if(wrapper!=='xml'&&surviving) assert.match(doc,/<w:sdtContent>/u);
          return {coverage:got};
        });
      }
    }
    for(const lock of ['contentLocked','sdtContentLocked']){
      const input=params(pattern,node=>control(xml(node),lock));
      const s=session(input), t=table(s), before=s.save();
      // Selecting an unwrapped cell in row 2 must not bypass a locked first row or first cell.
      for(const command of [band(t,'column','delete',0,1),band(t,'row','delete',0)]) {
        assert.throws(()=>s.apply(command),/locked/iu);
        assert.equal(s.state().cursor,0);
        assert.deepEqual(s.save(),before);
        report.cases.push({level,lock,rejected:command.kind,unchanged:true});
      }
      s.close();
    }
    const axis=level==='cell'?'column':'row';
    for(const resolution of ['accept','reject']){
      let src;
      const label=['bands',level,'revision',resolution].join('-');
      await edit(label,['WM-06'],params(pattern,xml),(s,t)=>{
        src=ids(t).flat();
        s.apply({kind:'word.setTrackChanges',enabled:true});
        s.apply({...band(t,axis,'delete',0),revisionAuthor:'Test',revisionDate:'2026-12-16T00:00:00Z'});
        const revision=s.ast().word.revisions.at(-1);
        assert.ok(revision,label);
        s.apply({kind:'word.resolveRevision',revisionId:revision.id,resolution});
      },(t,doc)=>{
        const got=mapping(t,src);
        assert.deepEqual(got,resolution==='accept'?expected(axis,'delete',0):indexed,label);
        assert.ok(doc.includes('w:element="Band"'));
        return {coverage:got};
      });
    }
  }
  writeFileSync(join(output,'table-bands-'+family+'.json'),JSON.stringify(report,null,2)+'\n');
  console.log(family,report.edits.length,'edits,',report.cases.length,'blocked');
}
for(const family of ['strict','transitional']) await run(family);
