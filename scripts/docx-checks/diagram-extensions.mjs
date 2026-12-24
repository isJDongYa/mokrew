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
import {test} from 'node:test';
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {select,clean,open,source} from '../docx-session-command.mjs';
import {annotatedDiagram,branch,properties,promotion,parts,options,diagramBlock,inspectArchive} from '../docx-diagram-extensions.mjs';

select('diagram-extensions','D140','promote',(s,w)=>{
  const {drawingId,diagram}=diagramBlock(w);
  const command={kind:'word.changeDiagramLevel',direction:'promote',drawingId,nodeId:branch(diagram).ids[0]};
  const key=properties(diagram).find(p=>p.key.endsWith('recolorImg@val')).key;
  return {
    archive:true,parts,command,invalid:[
      {...command,nodeId:branch(diagram).ids[1]},
      {kind:'word.updateDiagram',drawingId,definition:{part:'data',options:[{key,expected:'1',value:'0'}]}},
    ],
    async read({w,ui,query}){
      const d=diagramBlock(w).diagram;
      const selected=properties(d);
      const start=options(d).indexOf(selected[0]);
      assert.ok(start>0);
      for(let i=0;i<selected.length;i+=24){
        const data=await query('diagrams',{id:drawingId,offset:start+i,limit:24});
        const rows=data.diagram.definitions.find(item=>item.part==='data').items;
        assert.deepEqual(rows,clean(selected.slice(i,i+24)));
      }
      const state=branch(d);
      assert.deepEqual(branch(diagramBlock(ui).diagram),state);
      return state;
    },
    verify({value:a},{value:b}){promotion(a,b);return {initial:a,promoted:b}},
    inspect:inspectArchive,
  };
},annotatedDiagram);

test('Diagram metadata remains namespace-aware and distinguishes false, defaulted and invalid attributes',()=>{
  const name='docx-94-canal-shift-smartart-hierarchy.docx';
  const input=readFileSync(join(source,name));
  const read=alter=>{
    const s=open(name,annotatedDiagram(input,alter));
    try{return properties(diagramBlock(s.ast().word).diagram)}finally{s.close()}
  };
  const props=read(xml=>xml.replace(' val="1"','').replace('lvl="2"','lvl="-2"').replace('ptType="parTrans"','ptType="body"')
    .replace('startAt="3"','startAt="0"').replace('E40237B7','E40237BC'));
  assert.equal(props.some(p=>p.key.includes('cNvPr')),false);
  const flag=props.find(p=>p.key.endsWith('recolorImg@val'));
  assert.equal(flag.defaulted,true);assert.equal(flag.value,'false');
  assert.deepEqual(props.filter(p=>p.issue==='invalid').map(p=>p.value),['-2','body','0']);
  const zero=read(xml=>xml.replace(' val="1"',' val="0"').replaceAll('/2016/12/diagram','/2016/12/unrelated'));
  assert.ok(zero.some(p=>p.key.endsWith('recolorImg@val') && p.value==='0' && !p.issue && !p.defaulted));
  assert.ok(!zero.some(p=>p.key.includes('.lstStyle') || p.key.startsWith('data.ext[4]')));
  assert.ok(zero.some(p=>p.key.startsWith('data.point[')));
});
