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
import { test } from 'node:test';
import { documentCheck, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import { sha as hash } from '../xlsx-function-roundtrip.mjs';
import { join } from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

test('Resolve references, blocked spills and formula groups across revisions', () => {
  const check=documentCheck('xlsx', 'reference-revisions');
  const out=check.output,sheet='workbook:sheet:1';
  const fixtures=check.fixtures;
  const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
  const scalar=cell=>({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text:'A'+cell.slice(1)+'*3'}});
  const query=(s,cell,scope='cell')=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,cell,sheetId:sheet}}).xlsx;
  const value=(s,cell)=>query(s,cell).cell.value;
  const cases=[
    ['syntax','arch07-syntax-fe4741dde0b1.xlsx',set('D3',9),(s,edited)=>{
      const syntax=['B1','C1'].map(cell=>query(s,cell,'syntax'));
      const [b,c]=syntax;
      assert.equal(b.source,'_xlfn.CONCAT("a""b",SUM(A1:A2,$A$2))');
      assert.equal(b.expression.namespace,'_xlfn.');
      assert.equal(b.expression.arguments[0].value,'a"b');
      assert.equal(b.expression.arguments[1].arguments[1].reference,'$A$2');
      assert.equal(c.source,'SUM((A1:A2,A2),A1:A2 A2:A3)');
      assert.equal(c.expression.arguments[0].expression.kind,'union');
      assert.equal(c.expression.arguments[1].kind,'intersection');
      for(const obj of syntax)assert.ok(obj.items.length===obj.total && obj.total>10);
      assert.deepEqual(['B1','C1','D3'].map(ref=>value(s,ref)),['a"b421',423,edited?9:8]);
      return {syntax:syntax.map(({source,items,expression})=>({source,items,expression})),value:value(s,'D3')};
    }],
    ['spill','xlsx-130-already-blocked-dynamic-array.xlsx',set('E11',null),(s,edited)=>{
      const cells=s.ast().worksheets.get(sheet).cells;
      const source=ref=>cells.find(c=>c.reference===ref);
      const values=['E10','E11','E12','G10','I10'].map(ref=>value(s,ref));
      assert.deepEqual(values,edited?[50,60,70,50,7]:['#SPILL!','Occupied cell',null,'#SPILL!',7]);
      const formula=source('E10').formula;
      assert.equal(formula.range.reference,edited?'E10:E12':'E10');
      assert.equal(formula.text,'IF(D10=1,50,{50;60;70})');
      if(edited)for(const ref of ['E11','E12'])assert.equal(source(ref).formulaMembership.masterCell,'E10');
      else{assert.equal(source('E11').content.index,7);assert.equal(source('E12'),undefined)}
      return {values,range:formula.range.reference,text:formula.text};
    }],
    ['group','arch07-group-601712a61d8a.xlsx',scalar('D24'),(s,edited)=>{
      const rows=[];
      for(let i=3;i<=132;i++){
        const ref='D'+i,c=query(s,ref).cell;
        const factor=edited&&i===24?3:2;
        const anchor=!edited||i<24?3:i>24?25:null;
        assert.equal(c.value,(i-2)*factor);
        assert.equal(c.formulaForms.effective,'A'+i+'*'+factor);
        if(anchor===null)assert.equal(c.formula.kind,'normal');
        else{
          assert.equal(c.formula.range,!edited?'D3:D132':i<24?'D3:D23':'D25:D132');
          assert.equal(c.formula.role,i===anchor?'master':'follower');
          if(i!==anchor)assert.equal(c.formula.masterCell,'D'+anchor);
        }
        rows.push({ref,expression:c.formulaForms.effective,source:c.formula,value:c.value});
      }
      if(edited)assert.notEqual(rows[0].source.sharedIndex,rows[22].source.sharedIndex);
      return rows;
    }],
  ];
  const xml=bytes=>strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  for(const [key,name,command,inspect] of cases){
    const file=join(fixtures,name);
    const input=read(file);
    const create=bytes=>open(name,bytes,{calculateOnOpen:true,preview:false});
    const s=create(input),events=[];
    const verify=(s,action,edited)=>{
      const before=s.state(),data=inspect(s,edited);
      assert.deepEqual(s.state(),before);
      events.push({action,revision:before.revision,generation:before.generation,data});return data;
    };
    try{
      const start=verify(s,'before',false);
      const edit=s.prepare(command,s.state());
      assert.deepEqual(verify(s,'unpublished',false),start);
      assert.equal(s.commit(edit.token).changed,true);
      assert.equal(s.state().generation,1);
      const changed=verify(s,'commit',true);
      assert.ok(s.undo());assert.deepEqual(verify(s,'undo',false),start);
      assert.ok(s.redo());assert.deepEqual(verify(s,'redo',true),changed);
      const dest=join(out,key+'.xlsx');
      write(dest,s.serialize());s.close();
      const disk=read(dest),raw=xml(disk);
      if(key==='syntax'){
        const stored=text=>[...text.matchAll(/<f>(.*?)<\/f>/gu)].map(m=>m[1]);
        assert.deepEqual(stored(raw),stored(xml(input)));
      }
      if(key==='group'){
        for(const ref of ['D3:D23','D25:D132'])assert.ok(raw.includes('ref="'+ref+'"'));
        assert.equal(raw.includes('ref="D3:D132"'),false);
        assert.match(raw,/<c r="D24"[^>]*><f>A24\*3<\/f><v>66<\/v>/u);
      }
      if(key==='spill')assert.match(raw,/<f[^>]*ref="E10:E12"[^>]*>/u);
      const cold=create(disk);
      try{
        assert.deepEqual(verify(cold,'reopened',true),changed);
        if(key==='group'){
          for(const [master,expression,probe,num] of [['D25','A25*4','D132',520],['D3','A3*5','D23',105]]){
            const details=cold.readWorkbookView({view:'formula-group',sheet,cell:master});
            assert.equal(details.master,master);
            const cmd={kind:'sheet.editFormulaGroup',sheetId:sheet,master,expression,groupKind:'shared',range:details.range};
            assert.ok(cold.apply(cmd).changed);
            assert.equal(value(cold,probe),num);assert.equal(value(cold,'D24'),66);
            assert.equal(value(cold,'D3'),master==='D3'?5:2);assert.equal(value(cold,'D25'),92);
            events.push({action:'edit-group',cmd,probe,num,exception:value(cold,'D24')});
          }
          const saved=cold.serialize();write(join(out,key+'-both.xlsx'),saved);
          const extra=create(saved);
          try{assert.deepEqual(['D23','D24','D25','D132'].map(c=>value(extra,c)),[105,66,92,520])}finally{extra.close()}
          assert.ok(cold.undo());assert.ok(cold.undo());
        }
        assert.ok(cold.apply(set('K15',417)).changed);
        assert.equal(value(cold,'K15'),417);assert.ok(cold.undo());assert.deepEqual(verify(cold,'next-undo',true),changed);
        assert.ok(cold.redo());assert.equal(value(cold,'K15'),417);
      }finally{cold.close()}
      assert.equal(hash(input),hash(read(file)));
      write(join(out,key+'.json'),JSON.stringify({build:buildId(),name,original:hash(input),
        sha:hash(disk),command,events},null,2)+'\n');
      console.log('verified',key);
    }finally{if(s.ast())s.close()}
  }
});
