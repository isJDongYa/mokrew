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
import { parse, read, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { readFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
const name='pdf-core-mokrew-k069-two-engineering-scales-20261214-5e9d.pdf';
const original='pdf-77-calibrated-rectilinear-measurement.pdf';

test('PDF-K-069 localized rulers, precision and sheet dimensions in both coordinate systems across persistence',()=>setup(async ctx=>{
  const {open,send,query,tool}=ctx;
  const {id,path}=await open(name);
  const source=sample(name);
  const status=()=>send('document.status',{id});
  const report=[];
  async function verify(label,rotated){
    const before=await status();
    const cases=[];
    const result=async(user,measureKind='distance')=>{
      const ask=async(space,measurePath)=>(await query(id,'page',{page:1,measureKind,measurePath,space})).measurement;
      const expected=await ask('user',user);
      const vector=user.flatMap((v,i)=>i%2?[]:rotated?[2*user[i+1],2*(320-v)]:[v*2,user[i+1]*2]);
      assert.deepEqual(await ask('page',vector),expected);
      return expected;
    };
    for(const [left,unit,length,area,perimeter,formatted,coordinate] of [[20,'m',25,300,70,'25.00 m',5],[180,'cm',100,4800,280,'100.0 cm',20]]){
      const line=await result([left,30,left+30,70]);
      const box=[left,30,left+30,30,left+30,70,left,70];
      const surface=await result(box,'area'),boundary=await result(box,'perimeter');
      assert.equal(line.calibrated.formatted,formatted);
      assert.deepEqual(line.coordinates.map(c=>[c.x.value,c.y.value]),[[coordinate,coordinate],[4*coordinate,5*coordinate]]);
      for(const [record,v,u,p] of [[line,length,unit,100],[surface,area,unit+'^2',4800],[boundary,perimeter,unit,280]]){
        assert.equal(record.calibrated.value,v);assert.equal(record.calibrated.unit,u);assert.equal(record.paper.value,p);
      }
      cases.push({line,surface,boundary});
    }
    const gaps=[await result([20,30,210,70]),await result([10,180,40,140])];
    for(const unknown of gaps){
      assert.equal(unknown.reason,'no-single-viewport');
      assert.ok(unknown.paper.value>0 && !unknown.calibrated && !unknown.coordinates);
    }
    assert.equal((await status()).revision,before.revision);
    report.push({label,cases,gaps});
  }
  await verify('original',false);
  await tool('document_edit',{id,revision:(await status()).revision,edit:{operation:'setPageGeometry',pageNumber:1,rotation:90}});
  await verify('rotated',true);
  await send('document.command',{id,direction:'undo'});await verify('undo',false);
  await send('document.command',{id,direction:'redo'});await verify('redo',true);
  assert.deepEqual(readFileSync(path),source);
  await send('document.save',{id});
  const saved=readFileSync(path);
  await send('document.discard',{id});
  const reopened=await send('document.open',{path,editor:true});
  assert.notEqual(reopened.id,id);
  const answer=await query(reopened.id,'page',{page:1,measurePath:[60,600,140,540]});
  assert.equal(answer.rotation,90);
  assert.deepEqual(answer.measurement,report[0].cases[0].line);
  assert.deepEqual((await query(reopened.id,'page',{page:1,measurePath:[300,20,360,20,360,60,300,60],
    measureKind:'area',space:'page'})).measurement.calibrated,undefined);
  const values=JSON.parse(execFileSync(verifier,['-c',`import sys,pikepdf,json
with pikepdf.open(sys.argv[1],attempt_recovery=False) as pdf:
 p=pdf.pages[0]
 print(json.dumps([p.Rotate,p.UserUnit,[[float(v.Measure.X[0].C),v.Measure.D[0].D] for v in p.VP]]))`,path]));
  assert.deepEqual(values,[90,2,[[.5,100],[2,10]]]);
  const a=parse(sample(original));
  const check=(geometry,measureKind)=>read(a,{scope:'page',page:1,space:'user',measurePath:geometry,measureKind}).measurement;
  const anisotropic=check([100,200,148,280],'distance');
  assert.equal(+(anisotropic.calibrated.value.toFixed(9)),+Math.hypot(2.4,1.6).toFixed(9));
  const rectangle=check([100,200,148,200,148,500,100,500],'area');
  assert.equal(rectangle.calibrated.value,14.4);
  for(const measurePath of [[1,2,3],[1,2,3,NaN],Array(2050).fill(1)])
    assert.throws(()=>check(measurePath,'distance'));
  assert.deepEqual(sample(name),source);
  save('units',{name,sha256:sha(source),output:sha(saved),original,values,report,anisotropic,rectangle});
}));
