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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { xlsxPart } from '../xlsx-session.mjs';
import { blank, open, read, set, formula, sha, sheet } from '../xlsx-function-roundtrip.mjs';

const examples={
  E071:'F.DIST(1E-20,2,2,TRUE)',E107:'FLOOR.PRECISE(0.3,0.1)',
  E158:'INTRATE(45100,45000,100,105,3)',E159:'INTRATE(45000,45100,0,105,2)',
  E210:'PRICEDISC(45100,45000,0.05,100,3)',E211:'PRICEDISC(45000,45000,0.05,100,3)',
  E212:'PRICEDISC(45000,45100,-0.1,100,3)',E246:'RECEIVED(45100,45000,100,0.05,3)',
  E281:'TBILLEQ(45001,45000,0.05)',E282:'TBILLEQ(45000,45400,0.05)',
  E293:'TBILLPRICE(45000,45000,0.05)',E294:'TBILLPRICE(45100,45000,0.05)',
  E295:'TBILLPRICE(45000,45400,0.05)',E307:'TBILLYIELD(45000,45000,98)',
  E308:'TBILLYIELD(45000,45400,98)',E328:'YIELDDISC(45100,45000,98,100,3)',
  E329:'YIELDDISC(45000,45100,0,100,3)',E332:'YIELDMAT(45000,45100,45050,0.06,99,3)',
};
const options={preview:false};
function checkSource(s,cell){
  const before=s.state(),previous=read(s,cell);
  for(const mode of ['incremental','full']){
    const out=s.compile({mode,inspectCompatibility:true});
    assert.ok(out.report.compatibility.examples.some(e=>e.cell===cell));
    const reopened=open('branches.xlsx',out.bytes,options);
    try{
      const expected=[previous.formula.text,previous.valueKind,previous.value];
      for(const recalc of [false,true]){
        if(recalc)reopened.apply({kind:'workbook.recalculate'});
        const c=read(reopened,cell);
        assert.deepEqual([c.formula.text,c.valueKind,c.value],expected);
      }
    }finally{reopened.close()}
    assert.deepEqual(s.state(),before);
    assert.deepEqual(read(s,cell),previous);
  }
}
for(const [id,expr] of Object.entries(examples)){
  test(id+' active and dormant branches preserve the same input after diagnostics',()=>{
    const s=blank(id+'.xlsx',options);
    try{
      s.apply({kind:'document.batch',commands:[set('A1',0),formula('P10','IF($A$1=1,'+expr+',-987654321)')]});
      const original=s.compile().bytes;
      assert.equal(read(s,'P10').value,-987654321);
      checkSource(s,'P10');
      assert.deepEqual(s.compile().bytes,original);
      s.apply(set('A1',1));
      assert.notEqual(read(s,'P10').value,-987654321);
      checkSource(s,'P10');
      s.undo();assert.equal(read(s,'P10').value,-987654321);
      s.redo();assert.equal(read(s,'A1').value,1);
      for(const mode of ['incremental','full']){
        const t=open(id+'.xlsx',s.compile({mode}).bytes,options);
        try{
          t.apply(set('A1',0));checkSource(t,'P10');
        }finally{t.close();}
      }
    }finally{s.close();}
  });
}
test('nested IF, inactive else and a second risk in the same formula',()=>{
  const s=blank('nested.xlsx',options);
  try{
    s.apply(formula('C2','IF(TRUE,ERF.PRECISE(0),IF(FALSE,3,FLOOR.PRECISE(0.3,0.1)))'));
    checkSource(s,'C2');
    s.apply(formula('C2','IF(FALSE,IF(F.DIST(1E-20,2,2,TRUE),3,4),0)'));
    checkSource(s,'C2');
  }finally{s.close();}
});
test('conditional arms remain editable after ordinary save',()=>{
  const s=blank('ok.xlsx',options);
  try{
    s.apply({kind:'document.batch',commands:[set('A1',0),set('B2',1),formula('C2','IF(A1=1,ERF.PRECISE(B2),-1)')]});
    const before=s.state();
    for(const mode of ['incremental','full']){
      const result=s.compile({mode,inspectCompatibility:true});
      assert.ok(result.report.compatibility.examples.some(e=>e.cell==='C2'));
      const t=open('copy.xlsx',result.bytes,options);
      try{
        assert.equal(read(t,'C2').value,-1);
        assert.equal(read(t,'C2').formula.text,read(s,'C2').formula.text);
        t.apply(set('A1',1));assert.ok(Math.abs(read(t,'C2').value-.842700792949715)<1e-12);
        t.apply(set('B2',0));assert.equal(read(t,'C2').value,0);
      }finally{t.close();}
      assert.deepEqual(s.state(),before);
      assert.match(read(s,'C2').formula.text,/ERF\.PRECISE/);
    }
  }finally{s.close();}
});
test('unknown and volatile dormant expressions cannot be approved from matching old caches',()=>{
  const s=blank('pending.xlsx',{...options,random:()=>{throw Error('preview sampled randomness');}});
  try{
    for(const expr of ['RAND()','UNKNOWN_FN(1)']){
      s.apply(formula('C2','IF(FALSE,ERF.PRECISE('+expr+'),7)'));
      checkSource(s,'C2');
      assert.equal(read(s,'C2').value,7);
    }
  }finally{s.close();}
});
test('implicit intersection keeps its row, column, absolute markers, edits and bounds',()=>{
  const s=blank('at.xlsx',options);
  try{
    const formulas=['@B3:B6','_xlfn.SINGLE(B3:B6)','@B3:B6','@$B$3:D$3'];
    const cells=['G4','G5','G8','C9'];
    s.apply({kind:'document.batch',commands:[
      {kind:'sheet.setRange',sheet,startCell:'B3',values:[[27,42,43],[13,1,2],[33,4,5],[18,7,8]]},
      ...cells.map((ref,i)=>formula(ref,formulas[i])),
    ]});
    const source=cells.map(c=>read(s,c).formula.text);
    const values=t=>cells.map(c=>read(t,c).value);
    assert.deepEqual(values(s),[13,33,'#VALUE!',42]);
    for(const mode of ['incremental','full']){
      const saved=s.compile({mode,inspectCompatibility:true});
      const risks=saved.report.compatibility.examples;
      for(const cell of cells)assert.ok(risks.some(e=>e.cell===cell&&e.risks.includes('implicit-intersection')));
      const t=open('at.xlsx',saved.bytes,options);
      try{
        assert.deepEqual(cells.map(c=>read(t,c).formula.text),source);
        assert.deepEqual(values(t),[13,33,'#VALUE!',42]);
        t.apply({kind:'document.batch',commands:[set('B4',22),set('C3',64)]});
        assert.deepEqual(values(t),[22,33,'#VALUE!',64]);
        const u=open('edited.xlsx',t.compile({mode}).bytes,options);
        try{u.apply({kind:'workbook.recalculate'});assert.deepEqual(values(u),[22,33,'#VALUE!',64]);}
        finally{u.close();}
      }finally{t.close();}
    }
  }finally{s.close();}
});
test('distinguish implicit intersection, bare ranges and references',async()=>{
  const {analyzeFormulaCompatibility:analyze}=await xlsxPart('compatibility/formulas.js');
  assert.equal(analyze('B3:B6').issues[0].risk,'bare-range');
  for(const expr of ['@B6:B3','@Other!B3:B6','@B3:B6'])assert.equal(analyze(expr).issues[0].risk,'implicit-intersection');
  for(const expr of ['@A1','@E2#'])assert.equal(analyze(expr).issues.length,0);
});

for(const spelling of ['QUARTILE.INC','QUARTILE'])test(spelling+' guarded and plain formulas survive three edits and a final trial',()=>{
  const rows=['A1','B1','C1','D1'];
  const values=[[0,2,2,-987654321],[1,4,3,3],[0,1,1,-987654321],[1,2,2,2]];
  const plain=(spelling==='QUARTILE.INC'?'_xlfn.':'')+spelling+'(B1:B5,2)',guard='IF(A1=1,'+plain+',-987654321)';
  const modes=['incremental','full'];
  function verify(t,i){
    assert.deepEqual(rows.map(c=>read(t,c).value),values[i]);
    assert.deepEqual(['B2','B3','B4','B5'].map(c=>read(t,c).value),[1,3,0,5]);
    assert.deepEqual(['C1','D1'].map(c=>read(t,c).formula.text),[plain,guard]);
    assert.equal(t.ast().worksheets.get(sheet).cells.length,8);
  }
  function edit(bytes,i){
    const t=open('control.xlsx',bytes,options);
    try{
      verify(t,i);
      t.apply({kind:'workbook.recalculate'});
      verify(t,i);
      if(i===3){
        t.apply(set('B1',4));assert.equal(read(t,'D1').value,3);t.undo();verify(t,i);
        return [];
      }
      const [gate,param]=values[i+1];
      t.apply({kind:'document.batch',commands:[set('B1',param),set('A1',gate)]});
      verify(t,i+1);
      t.undo();verify(t,i);t.redo();verify(t,i+1);
      return modes.map(mode=>{
        const bytes=t.compile({mode}).bytes;
        const next=open('control.xlsx',bytes,options);
        try{verify(next,i+1);}finally{next.close();}
        return bytes;
      });
    }finally{t.close();}
  }
  const s=blank('control.xlsx',options);
  try{
    s.apply({kind:'document.batch',commands:[set('A1',0),
      {kind:'sheet.setRange',sheet,startCell:'B1',values:[[2],[1],[3],[0],[5]]},
      formula('C1',plain),formula('D1',guard)]});
    const [copy,full]=modes.map(mode=>s.compile({mode,inspectCompatibility:true}).bytes);
    assert.equal(sha(copy),sha(full));
    for(const mode of modes)assert.equal(sha(copy),sha(s.compile({mode}).bytes));
    const first=edit(copy,0);
    assert.equal(sha(first[0]),sha(first[1]));
    // Once the two first saves coincide, follow both compiler branches at each later step.
    for(const second of edit(first[0],1)){
      for(const third of edit(second,2))edit(third,3);
    }
    // C03/C04 archived exchanges must independently match the original paired files.
    const dir=process.env.MOKREW_XLSX_FORMULA_CONTROLS;
    if(dir&&spelling==='QUARTILE'){
      const saved=key=>readFileSync(join(dir,key+'.xlsx'));
      const match=(name,bytes)=>assert.equal(sha(saved(name)),sha(bytes),name);
      match('csi',copy);match('cbi',first[0]);
      for(const [i,b] of edit(saved('csi-external'),1).entries()){
        const name=i===0?'cai':'caf';
        match(name,b);edit(saved(name+'-external'),3);
      }
      for(const [i,b] of edit(saved('cbi-external'),2).entries())match(i===0?'cri':'crf',b);
    }
  }finally{s.close();}
});
