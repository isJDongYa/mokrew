import assert from 'node:assert/strict';
import {test} from 'node:test';
import {createXlsxDocumentSession as open,createEmptyXlsxDocumentSession as blank}
  from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';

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
const sheet='workbook:sheet:1',options={preview:false};
const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const read=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
function reject(s,cell){
  const before=s.state(),previous=read(s,cell);
  for(const mode of ['incremental','full']){
    assert.throws(()=>s.compile({mode,target:'compatible-copy',acceptFormulaTextChange:true}),{
      code:'XLSX_UNSAFE_COMPATIBLE_COPY',scope:'conditional-branch',sheetId:sheet,cell,reason:'different',
    });
    assert.deepEqual(s.state(),before);
    assert.deepEqual(read(s,cell),previous);
  }
}
for(const [id,expr] of Object.entries(examples)){
  test(id+' active and dormant branches preserve the same input after refusal',()=>{
    const s=blank(id+'.xlsx',options);
    try{
      s.apply({kind:'document.batch',commands:[set('A1',0),formula('P10','IF($A$1=1,'+expr+',-987654321)')]});
      const original=s.compile().bytes;
      assert.equal(read(s,'P10').value,-987654321);
      reject(s,'P10');
      assert.deepEqual(s.compile().bytes,original);
      s.apply(set('A1',1));
      assert.notEqual(read(s,'P10').value,-987654321);
      reject(s,'P10');
      s.undo();assert.equal(read(s,'P10').value,-987654321);
      s.redo();assert.equal(read(s,'A1').value,1);
      for(const mode of ['incremental','full']){
        const t=open(id+'.xlsx',s.compile({mode}).bytes,options);
        try{
          t.apply(set('A1',0));reject(t,'P10');
        }finally{t.close();}
      }
    }finally{s.close();}
  });
}
test('nested IF, inactive else and a second rewrite in the same formula',()=>{
  const s=blank('nested.xlsx',options);
  try{
    s.apply(formula('C2','IF(TRUE,ERF.PRECISE(0),IF(FALSE,3,FLOOR.PRECISE(0.3,0.1)))'));
    reject(s,'C2');
    s.apply(formula('C2','IF(FALSE,IF(F.DIST(1E-20,2,2,TRUE),3,4),0)'));
    reject(s,'C2');
  }finally{s.close();}
});
test('safe conditional copy stays editable and does not replace the ordinary save',()=>{
  const s=blank('ok.xlsx',options);
  try{
    s.apply({kind:'document.batch',commands:[set('A1',0),set('B2',1),formula('C2','IF(A1=1,ERF.PRECISE(B2),-1)')]});
    const before=s.state();
    for(const mode of ['incremental','full']){
      const result=s.compile({mode,target:'compatible-copy'});
      assert.deepEqual(result.report.compatibility.rewritten,[{sheetId:sheet,cell:'C2'}]);
      const t=open('copy.xlsx',result.bytes,options);
      try{
        assert.equal(read(t,'C2').value,-1);
        assert.equal(read(t,'C2').formula.text,'IF(A1=1,ERF(B2),-1)');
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
      assert.throws(()=>s.compile({target:'compatible-copy'}),{
        code:'XLSX_UNSAFE_COMPATIBLE_COPY',sheetId:sheet,cell:'C2',reason:'unavailable',
      });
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
      const ordinary=open('ordinary.xlsx',s.compile({mode}).bytes,options);
      try{assert.deepEqual(cells.map(c=>read(ordinary,c).formula.text),source);}
      finally{ordinary.close();}
      const copy=s.compile({mode,target:'compatible-copy'});
      assert.deepEqual(copy.report.compatibility.rewritten.map(r=>r.cell),cells);
      assert.deepEqual(cells.map(c=>read(s,c).formula.text),source);
      const t=open('copy.xlsx',copy.bytes,options);
      try{
        assert.match(read(t,'C9').formula.text,/INDEX\(\$B\$3:D\$3/);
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
test('do not infer lost syntax, cross-sheet ranges or shadowed names',async()=>{
  const {analyzeFormulaCompatibility:analyze}=await import('../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCompatibility.js');
  assert.equal(analyze('B3:B6').issues[0].risk,'bare-range');
  for(const expr of ['B3:B6','@B6:B3','@Other!B3:B6','@A1','@E2#'])assert.equal(analyze(expr).proposal,undefined);
  for(const name of ['IF','INDEX','ROW','COLUMN','SINGLE'])assert.equal(analyze('@B3:B6',undefined,new Set([name])).proposal,undefined);
});

// C03/C04 use this same positive control in the VM. Save the four External
// returns named csi-external, cbi-external, cai-external and caf-external (xlsx) and pass their
// directory as the first argument to replay the corresponding handoffs.
test('QUARTILE.INC: the plain and conditional control edit through both compile modes',async()=>{
  const {readFileSync}=await import('node:fs');
  const {join}=await import('node:path');
  const {createHash}=await import('node:crypto');
  const sha=data=>createHash('sha256').update(data).digest('hex');
  const rows=['A1','B1','C1','D1'];
  const values=[[0,2,2,-987654321],[1,4,3,3],[0,1,1,-987654321],[1,2,2,2]];
  const plain='QUARTILE(B1:B5,2)',guard='IF(A1=1,'+plain+',-987654321)';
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
    const source=expr=>expr.replace('QUARTILE','QUARTILE.INC');
    s.apply({kind:'document.batch',commands:[set('A1',0),
      {kind:'sheet.setRange',sheet,startCell:'B1',values:[[2],[1],[3],[0],[5]]},
      formula('C1',source(plain)),formula('D1',source(guard))]});
    const original=s.compile().bytes;
    const [copy,full]=modes.map(mode=>s.compile({mode,target:'compatible-copy'}).bytes);
    assert.equal(sha(copy),sha(full));
    assert.equal(sha(original),sha(s.compile().bytes));
    s.apply({kind:'document.batch',commands:[formula('C1',plain),formula('D1',guard)]});
    for(const mode of modes)assert.equal(sha(copy),sha(s.compile({mode}).bytes));
    const first=edit(copy,0);
    assert.equal(sha(first[0]),sha(first[1]));
    if(process.argv[2]){
      const dir=process.argv[2];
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
