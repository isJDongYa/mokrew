import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const root=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
const engine=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(engine,'session.js')));
const id='workbook:sheet:1',ledger='workbook:sheet:2';
const opts={preview:false},path='xl/worksheets/locked.xml',view='sheet-compatible-copy';
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const inspect=s=>s.readWorkbookView({view,inspect:true});
const copy={target:'compatible-copy',acceptSheetDataProjection:true};
const source=family=>readFileSync(join(root,'xlsx-39-'+family+'-calibration-schema.xlsx'));
const document=bytes=>open('branch.xlsx',bytes,opts);
const xml=(bytes,name=path)=>strFromU8(unzipSync(bytes)[name]);
const set=(cell,value,sheet=ledger)=>({kind:'sheet.setCell',sheet,cell,value});
function modify(bytes,fn){
  const z=unzipSync(bytes),prev=strFromU8(z[path]),next=fn(prev);
  assert.notEqual(prev,next);
  z[path]=strToU8(next);
  return Buffer.from(zipSync(z));
}
function check(s,family,total){
  const value=(cell,sheetId=id)=>read(s,{scope:'cell',sheetId,cell}).cell.value;
  assert.equal(s.ast().source.standard.profile,family);
  assert.deepEqual(['A1','A3','B3','A4','B4'].map(x=>value(x)),
    [family.toUpperCase()+' CALIBRATION','Instrument','Readings','Tide gauge',14]);
  assert.equal(value('B6',ledger),total);
  const sheet=s.ast().worksheets.get(id);
  assert.ok(sheet.protection?.sheet && sheet.protection.objects);
  assert.deepEqual(sheet.protectedRanges[0].ranges,['B4:C4','E6']);
  const before=s.state();
  for(const ref of ['A1','B4','C4','E6'])assert.throws(()=>s.apply(set(ref,8,id)),{code:'XLSX_PROTECTED'});
  assert.deepEqual(s.state(),before);
}
for(const family of ['strict','transitional']){
 const src=source(family);
 const main=xml(src).match(/xmlns:x="([^"]+)"/)[1];
 test(family+' active worksheet branch is paged, explicit and isolated across copies',()=>{
   const s=document(src);
   try{
     const preview=inspect(s);
     assert.deepEqual(preview.worksheetData,{sheets:1,cells:5,unsafe:0,protectedSheets:1});
     assert.deepEqual(preview.examples,['Calibration']);
     const page=offset=>read(s,{scope:'compatibility',offset,limit:1,scanLimit:5});
     assert.deepEqual(page(0).items,[]);
     const second=page(page(0).nextOffset);
     assert.equal(second.items.length,1);
     const row=second.items[0];
     assert.equal(row.kind,'worksheetBranch');
     assert.equal(row.cellCount,5);
     assert.deepEqual(row.requires,[main]);
     assert.equal(row.selected,0);
     assert.equal(row.partPath,path);
     assert.equal(row.canProject,true);
     assert.equal(row.issues[0].risk,'worksheet-data-loss');
     assert.deepEqual(page(second.nextOffset).items,[]);
     assert.deepEqual(read(s,{scope:'compatibility',sheetId:ledger}).items,[]);
     assert.deepEqual(s.compile().bytes,src);
     for(const edited of [false,true]){
       if(edited)s.apply(set('B4',9));
       const before=s.state(),p=inspect(s);
       const v=edited?27:23;
       check(s,family,v);
       for(const mode of ['incremental','full']){
         const normal=s.compile({mode,inspectCompatibility:true});
         assert.match(xml(normal.bytes),/mc:AlternateContent/);
         assert.equal(normal.report.compatibility.worksheetData.cells,5);
         assert.equal(normal.report.compatibility.projectedSheetData,undefined);
         assert.throws(()=>s.compile({mode,target:'compatible-copy',acceptFormulaTextChange:true,acceptCellImageConversion:true}),
           {code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
         const out=s.compile({...copy,mode});
         assert.equal(out.copy,true);
         assert.ok(out.report.changed.includes(path));
         if(mode==='incremental')assert.deepEqual(out.report.unplanned,[]);
         const base=unzipSync(normal.bytes),output=unzipSync(out.bytes);
         assert.deepEqual(Object.keys(output).sort(),Object.keys(base).sort());
         for(const part of Object.keys(base))if(part!==path)assert.deepEqual(output[part],base[part],part);
         assert.equal(out.report.compatibility.projectedSheetData[0].sheetId,id);
         assert.deepEqual(out.report.compatibility.projectedSheetData[0].requires,[main]);
         const text=xml(out.bytes);
         assert.doesNotMatch(text,/mc:(Choice|AlternateContent|Fallback)/);
         assert.match(text,/survey:station="North &amp; South"/);
         assert.match(text,/<survey:note>Catalog entry for a retired probe<\/survey:note>/);
         assert.match(text,/x:protectedRange /);
         const t=document(out.bytes);
         try{
           check(t,family,v);
           assert.equal(inspect(t).worksheetData,undefined);
           t.apply(set('B5',22));check(t,family,v+4);
         }finally{t.close();}
         assert.deepEqual(s.state(),before);
         assert.deepEqual(s.compile({mode}).bytes,normal.bytes);
       }
       const x=s.readWorkbookView({view,expected:p.expected,export:true,acceptSheetDataProjection:true});
       assert.equal(x.filename,'branch（兼容副本）.xlsx');
       assert.doesNotMatch(xml(Buffer.from(x.base64,'base64')),/mc:AlternateContent/);
       assert.deepEqual(s.state(),before);
     }
     assert.throws(()=>s.readWorkbookView({view,expected:preview.expected,export:true,acceptSheetDataProjection:true}));
     s.undo();check(s,family,23);
     s.redo();check(s,family,27);
   }finally{s.close();}
 });
 test(family+' preserves inherited namespace declarations and unrelated extension lists',()=>{
   const s=document(modify(src,raw=>raw.replace('mc:Choice Requires="x"','mc:Choice xmlns:g="'+main+'" Requires="g"')
     .replace(/<x:sheetData>[\s\S]+?<\/x:sheetData>/,v=>v.replaceAll('x:','g:'))
     .replace('</x:worksheet>','<x:extLst><x:ext uri="urn:keep"><survey:note>opaque</survey:note></x:ext></x:extLst></x:worksheet>')));
   try{
     for(const mode of ['incremental','full']){
       const out=s.compile({...copy,mode}).bytes;
       assert.ok(xml(out).includes('xmlns:g="'+main+'"'));
       assert.match(xml(out),/<survey:note>opaque<\/survey:note>/);
       const t=document(out);
       try{check(t,family,23);}finally{t.close();}
     }
   }finally{s.close();}
 });
 test(family+' populated alternative and branch-local data cannot silently vanish',()=>{
   for(const change of [raw=>raw.replace('<x:sheetData/>','<x:sheetData><x:row r="1"><x:c r="A1"><x:v>27</x:v></x:c></x:row></x:sheetData>'),
     raw=>raw.replace('<mc:Choice Requires="x">','<mc:Choice Requires="x" mc:Ignorable="survey">')]){
     const bytes=modify(src,change),s=document(bytes);
     try{
       const p=inspect(s);
       assert.equal(p.worksheetData.unsafe,1);
       assert.equal(p.blocked,1);
       for(const mode of ['incremental','full']){
         assert.throws(()=>s.compile({...copy,mode}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
         assert.match(xml(s.compile({mode}).bytes),/mc:Fallback/);
       }
       assert.throws(()=>s.readWorkbookView({view,expected:p.expected,export:true,acceptSheetDataProjection:true}),
         {code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
       assert.deepEqual(s.compile().bytes,bytes);
     }finally{s.close();}
   }
 });
}

for(const family of ['strict','transitional'])for(const fallback of [false,true]){
  test(family+' projects the '+(fallback?'fallback':'choice')+' from the edited revision, including formulas',()=>{
    const z=unzipSync(source(family));
    const ledgerPath='xl/worksheets/ledger.xml';
    const original=strFromU8(z[ledgerPath]).replace('<x:worksheet ',
      '<x:worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:other="urn:unknown-grid" ');
    const raw=original.replace(/<x:sheetData>[\s\S]*?<\/x:sheetData>/,data=>{
      const choice=fallback?'<mc:Choice Requires="other"><x:sheetData/></mc:Choice>':
        '<mc:Choice Requires="x">'+data+'</mc:Choice>';
      return '<mc:AlternateContent>'+choice+'<mc:Fallback>'+(fallback?data:'<x:sheetData/>')+'</mc:Fallback></mc:AlternateContent>';
    });
    z[ledgerPath]=strToU8(raw);
    const b=document(Buffer.from(zipSync(z)));
    try{
      assert.deepEqual(inspect(b).worksheetData,{sheets:2,cells:12,unsafe:0,protectedSheets:1});
      assert.equal(read(b,{scope:'compatibility',sheetId:ledger}).items[0].selected,fallback?'fallback':0);
      b.apply(set('B4',9));b.apply(set('B5',22));check(b,family,31);
      b.apply({kind:'sheet.setRangeStyle',sheetId:ledger,range:'B4',style:{font:{bold:true}}});
      b.apply({kind:'sheet.setRowProperties',sheetId:ledger,row:4,height:26});
      const verifyLayout=s=>{
        const ws=s.ast().worksheets.get(ledger);
        assert.equal(ws.cellPresentations.get('B4').resolvedStyle.font.bold,true);
        assert.equal(ws.rows.find(row=>row.index===4).height,26);
      };
      verifyLayout(b);
      for(const mode of ['incremental','full']){
        const before=b.compile({mode}).bytes;
        assert.match(xml(before,ledgerPath),/mc:AlternateContent/);
        const retained=document(before);
        try{
          check(retained,family,31);verifyLayout(retained);
          assert.equal(read(retained,{scope:'compatibility',sheetId:ledger}).items[0].selected,fallback?'fallback':0);
        }finally{retained.close();}
        const out=b.compile({...copy,mode});
        assert.equal(out.report.compatibility.projectedSheetData.length,2);
        if(mode==='incremental')assert.deepEqual(out.report.unplanned,[]);
        assert.doesNotMatch(xml(out.bytes,ledgerPath),/mc:AlternateContent/);
        const t=document(out.bytes);
        try{
          check(t,family,31);verifyLayout(t);
          t.apply(set('B4',13));check(t,family,35);
        }finally{t.close();}
        assert.deepEqual(b.compile({mode}).bytes,before);
      }
    }finally{b.close();}
  });
}

for (const family of ['strict','transitional']) {
  for (const scope of ['row','cell','value','inner','process']) {
    test(family+' keeps '+scope+' wrappers intact and rejects ambiguous grid rewrites',()=>{
      const z=unzipSync(source(family)),part='xl/worksheets/ledger.xml';
      const alternate=(content,other='')=>'<mc:AlternateContent><mc:Choice Requires="x">'+content+
          '</mc:Choice><mc:Fallback>'+other+'</mc:Fallback></mc:AlternateContent>';
      const base=strFromU8(z[part]).replace('<x:worksheet ',
          '<x:worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '+
          'xmlns:u="urn:wrapper" mc:Ignorable="u" '+(scope==='process'?'mc:ProcessContent="u:box" ':''));
      const raw=base.replace(/<x:sheetData>[\s\S]*?<\/x:sheetData>/,data=>{
        if(scope==='process')return '<u:box>'+data+'</u:box>';
        const match=scope==='cell'?/<x:c r="B4">.*?<\/x:c>/:
          scope==='value'?/<x:v>5<\/x:v>/:/<x:row r="4">.*?<\/x:row>/;
        const nested=data.replace(match,node=>alternate(node,node.replace('>5<','>91<')));
        assert.notEqual(nested,data);
        return scope==='inner'?nested:alternate(nested,'<x:sheetData/>');
      });
      z[part]=strToU8(raw);
      const s=document(Buffer.from(zipSync(z)));
      try{
        check(s,family,23);
        assert.equal(inspect(s).worksheetData.unsafe,1);
        const before=s.state();
        if(scope!=='process'){
          const edits=[
            {kind:'sheet.setRowProperties',sheetId:ledger,row:4,height:26},
            {kind:'sheet.insertRows',sheetId:ledger,beforeRow:4,count:1}
          ];
          if(scope==='value')edits.push(set('B4',9));
          for(const edit of edits){
            assert.throws(()=>s.apply(edit),{code:'XLSX_NESTED_GRID_BRANCH'},edit.kind);
            assert.deepEqual(s.state(),before);
          }
        }
        // Wrapped cells with ordinary values can still be edited in place.
        s.apply(scope==='value'?set('B5',22):set('B4',9));
        check(s,family,27);
        for(const mode of ['incremental','full']){
          assert.throws(()=>s.compile({...copy,mode}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
          const out=s.compile({mode}).bytes;
          assert.match(xml(out,part),scope==='process'?/<u:box>/:/<x:v>91<\/x:v>/);
          const saved=document(out);
          try{check(saved,family,27);}finally{saved.close();}
        }
      }finally{s.close();}
    });
  }
}

for(const family of ['strict','transitional']){
  test(family+' preserves dormant formula coordinates on a rejected batch',()=>{
    const part='xl/worksheets/ledger.xml',z=unzipSync(source(family));
    const raw=strFromU8(z[part]).replace('<x:worksheet ',
      '<x:worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ')
      .replace(/<x:sheetData>[\s\S]*?<\/x:sheetData>/,data=>'<mc:AlternateContent><mc:Choice Requires="x">'+data+
        '</mc:Choice><mc:Fallback>'+data.replace('>5<','>91<').replace('>23<','>109<')+'</mc:Fallback></mc:AlternateContent>');
    z[part]=strToU8(raw);
    const file=Buffer.from(zipSync(z)),s=document(file);
    try {
      const state=s.state();
      const insert={kind:'sheet.insertRows',sheetId:ledger,beforeRow:4,count:1};
      assert.throws(()=>s.apply({kind:'document.batch',commands:[set('B4',9),insert]}),
        {code:'XLSX_NESTED_GRID_BRANCH',commandIndex:1});
      assert.deepEqual(s.state(),state);
      check(s,family,23);
      assert.deepEqual(Buffer.from(s.compile().bytes),file);
      s.apply(set('B4',9));
      for(const mode of ['incremental','full']){
        const bytes=s.compile({mode}).bytes;
        assert.equal(xml(bytes,part).split('<mc:Fallback>')[1].split('</mc:Fallback>')[0],
          raw.split('<mc:Fallback>')[1].split('</mc:Fallback>')[0]);
        const saved=document(bytes);
        try{check(saved,family,27);}finally{saved.close();}
      }
    }finally{s.close();}
  });
}
