import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8,strToU8,zipSync,unzipSync } from 'fflate';

import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxReference } from '../xlsx-session.mjs';

const samples=xlsxReference('cell-images');
const id='workbook:sheet:1';
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
const gif='R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==';
const picture=(cell,opts={})=>({kind:'sheet.insertCellImage',sheetId:id,cell,mimeType:'image/png',dataBase64:png,alt:'A&B <原图>',...opts});
const replace=cell=>picture(cell,{mimeType:'image/gif',dataBase64:gif,alt:'B "new"'});
const read=(s,cell,sheetId=id)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const raw=(s,cell)=>s.ast().worksheets.get(id).cells.find(c=>c.reference===cell);
const image=(s,cell,sheetId=id)=>read(s,cell,sheetId).cellImage;
const grid=(s,ref)=>s.preview().workbook.sheets[0].rows.flatMap(r=>r.cells).find(c=>c.ref===ref);
const formula=(cell,text)=>({kind:'sheet.setCell',sheet:id,cell,value:null,formula:{kind:'normal',text}});
const set=(cell,value)=>({kind:'sheet.setCell',sheet:id,cell,value});
const clear=cell=>({kind:'sheet.setRichValue',sheetId:id,cell,richValue:null});
const transfer=(source,target,destinationSheetId=id)=>({kind:'sheet.copyRange',sourceSheetId:id,destinationSheetId,
  range:source+':'+source,destinationCell:target});
const bytes=s=>s.compile({mode:'incremental'}).bytes;
const seed=()=>{
  const b=blank('image.xlsx');
  b.apply(picture('A1',{storage:'displayImage'}));
  const source=bytes(b);
  b.close();
  return source;
};
function verifyBoth(b,verify) {
  verify(b);
  for (const mode of ['incremental','full']){
    const output=b.compile({mode});
    if(mode==='incremental')assert.deepEqual(output.report.unplanned,[]);
    const copy=open('reopen.xlsx',output.bytes);
    try {verify(copy);} finally {copy.close();}
  }
}
function snapshot(b,ref='A1',sheetId=id){
  const pic=image(b,ref,sheetId);
  assert.ok(pic);
  assert.equal(read(b,ref,sheetId).calculationIssue,undefined);
  if(sheetId===id)assert.equal(grid(b,ref).cellImage.partPath,pic.partPath);
  return {pic,base64:Buffer.from(b.entries().get(pic.partPath)).toString('base64')};
}
test('an explicit External insertion is bound by formula ID and follows the AST revision immediately',()=>{
  const b=open('image.xlsx',seed());
  const old=snapshot(b);
  assert.equal(old.pic.storage,'displayImage');
  assert.equal(old.pic.alt,'A&B <原图>');
  assert.equal(old.base64,png);
  b.apply(replace('A1'));
  const current=snapshot(b);
  assert.equal(current.base64,gif);
  assert.equal(current.pic.imageId,old.pic.imageId);
  assert.equal(current.pic.alt,'B "new"');
  assert.equal(b.entries().has(old.pic.partPath),false);
  b.undo();assert.deepEqual(snapshot(b),old);
  b.redo();verifyBoth(b,t=>assert.deepEqual(snapshot(t),current));
  b.apply(set('A1',42));
  assert.equal(grid(b,'A1').cellImage,undefined);
  assert.equal(image(b,'A1'),undefined);
  b.undo();assert.deepEqual(snapshot(b),current);
  const state=b.state();
  assert.throws(()=>b.apply(picture('A1',{dataBase64:gif})),/format/u);
  assert.deepEqual(b.state(),state);
  b.close();
});
test('replacing exclusive DISPIMG media preserves its formula, dependent cells and calculation chain',()=>{
  const start=open('image.xlsx',seed());
  start.apply(formula('B1','A1'));
  start.apply(formula('C1','LEN(A1)'));
  start.apply({kind:'workbook.recalculate'});
  start.apply({kind:'workbook.rebuildCalculationChain'});
  try {
    for(const pending of [false,true]){
      start.apply({kind:'workbook.setCalculation',fullCalculationOnLoad:pending,forceFullCalculation:pending,
        calculationCompleted:!pending,calculateOnSave:false});
      const source=bytes(start), b=open('media.xlsx',source);
      try {
        const before=unzipSync(source), old=snapshot(b), value=read(b,'A1').value;
        const {calculation,calculationChain}=b.ast().workbook;
        assert.equal(calculation.fullCalculationOnLoad,pending);
        const unchanged=['xl/workbook.xml','xl/_rels/workbook.xml.rels','xl/worksheets/sheet1.xml',calculationChain.partPath];
        const change=b.apply(replace('A1'));
        const verify=(t,media)=>{
          assert.deepEqual(t.ast().workbook.calculation,calculation);
          assert.deepEqual(t.ast().workbook.calculationChain,calculationChain);
          for (const ref of ['A1','B1']){
            const item=snapshot(t,ref);
            assert.equal(item.pic.imageId,old.pic.imageId);
            assert.equal(item.base64,media);
            assert.equal(read(t,ref).value,value);
          }
          assert.equal(read(t,'C1').value,value.length);
        };
        const out=unzipSync(bytes(b));
        for (const part of unchanged){
          assert.ok(!change.changedParts.includes(part),part);
          assert.deepEqual(out[part],before[part],part);
        }
        verify(b,gif);
        assert.ok(b.undo());verify(b,png);
        assert.ok(b.redo());verifyBoth(b,t=>verify(t,gif));
        b.apply(picture('D1',{storage:'displayImage'}));
        assert.equal(b.ast().workbook.calculation.fullCalculationOnLoad,true);
        assert.equal(b.ast().workbook.calculationChain,undefined);
      } finally {b.close()}
    }
  } finally {start.close()}
});
test('copy-on-write detaches one of two references across sheets and keeps the original media',()=>{
  const b=open('image.xlsx',seed());
  b.apply({kind:'workbook.addSheet',name:'Shared'});
  const other=b.ast().workbook.sheets[1].id;
  const original=snapshot(b);
  b.apply(transfer('A1','D7',other));
  assert.deepEqual(snapshot(b,'D7',other),original);
  b.apply({kind:'workbook.rebuildCalculationChain'});
  b.apply({kind:'workbook.setCalculation',fullCalculationOnLoad:false,forceFullCalculation:false,calculationCompleted:true});
  assert.ok(b.ast().workbook.calculationChain);
  b.apply(replace('A1'));
  verifyBoth(b,t=>{
    assert.equal(t.ast().workbook.calculation.fullCalculationOnLoad,true);
    assert.equal(t.ast().workbook.calculationChain,undefined);
    const current=snapshot(t);
    assert.equal(current.base64,gif);
    assert.notEqual(current.pic.imageId,original.pic.imageId);
    assert.deepEqual(snapshot(t,'D7',other),original);
  });
  b.close();
});
test('native image and structured rich values retain shared bindings when their original cell is cleared',()=>{
  let b=blank('native.xlsx');
  b.apply(picture('A1'));
  const original=snapshot(b);
  assert.equal(original.pic.storage,'richValue');
  b.apply(set('C1','Meter'));
  b.apply({kind:'sheet.setRichValue',sheetId:id,cell:'C1',richValue:{type:'Dimension',entries:[
    {key:'_DisplayString',valueType:'string',value:'Meter'},{key:'Height',valueType:'number',value:17.25}],
    fallback:{type:'string',value:'Meter'}}});
  // A producer must grant visibility explicitly. An unflagged value is private.
  b.apply(formula('D1','FIELDVALUE(C1,"Height")'));
  assert.equal(read(b,'D1').value,'#FIELD!');
  const archive=unzipSync(bytes(b)); b.close();
  archive['xl/richData/flags.xml']=strToU8('<rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"><types><type name="Dimension"><keyFlags><key name="Height"><flag name="ShowInDotNotation" value="1"/></key></keyFlags></type></types></rvTypesInfo>');
  archive['xl/richData/_rels/rich-value-structures.xml.rels']=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rFlags" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes" Target="flags.xml"/></Relationships>');
  const types='[Content_Types].xml';
  archive[types]=strToU8(strFromU8(archive[types]).replace('</Types>','<Override PartName="/xl/richData/flags.xml" ContentType="application/vnd.ms-excel.rdRichValuetypes+xml"/></Types>'));
  b=open('producer.xlsx',zipSync(archive));
  b.apply({kind:'workbook.recalculate'});
  assert.equal(read(b,'D1').value,17.25);
  for (const [from,to] of [['A1','A2'],['C1','C2']]) {
    b.apply(transfer(from,to));
    b.apply(clear(from));
  }
  b.apply(formula('D2','FIELDVALUE(C2,"Height")'));
  b.apply({kind:'workbook.recalculate'});
  verifyBoth(b,t=>{
    assert.equal(image(t,'A1'),undefined);
    assert.deepEqual(snapshot(t,'A2'),original);
    assert.equal(raw(t,'C1').metadata?.richValue,undefined);
    assert.equal(read(t,'C2').value,'Meter');
    assert.equal(read(t,'D2').value,17.25);
  });
  b.close();
});
test('resolved DISPIMG, dependent text and look-alike plain strings follow independent External observations',()=>{
  const b=open('image.xlsx',seed());
  const name=image(b,'A1').imageId, token='=DISPIMG("'+name+'",1)';
  b.apply(set('C1',token));
  const expressions=['TYPE(A1)','ISTEXT(A1)','ISERROR(A1)','LEN(A1)','A1','A1+1','IFERROR(A1,42)','COUNT(A1)',
    'COUNTA(A1)','ISNUMBER(A1)','A1&""','ISBLANK(A1)','FORMULATEXT(A1)'];
  const expected=[2,true,false,token.length,token,'#VALUE!',token,0,1,false,token,false,token];
  for(const [i,text] of expressions.entries())b.apply(formula('B'+(i+1),text));
  b.apply(formula('C2','_xlfn.DISPIMG("'+name+'",0)'));
  b.apply(formula('C3','_xlfn.DISPIMG("'+name+'",2)'));
  b.apply({kind:'workbook.recalculate'});
  verifyBoth(b,t=>{
    assert.equal(image(t,'C1'),undefined);
    assert.equal(image(t,'C2').mode,0);
    assert.equal(read(t,'C3').value,'#VALUE!');
    for(const [i,value] of expected.entries()){
      const ref='B'+(i+1);
      assert.equal(read(t,ref).value,value,ref);
      assert.equal(image(t,ref)?.imageId,value===token?name:undefined,ref);
    }
  });
  b.apply(set('A1',7));
  assert.equal(image(b,'B5'),undefined);
  assert.equal(grid(b,'B5').cellImage,undefined);
  b.close();
});

test('clear selected External objects only releases records with no other owner',()=>{
  const b=open('image.xlsx',seed());
  const original=snapshot(b);
  b.apply(transfer('A1','D1'));
  b.apply(clear('A1'));
  verifyBoth(b,t=>{
    assert.equal(image(t,'A1'),undefined);
    assert.deepEqual(snapshot(t,'D1'),original);
  });
  b.apply(clear('D1'));
  verifyBoth(b,t=>{
    assert.equal(image(t,'D1'),undefined);
    assert.equal(t.entries().has(original.pic.partPath),false);
    assert.equal(t.ast().workbook.displayImages.byName.size,0);
  });
  b.undo();assert.deepEqual(snapshot(b,'D1'),original);
  b.apply(picture('D1',{storage:'richValue'}));
  verifyBoth(b,t=>{
    assert.equal(snapshot(t,'D1').pic.storage,'richValue');
    assert.equal(t.ast().workbook.displayImages.byName.size,0);
  });
  b.close();
});

test('nonstandard part paths, namespace aliases, duplicate IDs, missing and external relationships',()=>{
  const original=unzipSync(seed());
  const root='xl/cellimages.xml', links='xl/_rels/cellimages.xml.rels';
  function renamed() {
    const pkg={...original};
    for (const part of ['[Content_Types].xml','xl/_rels/workbook.xml.rels'])
      pkg[part]=strToU8(strFromU8(pkg[part]).replaceAll('cellimages.xml','inventory.xml'));
    pkg['xl/inventory.xml']=strToU8(strFromU8(pkg[root]).replaceAll('etc:','inv:').replaceAll('xmlns:etc=','xmlns:inv='));
    pkg['xl/_rels/inventory.xml.rels']=pkg[links];
    delete pkg[root];delete pkg[links];
    return pkg;
  }
  const b=open('elsewhere.xlsx',zipSync(renamed()));
  assert.equal(image(b,'A1').catalogPart,'xl/inventory.xml');
  b.apply(replace('A1'));
  verifyBoth(b,t=>assert.equal(snapshot(t).base64,gif));
  b.close();
  for (const [part,modify,issue] of [
    [root,s=>s.replace(/(<etc:cellImage[\s>][\s\S]*?<\/etc:cellImage>)/u,'$1$1'),'ambiguous-id'],
    [root,s=>s.replace(/name="ID_\w+"/u,'name="missing"'),'missing-id'],
    [root,s=>s.replace(/r:embed="[^"]+"/u,'r:embed="other"'),'media'],
    [links,s=>s.replace(/Target="[^"]+"(?: TargetMode="Internal")?/u,'Target="https://example.invalid/image.png" TargetMode="External"'),'media'],
  ]){
    const pkg={...original,[part]:strToU8(modify(strFromU8(original[part])))};
    assert.notDeepEqual(pkg[part],original[part]);
    const bytes=zipSync(pkg);
    const doc=open('unresolved.xlsx',bytes);
    try {
      assert.equal(image(doc,'A1'),undefined);
      assert.equal(read(doc,'A1').cellImageIssue,issue);
      if (issue==='missing-id') {
        assert.equal(read(doc,'A1').formattedValue,'#REF!');
        assert.equal(grid(doc,'A1').value,'#REF!');
      }
      assert.equal(grid(doc,'A1').cellImage,undefined);
      const state=doc.state();
      assert.throws(()=>doc.apply(replace('A1')),/unresolved/u);
      assert.deepEqual(doc.state(),state);
      assert.deepEqual(Buffer.from(doc.serialize()),Buffer.from(bytes));
    } finally {doc.close();}
  }
});

test('Changing image storage is explicit and exporting a separate copy does not mutate the book, history or receipt',()=>{
  const b=blank('native.xlsx');
  b.apply(picture('D2'));
  const before=snapshot(b,'D2');
  const state=b.state();
  const standard=b.compile({inspectCompatibility:true});
  const receipt=b.outputReceipt();
  assert.equal(standard.report.compatibility.cellImages,1);
  assert.throws(()=>b.compile({target:'compatible-copy'}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
  for(const mode of ['incremental','full']){
    const copy=b.compile({mode,target:'compatible-copy',acceptCellImageConversion:true});
    assert.equal(copy.copy,true);
    assert.deepEqual(copy.report.compatibility.convertedCellImages,[{sheetId:id,cell:'D2'}]);
    const t=open('external.xlsx',copy.bytes);
    const converted=snapshot(t,'D2');
    assert.equal(converted.pic.storage,'displayImage');
    assert.equal(converted.pic.alt,before.pic.alt);
    assert.equal(converted.base64,before.base64);
    assert.equal(raw(t,'D2').valueMetadataIndex,undefined);
    t.close();
  }
  assert.deepEqual(b.state(),state);
  assert.deepEqual(b.outputReceipt(),receipt);
  assert.deepEqual(snapshot(b,'D2'),before);
  assert.deepEqual(bytes(b),standard.bytes);
  b.apply(formula('D3','ISERROR(D2)'));
  assert.equal(read(b,'D3').value,true);
  assert.throws(()=>b.compile({target:'compatible-copy',acceptCellImageConversion:true}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
  assert.deepEqual(snapshot(b,'D2'),before);
  assert.equal(read(b,'D3').value,true);
  b.close();
});

test('W050 W065 L166: real shared media, empty catalog and the separate floating picture',()=>{
  const load=name=>readFileSync(join(samples,name+'.xlsx'));
  for(const name of ['w050','w065','l166']){
    const input=load(name);
    const b=open(name+'.xlsx',input);
    try{
      const sheet=b.ast().worksheets.get(id);
      const drawings=sheet.drawings.filter(x=>x.resourcePartPath);
      const paths=new Set(drawings.map(x=>x.resourcePartPath));
      const originals=new Map([...paths].map(path=>[path,Buffer.from(b.entries().get(path))]));
      const check=t=>{
        for(const [path,data] of originals)assert.deepEqual(Buffer.from(t.entries().get(path)),data);
        assert.deepEqual(t.ast().worksheets.get(id).drawings.filter(x=>x.resourcePartPath).map(x=>x.anchor),drawings.map(x=>x.anchor));
      };
      if (name==='l166'){
        const source=snapshot(b,'B2');
        const copy=b.compile({target:'compatible-copy',acceptCellImageConversion:true});
        const t=open('external.xlsx',copy.bytes);
        check(t);
        assert.equal(snapshot(t,'B2').base64,source.base64);
        assert.equal(image(t,'B2').storage,'displayImage');
        t.close();assert.deepEqual(Buffer.from(b.serialize()),input);
      }else{
        assert.equal(sheet.cells.filter(c=>c.displayImage?.picture).length,name==='w050'?2:0);
        const sibling=name==='w050'?snapshot(b,'F21'):undefined;
        b.apply(set('D21','Image A'));
        b.apply(replace('E21'));
        b.apply({kind:'sheet.setRowProperties',sheetId:id,row:21,height:120});
        verifyBoth(b,t=>{
          check(t);assert.equal(snapshot(t,'E21').base64,gif);
          if(sibling)assert.deepEqual(snapshot(t,'F21'),sibling);
        });
      }
    } finally {b.close();}
  }
});

test('the local copy dialog requires a fresh preview and keeps the session revision unchanged',()=>{
  const b=blank('example.xlsx'),view='sheet-compatible-copy';
  const inspect=()=>b.readWorkbookView({view,inspect:true});
  const save=(expected,acceptCellImageConversion=true)=>b.readWorkbookView({view,export:true,expected,acceptCellImageConversion});
  b.apply(picture('A1'));
  const original=snapshot(b);
  const first=inspect();
  assert.equal(first.images,1);
  assert.equal(first.formulas,0);
  assert.match(first.examples[0],/!A1$/u);
  assert.throws(()=>save(undefined));
  assert.throws(()=>save(first.expected,false),{code:'XLSX_UNSAFE_COMPATIBLE_COPY'});
  b.apply(set('B1','keep'));
  assert.throws(()=>save(first.expected),{code:'XLSX_STALE_REVISION'});
  const state=b.state();
  const result=save(inspect().expected);
  assert.equal(result.filename,'example（兼容副本）.xlsx');
  const copy=open(result.filename,Buffer.from(result.base64,'base64'));
  assert.equal(snapshot(copy).pic.storage,'displayImage');
  assert.equal(snapshot(copy).base64,original.base64);
  assert.equal(read(copy,'B1').value,'keep');
  copy.close();
  assert.deepEqual(b.state(),state);
  assert.deepEqual(snapshot(b),original);
  b.close();
});
