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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { zipSync, unzipSync, strToU8, strFromU8 } from 'fflate';
import { xlsxPart, createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'paper');

const fixtures = checkFiles.fixtures;
const { createSheetPrintLayout } = await xlsxPart('ast/printLayout.js');
const sheetId='workbook:sheet:1';
const part='xl/worksheets/sheet1.xml';
const model = book => book.ast().worksheets.get(sheetId);
const edit = (book, data, id = sheetId) => book.apply({ kind:'sheet.setPrintSettings', sheetId:id, ...data });
const layout = pageSetup => createSheetPrintLayout({
  name:'Print', maxRow:1, maxColumn:1, fitToPage:false, printSettings:{pageSetup},
}).page(1);
const custom = {paperWidth:{value:178,unit:'mm'},paperHeight:{value:26.9,unit:'cm'}};
const size = ({width,height}, w, h, message) => {
  assert.ok(Math.abs(width*25.4/96-w) < 1e-6 && Math.abs(height*25.4/96-h) < 1e-6,
    message+' expected '+w+'×'+h+' mm, got '+width*25.4/96+'×'+height*25.4/96);
};
function mutate(bytes,path,update) {
  const archive=unzipSync(bytes);
  const xml=strFromU8(archive[path]);
  const next=update(xml);
  assert.notEqual(next,xml);
  archive[path]=strToU8(next);
  return zipSync(archive);
}
// Independent millimetre pairs extracted from ECMA-376 Part 1 §18.3.1.63.
const standard = {
  1:[215.9,279.4], 2:[215.9,279.4], 3:[279.4,431.8], 4:[431.8,279.4], 5:[215.9,355.6], 6:[139.7,215.9],
  7:[184.15,266.7], 8:[297,420], 9:[210,297], 10:[210,297], 11:[148,210], 12:[250,353],
  13:[176,250], 14:[215.9,330.2], 15:[215,275], 16:[254,355.6], 17:[279.4,431.8], 18:[215.9,279.4],
  19:[98.425,225.425], 20:[104.775,241.3], 21:[114.3,263.525], 22:[120.65,279.4], 23:[127,292.1], 24:[431.8,558.8],
  25:[558.8,863.6], 26:[863.6,1117.6], 27:[110,220], 28:[162,229], 29:[324,458], 30:[229,324],
  31:[114,162], 32:[114,229], 33:[250,353], 34:[176,250], 35:[176,125], 36:[110,230],
  37:[98.425,190.5], 38:[92.075,165.1], 39:[377.825,279.4], 40:[215.9,304.8], 41:[215.9,330.2], 42:[250,353],
  43:[200,148], 44:[228.6,279.4], 45:[254,279.4], 46:[381,279.4], 47:[220,220], 50:[235.585,304.8],
  51:[235.585,381], 52:[296.926,457.2], 53:[236,322], 54:[210.185,279.4], 55:[210,297], 56:[235.585,304.8],
  57:[227,356], 58:[305,487], 59:[215.9,322.326], 60:[210,330], 61:[148,210], 62:[182,257],
  63:[322,445], 64:[174,235], 65:[201,276], 66:[420,594], 67:[297,420], 68:[322,445],
  69:[200,148], 70:[105,148], 76:[420,297], 77:[297,210], 78:[210,148], 79:[364,257],
  80:[257,182], 81:[148,100], 82:[148,200], 83:[148,105], 88:[128,182], 89:[182,128],
  90:[304.8,279.4], 93:[146,215], 94:[97,151], 95:[97,151], 96:[102,165], 97:[102,176],
  98:[125,176], 99:[110,208], 100:[110,220], 101:[120,230], 102:[160,230], 103:[120,309],
  104:[229,324], 105:[324,458], 109:[165,102], 110:[176,102], 111:[176,125], 112:[208,110],
  113:[220,110], 114:[230,120], 115:[230,160], 116:[309,120], 117:[324,229], 118:[458,324],
};
// The remaining IDs use PWG Japanese media sizes and named rotations.
const conventions = {
  71:[240,332],72:[216,277],73:[120,235],74:[90,205],75:[279.4,215.9],
  84:[332,240],85:[277,216],86:[235,120],87:[205,90],91:[105,235],92:[235,105],
  106:[215,146],107:[151,97],108:[151,97],
};

test('S-34 C-112 all 116 paper codes survive AST edits and full recompilation in the specified units',()=>{
  assert.equal(Object.keys(standard).length,102);
  const sizes={...standard,...conventions};
  assert.equal(Object.keys(sizes).length,116);
  for(let paperSize=0;paperSize<=119;paperSize++) {
    const doc=blank('paper.xlsx',{preview:false});
    try {
      const expected=sizes[paperSize];
      if(!expected) {
        assert.ok([0,48,49,119].includes(paperSize));
        const before=doc.serialize();
        const revision=doc.state().revision;
        assert.throws(()=>edit(doc,{pageSetup:{paperSize}}),/paperSize/u);
        assert.throws(()=>doc.apply({kind:'sheet.setCustomViews',sheetId,
          views:[{guid:'{8C5910F1-D411-4857-BD27-62ABD30859EE}',pageSetup:{paperSize}}]}),/paperSize/u);
        assert.equal(doc.state().revision,revision);
        assert.deepEqual(doc.serialize(),before);
        continue;
      }
      const [w,h]=expected;
      edit(doc,{pageSetup:{paperSize}});
      assert.equal(model(doc).pageSetup.paperSize,paperSize);
      const bytes=doc.compile({mode:'full'}).bytes;
      assert.ok(strFromU8(unzipSync(bytes)[part]).includes('paperSize="'+paperSize+'"'));
      const reopened=open('paper.xlsx',bytes,{preview:false});
      try {
        const setup=model(reopened).pageSetup;
        assert.equal(setup.paperSize,paperSize);
        assert.equal(setup.paperSizeDiagnostic,undefined);
        size(layout(setup),w,h,paperSize);
        size(layout({...setup,orientation:'landscape'}),Math.max(w,h),Math.min(w,h),paperSize);
        size(layout({...setup,orientation:'portrait'}),Math.min(w,h),Math.max(w,h),paperSize);
        size(layout({...setup,...custom}),178,269,paperSize);
        size(layout({...setup,paperWidth:custom.paperWidth}),w,h,paperSize);
        size(layout({...setup,paperHeight:custom.paperHeight}),w,h,paperSize);
      } finally {reopened.close()}
    } finally {doc.close()}
  }
  size(layout({}),215.9,279.4,'unspecified');
  for(const [value,unit] of [[25.4,'mm'],[2.54,'cm'],[1,'in'],[72,'pt'],[6,'pc'],[6,'pi']]){
    size(layout({paperWidth:{value,unit},paperHeight:{value,unit}}),25.4,25.4,unit);
  }
});

test('C-112 legacy stock is diagnosed, kept on unrelated edits, and replaced only on an explicit paper edit',()=>{
  const original=blank('old.xlsx');
  edit(original,{pageSetup:{paperSize:9}});
  const base=original.compile({mode:'full'}).bytes;
  original.close();
  for(const id of [0,48,49,119,4294967295]){
    const bytes=mutate(base,part,xml=>xml.replace('paperSize="9"','paperSize="'+id+'"'));
    const book=open('old.xlsx',bytes);
    try {
      const setup=model(book).pageSetup;
      const diagnostic={code:'XLSX_UNKNOWN_PAPER_SIZE',paperSize:id,layout:'Letter'};
      assert.equal(setup.paperSize,id);
      assert.deepEqual(setup.paperSizeDiagnostic,diagnostic);
      assert.deepEqual(book.readWorkbookView({view:'print',sheet:sheetId,page:1}).paperSizeDiagnostic,diagnostic);
      assert.deepEqual(book.serialize(),Buffer.from(bytes));
      edit(book,{pageSetup:{orientation:'portrait'}});
      const saved=book.compile({mode:'full'}).bytes;
      assert.ok(strFromU8(unzipSync(saved)[part]).includes('paperSize="'+id+'"'));
      const reopened=open('old.xlsx',saved);
      try {
        assert.deepEqual(model(reopened).pageSetup.paperSizeDiagnostic,diagnostic);
        edit(reopened,{pageSetup:custom});
        assert.equal(model(reopened).pageSetup.paperSizeDiagnostic.layout,'custom');
        size(reopened.readWorkbookView({view:'print',sheet:sheetId,page:1}),178,269,id);
        edit(reopened,{pageSetup:{paperSize:9,paperWidth:null,paperHeight:null}});
        assert.equal(model(reopened).pageSetup.paperSizeDiagnostic,undefined);
        size(reopened.readWorkbookView({view:'print',sheet:sheetId,page:1}),210,297,id);
      } finally {reopened.close()}
    } finally {book.close()}
  }
});

const source = name => readFileSync(join(fixtures,name));
const strict='xlsx-36-strict-gate-ledger.xlsx';
const register='xlsx-49-north-basin-print-register.xlsx';
const chartBook='xlsx-44-retention-workbook-structure.xlsx';
const bands=['oddHeader','oddFooter','evenHeader','evenFooter','firstHeader','firstFooter'];
const margins={left:0.5,right:0.6,top:0.7,bottom:0.8,header:0.25,footer:0.35};
const page = (doc,n=1,id=sheetId) => doc.readWorkbookView({view:'print',sheet:id,page:n});
const sheets = doc => doc.readWorkbookView({view:'workbench'}).workbook.sheets;
async function schema(book,part) {
  const result=await book.validateSchema({part});
  assert.equal(result.checkedParts,1);
  assert.equal(result.invalidParts,0,JSON.stringify(result.issues));
}

test('CT_HFText preserves all six xml:space values, whitespace, line breaks, page fields and XML escapes',()=>{
  for(const file of [strict,register]){
    const doc=open(file,source(file));
    const headerFooter=Object.fromEntries(bands.map(key=>[key,'  '+key+'\n中文<&&> && &P+2 / &N  ']));
    edit(doc,{headerFooter:{...headerFooter,differentFirst:true,differentOddEven:true}});
    const bytes=mutate(doc.compile({mode:'full'}).bytes,part,xml=>
      xml.replace(/<x:((?:first|even|odd)(?:Footer|Header))>/gu,'<x:$1 xml:space="preserve">'));
    doc.close();
    for(const target of bands) {
      const before=open(file,bytes);
      assert.deepEqual(before.ast().parseDiagnostics,[]);
      const hf=model(before).headerFooter;
      for (const field of bands) {
        assert.equal(hf[field].raw,headerFooter[field]);
        assert.equal(hf[field].xmlSpace,'preserve');
      }
      assert.ok(page(before).header.includes((page(before).number+2)+' / '+page(before).count));
      edit(before,{headerFooter:{[target]:'&R  Revised && <ok>\n&P-1  '}});
      const changed=before.compile({mode:'full'}).bytes;
      before.close();
      const xml=strFromU8(unzipSync(changed)[part]);
      assert.equal(xml.match(/<x:(?:first|even|odd)(?:Footer|Header) xml:space="preserve">/gu).length,6);
      const after=open(file,changed);
      for (const field of bands) {
        const item=model(after).headerFooter[field];
        assert.equal(item.raw,field===target?'&R  Revised && <ok>\n&P-1  ':headerFooter[field]);
        assert.equal(item.xmlSpace,'preserve');
      }
      after.close();
    }
    const malformed=mutate(bytes,part,xml=>xml.replace('xml:space="preserve"','xml:space="wrong"'));
    const invalid=open(file,malformed);
    assert.ok(invalid.ast().parseDiagnostics.some(item=>item.message.includes('xml:space')));
    invalid.close();
  }
});

test('S-34 C-112 two print ranges, repeated titles, breaks, fit, printer relationship and binary survive edits',async()=>{
  const bytes=source(register);
  const doc=open(register,bytes);
  const printer='xl/printerSettings/printerSettings1.bin';
  const printerBytes=unzipSync(bytes)[printer];
  const setup=model(doc).pageSetup;
  assert.equal(setup.printerSettingsPartPath,printer);
  assert.equal(setup.printerSettingsRelationshipId,'rPrinter');
  assert.equal(printerBytes.length,220);
  assert.deepEqual(model(doc).pageMargins,{top:.65,bottom:.75,left:.6,right:.6,header:.25,footer:.3});
  const pages=[1,2,3,4,5].map(n=>page(doc,n));
  assert.deepEqual(pages.map(p=>p.number),[7,8,9,10,11]);
  assert.equal(pages[0].count,5);
  assert.equal(pages[0].scale,.83);
  assert.deepEqual(pages[1].columns.map(col=>col.index),[1,5,6,7,8]);
  assert.deepEqual(pages[2].rows.map(r=>r.index),[1,10,11,12,13,14,15,16]);
  assert.deepEqual(pages[4].rows.map(r=>r.index),[1,19,20,21,22,23,24,25,26]);
  assert.throws(()=>edit(doc,{pageSetup:{printerSettingsRelationshipId:'rNonexistent'}}),/relationship is missing/u);
  assert.equal(doc.state().revision,0);
  doc.apply({kind:'sheet.setProperties',sheetId,fitToPage:true});
  edit(doc,{pageSetup:{fitToWidth:1,fitToHeight:1,orientation:'portrait',paperSize:8},pageMargins:margins});
  const fitted=page(doc);
  assert.equal(fitted.count,2);
  size(fitted,297,420,'A3');
  const saved=doc.compile({mode:'full'}).bytes;
  doc.close();
  assert.deepEqual(unzipSync(saved)[printer],printerBytes);
  const reopened=open(register,saved);
  assert.equal(model(reopened).pageSetup.printerSettingsRelationshipId,'rPrinter');
  assert.deepEqual(page(reopened),fitted);
  await schema(reopened,part);
  reopened.close();
});

test('C-112 chart-sheet print settings stay separate from the chart part and grid-only settings',async()=>{
  const chart='xl/drawings/charts/chart1.xml';
  const chartSheet='xl/chartsheets/sheet1.xml';
  const bytes=mutate(source(chartBook),chart,xml=>xml.replace('</c:chartSpace>',
    '<c:printSettings><c:pageSetup paperSize="10" orientation="landscape"/></c:printSettings></c:chartSpace>'));
  const doc=open(chartBook,bytes);
  const sheet=sheets(doc)[1];
  assert.equal(sheet.kind,'chartSheet');
  const chartSetup=sheet.drawings[0].chart.printSettings.pageSetup;
  size(layout(chartSetup),297,210,'chart part');
  for(const data of [{pageSetup:{paperSize:48}},{pageSetup:{scale:85}},{rowBreaks:[]},{printOptions:{headings:true}}]){
    assert.throws(()=>edit(doc,data,sheet.id),/paperSize|chart sheet/u);
    assert.equal(doc.state().revision,0);
  }
  const pageSetup={paperSize:13,firstPageNumber:5,useFirstPageNumber:true,orientation:'portrait',
    usePrinterDefaults:false,blackAndWhite:true,draft:true,horizontalDpi:300,verticalDpi:300,copies:2};
  edit(doc,{pageSetup,pageMargins:margins,headerFooter:{oddHeader:'&CChart &P'}},sheet.id);
  assert.deepEqual(sheets(doc)[1].printSettings.pageSetup,pageSetup);
  assert.equal(page(doc,1,sheet.id).header,'Chart 5');
  size(page(doc,1,sheet.id),176,250,'chart sheet');
  const saved=doc.compile({mode:'full'}).bytes;
  assert.deepEqual(unzipSync(saved)[chart],unzipSync(bytes)[chart]);
  doc.close();
  const reopened=open(chartBook,saved);
  const projected=sheets(reopened)[1];
  assert.deepEqual(projected.drawings[0].chart.printSettings.pageSetup,chartSetup);
  assert.deepEqual(projected.printSettings.pageSetup,pageSetup);
  assert.deepEqual(projected.printSettings.margins,margins);
  await schema(reopened,chartSheet);
  reopened.close();
});

const defaultSetup={paperSize:1,scale:100,firstPageNumber:1,fitToWidth:1,fitToHeight:1,
  pageOrder:'downThenOver',orientation:'default',usePrinterDefaults:true,blackAndWhite:false,draft:false,
  cellComments:'none',useFirstPageNumber:false,errors:'displayed',horizontalDpi:600,verticalDpi:600,copies:1};
const defaultOptions={horizontalCentered:false,verticalCentered:false,headings:false,gridLines:false,gridLinesSet:true};
const defaultHeaders={differentOddEven:false,differentFirst:false,scaleWithDocument:true,alignWithMargins:true};
const toggled=record=>Object.fromEntries(Object.entries(record).map(([k,v])=>[k,!v]));
const enums={orientation:['default','portrait','landscape'],pageOrder:['downThenOver','overThenDown'],
  cellComments:['none','asDisplayed','atEnd'],errors:['displayed','blank','dash','NA']};

for(const file of [strict,register])test('S-34 defaults, modes, order, counts and invalid input in '+file,async()=>{
  const doc=open(file,source(file));
  edit(doc,{pageSetup:null,pageMargins:null,printOptions:null,headerFooter:null,rowBreaks:null,columnBreaks:null});
  edit(doc,{pageSetup:{},pageMargins:margins,printOptions:{},headerFooter:{},rowBreaks:[],columnBreaks:[]});
  const defaults=model(doc);
  const {printerSettingsRelationshipId,printerSettingsPartPath,...setup}=defaults.pageSetup;
  assert.deepEqual(setup,defaultSetup);
  assert.deepEqual(defaults.headerFooter,defaultHeaders);
  assert.deepEqual(defaults.printOptions,defaultOptions);
  assert.deepEqual(defaults.rowBreaks,{count:0,manualBreakCount:0,breaks:[]});
  assert.deepEqual(defaults.columnBreaks,defaults.rowBreaks);
  const rev=doc.state().revision;
  const invalidEdits=[
    {pageSetup:{scale:9}},{pageSetup:{scale:401}},{pageSetup:{firstPageNumber:-1}},
    {pageSetup:{copies:4294967296}},{pageSetup:{paperWidth:{value:9,unit:'px'}}},
    {headerFooter:{differentFirst:1}},{headerFooter:{firstHeader:'&L&P+'}},
    {rowBreaks:[{id:1048576}]},{columnBreaks:[{id:16384}]},{rowBreaks:[{id:3,min:8,max:7}]},
    ...Object.keys(enums).map(key=>({pageSetup:{[key]:'invalid'}})),
    ...Object.keys(margins).map(key=>({pageMargins:{...margins,[key]:undefined}})),
    ...Object.keys(defaultOptions).map(key=>({printOptions:{[key]:0}})),
  ];
  for(const data of invalidEdits) {
    assert.throws(()=>edit(doc,data),/XLSX/u,JSON.stringify(data));
    assert.equal(doc.state().revision,rev);
  }
  const headerFooter={...toggled(defaultHeaders),...Object.fromEntries(bands.map(k=>[k,'&R'+k+' &P']))};
  for(let i=0;i<4;i++){
    const pageSetup={...Object.fromEntries(Object.entries(enums).map(([k,values])=>[k,values[i%values.length]])),
      ...custom,paperSize:14,firstPageNumber:11,scale:i%2?400:10,fitToWidth:0,fitToHeight:2,usePrinterDefaults:false,
      blackAndWhite:true,draft:true,useFirstPageNumber:true,horizontalDpi:300,verticalDpi:150,copies:3};
    edit(doc,{pageSetup,pageMargins:margins,printOptions:toggled(defaultOptions),headerFooter,
      rowBreaks:[{id:3,min:0,max:16383,manual:true},{id:7,pivotCreated:true}],
      columnBreaks:[{id:2,min:0,max:1048575,manual:true}]});
    const saved=doc.compile({mode:'full'}).bytes;
    const check=open(file,saved);
    try {
      const sheet=model(check);
      const {printerSettingsRelationshipId,printerSettingsPartPath,...fromFile}=sheet.pageSetup;
      assert.deepEqual(fromFile,pageSetup);
      assert.deepEqual(sheet.printOptions,toggled(defaultOptions));
      assert.deepEqual(sheet.pageMargins,margins);
      assert.deepEqual(sheet.headerFooter,model(doc).headerFooter);
      assert.deepEqual(sheet.rowBreaks.breaks.map(b=>[b.position,b.min,b.max,b.manual,b.pivotCreated]),
        [[3,0,16383,true,false],[7,0,0,false,true]]);
      assert.deepEqual(sheet.columnBreaks.breaks.map(b=>[b.position,b.min,b.max,b.manual,b.pivotCreated]),
        [[2,0,1048575,true,false]]);
      await schema(check,part);
    } finally {check.close()}
  }
  const valid=doc.compile({mode:'full'}).bytes;
  doc.close();
  const invalidXml=[
    xml=>xml.replace(/(<x:rowBreaks[^>]*count=")2"/u,'$13"'),
    xml=>xml.replace(/(<x:colBreaks[^>]*manualBreakCount=")1"/u,'$10"'),
    xml=>xml.replace('<x:firstHeader>','<x:firstHeader/><x:firstHeader>'),
    xml=>xml.replace('<x:firstFooter>','<x:oddFooter/><x:firstFooter>'),
    xml=>xml.replace(/(<x:printOptions[^>]*headings=")1"/u,'$1bad"'),
    xml=>xml.replace(/(<x:pageMargins[^>]*left=")[^"]*"/u,'$1"'),
    ...Object.keys(margins).map(key=>xml=>xml.replace(new RegExp('(<x:pageMargins[^>]*?) '+key+'="[^"]*"','u'),'$1')),
    ...Object.keys(enums).map(key=>xml=>xml.replace(new RegExp('(<x:pageSetup[^>]*? '+key+'=")[^"]*"','u'),'$1bad"')),
    ...['pageSetup','printOptions','pageMargins'].map(key=>xml=>xml.replace(new RegExp('<x:'+key+'[^>]+/>','u'),'$&$&')),
  ];
  for(const change of invalidXml){
    const bytes=mutate(valid,part,change);
    const invalid=open(file,bytes);
    assert.ok(invalid.ast().parseDiagnostics.some(d=>d.partPath===part),String(change));
    assert.deepEqual(invalid.serialize(),Buffer.from(bytes));
    invalid.close();
  }
});

test('C-112 fit ignores stored scale, budgets repeated titles and leaves automatic break visibility independent',()=>{
  const settings={pageSetup:{fitToHeight:2,fitToWidth:1,scale:10},rowBreaks:{breaks:[{position:12,manual:true}]}};
  const source={name:'Sheet1',maxRow:94,maxColumn:2,fitToPage:true,layout:{defaultRowHeight:15},
    titles:'Sheet1!$1:$4',printSettings:settings};
  const fit=createSheetPrintLayout(source);
  assert.equal(fit.count,2);
  assert.ok(fit.page(1).scale>.92 && fit.page(1).scale<.94);
  assert.deepEqual(fit.page(2).rows.slice(0,4).map(r=>r.index),[1,2,3,4]);
  assert.equal(fit.page(2).gridEnd.row,94);
  const window={top:1,bottom:94,left:1,right:2};
  const normal={...source,fitToPage:false,printSettings:{...settings,pageSetup:{scale:100}}};
  const shown=createSheetPrintLayout(normal);
  const hidden=createSheetPrintLayout({...normal,autoPageBreaks:false});
  assert.equal(shown.count,hidden.count);
  assert.ok(shown.boundaries(window).some(b=>!b.manual));
  assert.deepEqual(hidden.boundaries(window).map(b=>b.position),[12]);
});

for(const file of [strict,register])test('CT_PageSetUpPr default, explicit flags, reset, invalid XML and undo in '+file,async()=>{
  const doc=open(file,source(file));
  const set=values=>doc.apply({kind:'sheet.setProperties',sheetId,...values});
  assert.throws(()=>set({autoPageBreaks:1}),/autoPageBreaks/u);
  assert.equal(doc.state().revision,0);
  const prior=doc.serialize();
  set({autoPageBreaks:false,fitToPage:true});
  assert.equal(model(doc).properties.autoPageBreaks,false);
  assert.equal(sheets(doc)[0].autoPageBreaks,false);
  const saved=doc.compile({mode:'full'}).bytes;
  const reopened=open(file,saved);
  assert.equal(sheets(reopened)[0].autoPageBreaks,false);
  assert.equal(sheets(reopened)[0].fitToPage,true);
  await schema(reopened,part);
  reopened.close();
  doc.undo();
  assert.deepEqual(doc.serialize(),prior);
  doc.redo();
  set({autoPageBreaks:null,fitToPage:null});
  const reset=open(file,doc.compile({mode:'full'}).bytes);
  assert.equal(sheets(reset)[0].autoPageBreaks,true);
  assert.equal(sheets(reset)[0].fitToPage,false);
  await schema(reset,part);
  reset.close();
  doc.close();
  for(const patch of [
    xml=>xml.replace('autoPageBreaks="0"','autoPageBreaks="bad"'),
    xml=>xml.replace('fitToPage="1"','fitToPage="bad"'),
    xml=>xml.replace(/<x:pageSetUpPr[^>]*\/>/u,'$&$&'),
    xml=>xml.replace(/<x:pageSetUpPr[^>]*\/>/u,'$&<x:outlinePr/>'),
  ]) {
    const bad=open(file,mutate(saved,part,patch));
    assert.ok(bad.ast().parseDiagnostics.some(d=>d.partPath===part),String(patch));
    bad.close();
  }
});
