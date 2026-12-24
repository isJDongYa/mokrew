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
import { xlsxFixtureBaseline, xlsxSchemaCheck, createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const { fixtures } = xlsxSchemaCheck('conformance');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const path = 'xl/worksheets/sheet1.xml';
const sheetId = 'workbook:sheet:1';
const tr = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sr = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const op = 'http://schemas.openxmlformats.org/package/2006/relationships';
const convert = (doc,conformance)=>doc.apply({kind:'document.setConformance',conformance});
const read = name=>unzipSync(readFileSync(join(fixtures,name)));
const open = data=>createXlsxDocumentSession('copy.xlsx',data instanceof Uint8Array ? data : zipSync(data),{preview:false});
const edit = (parts,p,from,to)=>{
  const xml = strFromU8(parts[p]);
  assert.notEqual(xml.replace(from,to),xml,p);
  parts[p] = strToU8(xml.replace(from,to));
};
function empty() {
  const d=blank('test.xlsx');
  const parts=unzipSync(d.serialize());
  d.close();
  return parts;
}

async function verify(doc,mode,family,inspect) {
  const bytes=doc.compile({mode}).bytes;
  const after=open(bytes);
  try {
    assert.equal(after.ast().workbook.conformance,family);
    const report=await after.validateSchema({});
    assert.equal(report.family,family);
    assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    assert.ok(report.checkedParts>=3);
    inspect(after,unzipSync(bytes));
  } finally { after.close() }
  return bytes;
}

async function roundTrip(parts,inspect,start='transitional') {
  const next=start==='strict'?'transitional':'strict';
  const input=zipSync(parts);
  const doc=open(input);
  try {
    assert.deepEqual(Buffer.from(doc.serialize()),Buffer.from(input));
    convert(doc,next);
    for (const mode of ['incremental','full']) {
      const bytes=await verify(doc,mode,next,(after,out)=>inspect(after,out,next));
      const back=open(bytes);
      try {
        convert(back,start);
        await verify(back,mode,start,(after,out)=>inspect(after,out,start));
      } finally { back.close() }
    }
    doc.undo();
    assert.equal(doc.ast().workbook.conformance,start);
    assert.deepEqual(Buffer.from(doc.serialize()),Buffer.from(input));
    doc.redo();
    assert.equal(doc.ast().workbook.conformance,next);
  } finally { doc.close() }
}

function reject(parts,expected,goal='strict') {
  const original=zipSync(parts);
  const doc=open(original);
  try {
    const state=doc.state();
    assert.throws(()=>convert(doc,goal),error=>{
      assert.equal(error.code,'XLSX_CONFORMANCE_UNSUPPORTED',error.message);
      for (const pattern of expected) assert.match(error.message,pattern);
      assert.ok(error.issues.length);
      return true;
    });
    assert.deepEqual(doc.state(),state);
    assert.deepEqual(Buffer.from(doc.serialize()),Buffer.from(original));
  } finally { doc.close() }
}

test('S-14 role-specific namespace mapping, explicit declarations, cycles and private URI-valued data',async()=>{
  const parts=empty();
  edit(parts,'xl/workbook.xml','<workbook ','<workbook conformance="transitional" ');
  edit(parts,path,'<sheetData/>','<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>'+tr+'</t></is></c></row></sheetData>'+
    '<hyperlinks><hyperlink ref="A1" xmlns:q="'+tr+'" q:id="web" display="'+tr+'/display"/></hyperlinks>');
  const targets='xl/worksheets/_rels/sheet1.xml.rels';
  parts[targets]=strToU8('<Relationships xmlns="'+op+'"><Relationship Id="web" Type="'+tr+'/hyperlink" Target="'+tr+'/chart" TargetMode="External"/>'+
    '<Relationship Id="cycle" Type="urn:example:cycle" Target="../workbook.xml"/></Relationships>');
  edit(parts,'_rels/.rels','</Relationships>','<Relationship Id="custom" Type="'+tr+'/custom-properties" Target="docProps/custom.data"/>'+
    '<Relationship Id="extended" Type="'+tr+'/extended-properties" Target="docProps/app.xml"/>'+
    '<Relationship Id="private" Type="'+tr+'/customXml" Target="customXml/item.xml"/></Relationships>');
  edit(parts,'[Content_Types].xml','</Types>','<Override PartName="/docProps/custom.data" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>'+
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
  parts['docProps/custom.data']=strToU8('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'+
    '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="'+tr+'"><vt:lpwstr>'+tr+'</vt:lpwstr></property></Properties>');
  parts['docProps/app.xml']=strToU8('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Unit</Application></Properties>');
  parts['customXml/item.xml']=strToU8('<record xmlns="urn:source" xmlns:q="'+tr+'" uri="'+tr+'/drawing"/>');
  parts['orphan.xml']=strToU8('<record xmlns:q="'+tr+'"/>');
  reject(parts,[/cycle/u]);
  edit(parts,targets,/<Relationship Id="cycle"[^>]*\/>/u,'');
  await roundTrip(parts,(_,out,family)=>{
    const strict=family==='strict';
    const prefix=strict?sr:tr;
    assert.ok(strFromU8(out['xl/workbook.xml']).includes('conformance="'+family+'"'));
    assert.ok(strFromU8(out['_rels/.rels']).includes(prefix+(strict?'/customProperties':'/custom-properties')));
    assert.ok(strFromU8(out['_rels/.rels']).includes(prefix+(strict?'/extendedProperties':'/extended-properties')));
    assert.ok(strFromU8(out[targets]).includes('Type="'+prefix+'/hyperlink"'));
    assert.ok(strFromU8(out[targets]).includes('Target="'+tr+'/chart"'));
    assert.ok(strFromU8(out[path]).includes('display="'+tr+'/display"'));
    assert.ok(strFromU8(out[path]).includes('xmlns:q="'+prefix+'"'));
    assert.ok(strFromU8(out['docProps/custom.data']).includes('name="'+tr+'"'));
    for (const untouched of ['orphan.xml','customXml/item.xml']) assert.deepEqual(out[untouched],parts[untouched]);
  });
});

test('S-14 CT_Drawing, color scales, chart percentages, relationships and style aliases',async()=>{
  const parts=read('xlsx-07-native-charts.xlsx');
  const chart='xl/drawings/charts/chart1.xml',drawing='xl/drawings/drawing1.xml',theme='xl/theme/theme1.xml';
  edit(parts,theme,'<a:srgbClr val="156082" />','<a:srgbClr val="156082"><a:lumMod val="50125"/></a:srgbClr>');
  edit(parts,chart,/<c:lineChart>.*?<\/c:lineChart>/u,'<c:doughnutChart><c:holeSize val="45"/></c:doughnutChart>');
  await roundTrip(parts,(after,out,family)=>{
    const strict=family==='strict';
    const ns=strict?'http://purl.oclc.org/ooxml/drawingml/':'http://schemas.openxmlformats.org/drawingml/2006/';
    assert.ok(strFromU8(out[drawing]).includes('uri="'+ns+'chart"'));
    assert.ok(strFromU8(out[drawing]).includes('xmlns:xdr="'+ns+'spreadsheetDrawing"'));
    assert.match(strFromU8(out[theme]),/lumMod val="50\.125%"/u);
    assert.match(strFromU8(out[chart]),/holeSize val="45%"/u);
    assert.match(strFromU8(out['xl/styles.xml']),/<x:start\/><x:end\/>/u);
    const items=after.ast().worksheets.get(sheetId).drawings;
    assert.equal(items[0].chartPartPath,chart);
    assert.equal(items[0].chart.plots[0].holeSize,45);
    assert.equal(items[0].drawingPartPath,drawing);
  });
  const broken=empty();
  edit(broken,path,'</worksheet>','<drawing xmlns:r="'+tr+'" r:id="gone"/></worksheet>');
  reject(broken,[/sheet1.xml/u,/drawing.*gone/u]);
  const mixed=read('xlsx-07-native-charts.xlsx');
  edit(mixed,drawing,'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing','http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing');
  reject(mixed,[/drawing1.xml/u,/spreadsheetDrawing/u]);
});

test('S-14 CT_DrawingHF keeps all slots and verifies shape IDs. CT_LegacyDrawing blocks migration',async()=>{
  const parts=read('xlsx-60-north-basin-print-images.xlsx');
  reject(parts,[/rLegacyPaper/u,/legacyDrawingHF/u,/paperPictures.vml/u]);
  reject(read('xlsx-04-tables-validation-review.xlsx'),[/vmlDrawing|VML drawing/u,/legacyDrawing/u]);
  const positions = ['lh','ch','rh','lf','cf','rf'].flatMap(base=>['o','e','f'].map(s=>base+s));
  edit(parts,path,/<x:legacyDrawingHF[^>]*\/>/u,'');
  edit(parts,path,'cfo="42"',positions.map(key=>key+'="42"').join(' '));
  edit(parts,'xl/worksheets/_rels/sheet1.xml.rels',/<Relationship Id="rLegacyPaper"[^>]*\/>/u,'');
  delete parts['xl/drawings/paperPictures.vml'];
  delete parts['xl/drawings/_rels/paperPictures.vml.rels'];
  await roundTrip(parts,(_,out)=>{
    const xml=strFromU8(out[path]);
    assert.ok(xml.includes('drawingHF r:id="rModernPaper"'));
    for (const key of positions) assert.ok(xml.includes(key+'="42"'));
    assert.deepEqual(out['xl/media/lab-seal.png'],parts['xl/media/lab-seal.png']);
  });
  edit(parts,path,'cfo="42"','cfo="43"');
  reject(parts,[/drawingHF.*cfo.*43/u]);
});

test('S-14 dates, physical types and metadata keep their logical identity',async()=>{
  const doc=blank('date.xlsx');
  doc.apply({kind:'sheet.setTypedCell',sheetId,cell:'A1',content:{kind:'date',iso:'2024-02-29T13:10:30.000002Z'}});
  const parts=unzipSync(doc.serialize());
  doc.close();
  await roundTrip(parts,(after,out,family)=>{
    assert.equal(strFromU8(out[path]).includes(' t="d"'),family==='strict');
    assert.equal(after.ast().worksheets.get(sheetId).cells[0].content.iso,'2024-02-29T13:10:30.000002Z');
  });
  await roundTrip(read('xlsx-26-metadata-merge-and-split.xlsx'),(after,out,family)=>{
    const base=family==='strict'?0:1;
    assert.equal(after.ast().metadataCatalog.indexBase,base);
    assert.ok(strFromU8(out[path]).includes('cm="'+(base+1)+'" vm="'+base+'"'));
  });
  await roundTrip(read('xlsx-90-strict-calendar-lexicals.xlsx'),(after,out,family)=>{
    assert.equal(after.ast().workbook.conformance,family);
    assert.ok(out['xl/calendar-order.xml']);
  },'strict');
});

test('S-14 report all non-migratable constructs without publishing a partial edit',()=>{
  reject(read('xlsx-39-transitional-calibration-schema.xlsx'),[/workbookPassword/u,/locked.xml/u,/securityDescriptor/u]);
  reject(read('xlsx-90-transitional-calendar-lexicals.xlsx'),[/reservationPassword/u,/codePage/u,/topRight/u]);
  reject(read('xlsx-39-invalid-calibration-schema.xlsx'),[/ledger.xml/u,/unlistedFormat/u],'transitional');
  reject(read('xlsx-36-strict-gate-ledger.xlsx'),[/invalid-external-uri/u],'transitional');
});

const periods=['tomorrow','today','yesterday','nextWeek','thisWeek','lastWeek','nextMonth','thisMonth','lastMonth',
  'nextQuarter','thisQuarter','lastQuarter','nextYear','thisYear','lastYear','yearToDate'];
function filtered(criteria,epoch='1900') {
  const parts=empty();
  if (epoch==='1904') edit(parts,'xl/workbook.xml','<bookViews>','<workbookPr date1904="1"/><bookViews>');
  edit(parts,path,'<sheetData/>','<sheetData/><autoFilter ref="A1:AI10">'+criteria.map((attrs,i)=>
    '<filterColumn colId="'+i+'"><dynamicFilter '+attrs+'/></filterColumn>').join('')+'</autoFilter>');
  return parts;
}
test('ST_DynamicFilterType all 35 values, CT_DynamicFilter calendar bounds and ISO precedence',async()=>{
  const types=['null','aboveAverage','belowAverage',...periods,...Array.from({length:4},(_,i)=>'Q'+(i+1)),
    ...Array.from({length:12},(_,i)=>'M'+(i+1))];
  for (const epoch of ['1900','1904']) {
    const base=epoch==='1900'?45351:43889;
    const parts=filtered(types.map(type=>'type="'+type+'"'+(periods.includes(type)?' val="'+(base+0.5)+'" maxVal="'+(base+1)+'"'
      : type.endsWith('Average')?' val="0.125"':'')),epoch);
    await roundTrip(parts,after=>{
      const columns=after.ast().worksheets.get(sheetId).autoFilter.columns;
      assert.deepEqual(columns.map(c=>c.criteria.type),types);
      for (const {criteria} of columns) {
        const {type}=criteria;
        if (periods.includes(type)) assert.deepEqual(criteria,{kind:'dynamic',type,
          valueIso:'2024-02-29T12:00:00',maximumValueIso:'2024-03-01T00:00:00'});
        else if (type.endsWith('Average')) assert.deepEqual(criteria,{kind:'dynamic',type,value:0.125});
        else assert.deepEqual(criteria,{kind:'dynamic',type});
      }
    });
  }
  const prior=filtered(['type="today" val="60" valIso="2026-01-01T00:00:00" maxVal="61" maxValIso="2026-01-02T00:00:00"']);
  await roundTrip(prior,after=>assert.deepEqual(after.ast().worksheets.get(sheetId).autoFilter.columns[0].criteria,
    {kind:'dynamic',type:'today',valueIso:'2026-01-01T00:00:00',maximumValueIso:'2026-01-02T00:00:00'}));
  reject(filtered(['type="today" val="60" maxVal="61"']),[/dynamicFilter.*60/u]);
  reject(filtered(['type="today" val="61"']),[/dynamicFilter.*maxVal/u]);
  reject(filtered(['type="M1" val="1"']),[/dynamicFilter.*M1/u]);
  reject(filtered(['type="aboveAverage" val="2" maxVal="3"']),[/dynamicFilter.*numeric/u]);
  for (const bad of ['','type="M13"','type="Q5"','type="Yesterday"','type="today" valIso="invalid"']) {
    const invalid=filtered([bad]);
    const source=open(invalid);
    assert.equal(source.ast().worksheets.get(sheetId).opaqueSource,true);
    source.close();
    reject(invalid,[/dynamicFilter/u]);
  }
});

test('Drawing and filter host grammar for both Ecma schema families',()=>{
  for (const family of ['strict','transitional']) {
    const strict=family==='strict';
    const ns=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const relationship=strict?sr:tr;
    const check=(value,valid=true)=>{
      const sheet='<worksheet xmlns="'+ns+'" xmlns:rel="'+relationship+'"><sheetData/>'+value+'</worksheet>';
      const report=validateOoxmlSchema(new Map([[path,strToU8(sheet)]]),[{path,contentType:'application/xml'}],family);
      assert.equal(report.checkedParts,1);
      assert.equal(report.invalidParts,Number(!valid),family+' '+value+' '+JSON.stringify(report.issues));
    };
    for (const kind of ['drawing','drawingHF','legacyDrawing','legacyDrawingHF']) {
      const first='<'+kind+' rel:id="a"/>';
      check(first,!strict || !kind.startsWith('legacy'));
      check('<'+kind+'/>',false);
      check('<'+kind+' id="a"/>',false);
      check('<'+kind+' rel:id="a" xmlns:rel="'+(strict?tr:sr)+'"/>',false);
      check(first+first,false);
      check(first+'<sheetData/>',false);
    }
    check('<drawing rel:id="a"/><drawingHF rel:id="b"/>');
    check('<drawingHF rel:id="b"/><drawing rel:id="a"/>',false);
    for(const base of ['lh','ch','rh','lf','cf','rf']) for (const suffix of ['o','e','f']) {
      for (const value of ['0','4294967295','4294967296','-1','1.5']) {
        check('<drawingHF rel:id="a" '+base+suffix+'="'+value+'"/>',value==='0'||value==='4294967295');
      }
    }
    const filter=inner=>'<autoFilter ref="A1:A2"><filterColumn colId="0">'+inner+'</filterColumn></autoFilter>';
    const item='<dynamicFilter type="M1"/>';
    check(filter(item));
    check(filter(item+item),false);
    check(filter('<dynamicFilter/>'),false);
    check(filter('<dynamicFilter type="today" val="1" maxVal="2"/>'),!strict);
    check(filter('<dynamicFilter type="today" valIso="2024-02-29T00:00:00" maxValIso="2024-03-01T00:00:00"/>'));
    check(filter('<dynamicFilter type="today" valIso="2025-02-29T00:00:00"/>'),false);
    for (const type of ['M0','M13','Q0','Q5','Today','lastyear','']) {
      check(filter('<dynamicFilter type="'+type+'"/>'),false);
    }
  }
});

test('CT_LegacyDrawing, Transitional edits keep the page and note owners intact',async()=>{
  for (const [file,kind] of [['xlsx-60-north-basin-print-images.xlsx','legacyDrawingHF'],['xlsx-04-tables-validation-review.xlsx','legacyDrawing']]) {
    const source=read(file);
    const doc=open(source);
    try {
      const refs = parts=>strFromU8(parts[path]).match(new RegExp('<(?:\\w+:)?'+kind+'\\s+[^>]*?\\bid="([^"]+)"','u'))?.[1];
      const id=refs(source);
      assert.ok(id);
      const links=doc.ast().source.relationships;
      const target=links.find(link=>link.source===path && link.id===id && link.type===tr+'/vmlDrawing')?.resolved;
      assert.ok(source[target]?.length);
      doc.apply({kind:'sheet.setPrintSettings',sheetId,printOptions:{gridLines:true}});
      for (const mode of ['incremental','full']) {
        const bytes=doc.compile({mode}).bytes;
        const parts=unzipSync(bytes);
        assert.equal(refs(parts),id);
        const after=open(bytes);
        try {
          assert.ok(after.ast().source.relationships.some(link=>link.source===path && link.id===id && link.resolved===target));
          const check=await after.validateSchema({part:path});
          assert.equal(check.invalidParts,0,JSON.stringify(check.issues));
        } finally { after.close() }
      }
    } finally { doc.close() }
  }
});

test('S-14 · consolidate label aliases, source exclusivity and dataRefs counts',async()=>{
  for(const file of ['xlsx-73-harbor-analysis-and-model.xlsx','xlsx-81-harbor-xml-maps.xlsx']) {
    const source=read(file);
    reject(source,[/dataRef\[1\]/u,/sheet and ref/u]);
    edit(source,path,/(<x:dataRef )name="[^"]+" /gu,'$1');
    await roundTrip(source,(after,out)=>{
      const xml=strFromU8(out[path]);
      assert.ok(xml.includes('startLabels="1"'));
      assert.ok(!xml.includes('leftLabels='));
      assert.ok(xml.includes('ref="B5:B7"'));
      assert.ok(xml.includes('ref="A4:A5"'));
      const item=after.inspectPackage({view:'workbook-package',section:'data-sources'}).rows.find(r=>r.kind==='consolidation');
      assert.deepEqual(item.detail,['Intake Ledger · B5:B7','Field Notes · A4:A5']);
    });
  }
  const make=(flags,refs='<dataRefs count="0"/>')=>{
    const parts=empty();
    edit(parts,path,'<sheetData/>','<sheetData/><dataConsolidate '+flags+'>'+refs+'</dataConsolidate>');
    return parts;
  };
  for(const [left,start] of [['1','true'],['false','0']]) {
    await roundTrip(make('leftLabels="'+left+'" startLabels="'+start+'"'),(_,out)=>{
      const xml=strFromU8(out[path]);
      assert.ok(xml.includes('startLabels="'+start+'"'));
      assert.ok(!xml.includes('leftLabels='));
    });
  }
  for (const [flags,refs,reason] of [
    ['leftLabels="0" startLabels="true"',undefined,/Conflicting dataConsolidate/u],
    ['leftLabels="invalid" startLabels="0"',undefined,/Invalid dataConsolidate/u],
    ['','<dataRefs count="1"/>',/dataRefs count/u],
    ['','<dataRefs><dataRef sheet="S"/></dataRefs>',/dataRef\[1\]/u],
    ['','<dataRefs><dataRef ref="A1:B3"/></dataRefs>',/dataRef\[1\]/u],
    ['','<dataRefs><dataRef/></dataRefs>',/dataRef\[1\]/u],
  ]) reject(make(flags,refs),[reason]);
  for (const fn of ['average','count','countNums','max','min','product','stdDev','stdDevp','sum','var','varp']) {
    await roundTrip(make('function="'+fn+'" startLabels="0" topLabels="0" link="0"'),(_,out)=>{
      assert.ok(strFromU8(out[path]).includes('function="'+fn+'"'));
    });
  }
});

test('S-14 migration inventory for the 169 local samples',async()=>{
  const files=[...xlsxFixtureBaseline(fixtures)].filter(name=>name.endsWith('.xlsx')).sort();
  assert.equal(files.length,169);
  const totals={both:0,unsupported:0,encrypted:0,signed:0};
  for (const file of files) {
    const bytes=readFileSync(join(fixtures,file));
    let doc;
    try {
      doc=open(bytes);
    } catch (error) {
      assert.match(file,/^xlsx-37-(agile|standard)-/u);
      assert.match(error.message,/encrypted/iu);
      totals.encrypted++;
      continue;
    }
    try {
      const before=doc.state();
      const source=doc.ast().workbook.conformance;
      const target=source==='strict'?'transitional':'strict';
      try {
        convert(doc,target);
      } catch (error) {
        if (error.code==='XLSX_SIGNED') {
          assert.match(file,/^xlsx-37-signed-/u);
          totals.signed++;
        } else {
          assert.equal(error.code,'XLSX_CONFORMANCE_UNSUPPORTED',file+' '+error.message);
          assert.ok(error.issues?.every(({part,detail})=>part && detail));
          totals.unsupported++;
          console.log(JSON.stringify({file,issues:error.issues}));
        }
        assert.deepEqual(doc.state(),before,file);
        assert.deepEqual(Buffer.from(doc.serialize()),bytes,file);
        continue;
      }
      for (const mode of ['incremental','full']) {
        const next=await verify(doc,mode,target,()=>{});
        const re=open(next);
        try {
          convert(re,source);
          await verify(re,mode,source,()=>{});
        } finally { re.close() }
      }
      totals.both++;
    } finally { doc.close() }
  }
  console.log('S-14 inventory',totals);
  assert.equal(totals.encrypted,2);
  assert.equal(totals.signed,1);
  assert.ok(totals.both>=140);
});
