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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { strFromU8 as str, strToU8 as data, unzipSync, zipSync } from 'fflate';

const runFiles=xlsxSchemaCheck('style-references');
const {validateXlsxPackageForSave:validate} = await xlsxPart('spreadsheet/validation.js');
const {parseXlsxStylesModel:parse} = await xlsxPart('spreadsheet/styles.js');
const {openXlsxPackage} = await xlsxPart('parser/package.js');
const schemaRoot = runFiles.schema, fixtures = runFiles.fixtures;
const opts = {preview:false}, sheetId='workbook:sheet:1', stylePart='xl/styles.xml', page='xl/worksheets/sheet1.xml';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const book=blank('style.xlsx',opts);
book.apply({kind:'sheet.setRangeStyle',sheetId,range:'A1',style:{font:{bold:true}}});
const seed=unzipSync(book.serialize());
book.close();
const anchor='<xf numFmtId="164" fontId="1" fillId="1" borderId="1"><alignment readingOrder="2"/><protection locked="0" hidden="1"/></xf>';
const direct='<xf xfId="1" applyNumberFormat="0" applyFont="0" applyFill="0" applyBorder="0" applyProtection="0" applyAlignment="0"/>';
const xml='<styleSheet xmlns="'+sml+'"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>'
  +'<fonts count="2"><font/><font><b/></font></fonts>'
  +'<fills count="2"><fill><patternFill/></fill><fill><gradientFill/></fill></fills>'
  +'<borders count="2"><border/><border><bottom style="thick"/></border></borders>'
  +'<cellStyleXfs count="2"><xf/>'+anchor+'</cellStyleXfs>'
  +'<cellXfs count="4"><xf xfId="0"><alignment/><protection/></xf><xf numFmtId="1"/><xf numFmtId="2"/>'+direct+'</cellXfs>'
  +'<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Detail" xfId="1"/></cellStyles>'
  +'<dxfs count="0"/></styleSheet>';
const grid='<worksheet xmlns="'+sml+'"><cols><col min="2" max="2" style="1"/></cols>'
  +'<sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row customFormat="1" s="2"><c><v>3</v></c>'
  +'<c s="3"><v>4</v></c><c s="3"><v>5</v></c></row></sheetData></worksheet>';
const parts=(strict,styles=xml,cells=grid)=>{
  const p={...seed,[stylePart]:data(styles),[page]:data(cells)};
  if(strict) for (const name of Object.keys(p)) p[name]=data(str(p[name])
    .replaceAll(sml,'http://purl.oclc.org/ooxml/spreadsheetml/main')
    .replaceAll(rel,'http://purl.oclc.org/ooxml/officeDocument/relationships'));
  return p;
};
const entries=p=>new Map(Object.entries(p));
const pack=p=>Buffer.from(zipSync(p));
const session=p=>open('style.xlsx',pack(p),opts);
const sheet=s=>s.ast().worksheets.get(sheetId);
const view=(s,addr)=>sheet(s).cellPresentations.get(addr);
const agent=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{...selector,sheetId}}).xlsx;
const set=(addr,value)=>({kind:'sheet.setCell',sheet:sheetId,cell:addr,value});
const makeStyle=(addr,style)=>({kind:'sheet.setRangeStyle',sheetId,range:addr,style});
const checkSchema=(p,strict,valid=true)=>{
  if(!schemaRoot)return;
  const xsd=resolve(schemaRoot,strict?'schema1':'schema4','sml.xsd');
  const result=spawnSync('xmllint',['--nonet','--noout','--schema',xsd,'-'],{input:p[stylePart]});
  assert.equal(result.status,valid?0:3,String(result.stderr));
};
for(const strict of [false,true]) {
  const profile=strict?'Strict':'Transitional';
  test(profile+' S-28 CT_Xf CT_CellProtection CT_CellAlignment default, column, row and cell to named base and resources',()=>{
    const p=parts(strict);
    validate(entries(p));
    checkSchema(p,strict);
    const s=session(p);
    const check=b=>{
      const values=['A1','B1','A2','B2'].map(addr=>view(b,addr));
      assert.deepEqual(values.map(v=>v.styleSource.kind),['default','column','row','cell']);
      assert.deepEqual(values.map(v=>v.effectiveStyleIndex),[0,1,2,3]);
      const [normal,,,detail]=values.map(v=>v.resolvedStyle);
      assert.equal(normal.namedStyle.name,'Normal');
      assert.deepEqual(normal.protection,{locked:true,hidden:false});
      assert.deepEqual(normal.alignment,{horizontal:'general',vertical:'bottom',textRotation:0,indent:0,
        relativeIndent:0,wrapText:false,shrinkToFit:false,justifyLastLine:false});
      assert.equal(detail.namedStyle.name,'Detail');
      assert.equal(detail.font.bold,true);
      assert.equal(detail.fill.kind,'gradient');
      assert.deepEqual(['degree','top','bottom','left','right'].map(k=>detail.fill[k]),[0,0,0,0,0]);
      assert.equal(detail.border.bottom.style,'thick');
      assert.deepEqual(detail.numberFormat,{id:164,code:'0.000'});
      assert.deepEqual(detail.protection,{locked:false,hidden:true});
      assert.equal(detail.alignment.readingOrder,2);
      assert.equal(agent(b,{scope:'cell',cell:'B2'}).cell.formattedValue,'4.000');
    };
    check(s);
    s.apply(set('D4',5));
    for(const mode of ['incremental','full']){
      const saved=s.compile({mode}).bytes;
      checkSchema(unzipSync(saved),strict);
      const reopened=open('style.xlsx',saved,opts);
      check(reopened);
      reopened.close();
    }
    s.apply({kind:'sheet.setProtection',sheetId,protection:{sheet:true}});
    assert.throws(()=>s.apply(set('A1',9)),{code:'XLSX_PROTECTED'});
    s.apply(set('B2',9));
    assert.equal(agent(s,{scope:'cell',cell:'B2'}).cell.value,9);
    s.close();
  });
  test(profile+' S-28 dangling resource references point back to both owning cells',()=>{
    for(const [attribute,source,raw] of [['xfId',direct,'91'],['fontId',anchor,'89'],['borderId',anchor,'88'],
      ['fillId',anchor,'87'],['numFmtId',anchor,'2048']]){
      const p=parts(strict,xml.replace(source,source.replace(new RegExp(attribute+'="[0-9]+"'),attribute+'="'+raw+'"')));
      checkSchema(p,strict);
      const input=pack(p), s=open('invalid-style.xlsx',input,opts);
      assert.equal(agent(s,{scope:'cell',cell:'A1'}).cell.value,1);
      assert.deepEqual(agent(s,{scope:'diagnostics'}).items.filter(d=>d.kind==='style')
        .map(d=>[d.cell,d.attribute,d.value]),[['B2',attribute,Number(raw)],['C2',attribute,Number(raw)]]);
      assert.deepEqual(s.serialize(),input);
      assert.throws(()=>validate(entries(p)),new RegExp(attribute));
      s.close();
    }
    const s=session(parts(strict,xml,grid.replace('s="3"','s="99"')));
    assert.equal(view(s,'B2').effectiveStyleIndex,2);
    assert.equal(agent(s,{scope:'diagnostics'}).items.find(d=>d.kind==='style').cell,'B2');
    s.close();
  });
  test(profile+' S-28 CT_GradientFill ST_GradientFillLeftRightTopBottom all edges and endpoints',()=>{
    for(const edge of ['left','right','top','bottom']) for(const value of [-0.01,0,0.5,1,1.01]){
      const p=parts(strict,xml.replace('<gradientFill/>','<gradientFill '+edge+'="'+value+'"/>'));
      // Older schema allows any double. The normative prose and 2026 type
      // restrict each individual edge to the closed interval [0,1].
      if(value<0||value>1)assert.throws(()=>validate(entries(p)),new RegExp('gradient '+edge));
      else {
        checkSchema(p,strict);
        const s=session(p);
        assert.equal(view(s,'B2').resolvedStyle.fill[edge],value);
        s.apply(set('E1',7));
        const b=open('reopened.xlsx',s.compile({mode:'full'}).bytes,opts);
        assert.equal(view(b,'B2').resolvedStyle.fill[edge],value);
        b.close();
        s.close();
      }
    }
  });
}

for(const strict of [false,true]) {
  const profile=strict?'Strict':'Transitional';
  test(profile+' ST_BorderId ST_CellStyleXfId ST_FillId ST_FontId ST_NumFmtId lexical range versus resource bounds',()=>{
    for(const field of ['borderId','xfId','fillId','fontId','numFmtId']) {
      for(const raw of ['0','4294967295','-1','4294967296','1.5']){
        const text=xml.replace('<xf numFmtId="1"/>','<xf '+field+'="'+raw+'"/>');
        const p=parts(strict,text);
        const lexical=raw==='0'||raw==='4294967295';
        checkSchema(p,strict,lexical);
        if(!lexical) assert.throws(()=>parse(entries(p)),new RegExp(field));
        else if(raw==='0') validate(entries(p));
        else assert.equal(parse(entries(p)).invalidReferences.get(1).attribute,field);
      }
    }
  });
  test(profile+' ordered style collections, explicit and omitted alignment, gradient type and protection',()=>{
    for (const order of [0,1,2]) {
      const p=parts(strict,xml.replace('readingOrder="2"','readingOrder="'+order+'"'));
      checkSchema(p,strict);
      const s=session(p);
      assert.equal(view(s,'B2').resolvedStyle.alignment.readingOrder,order);
      s.close();
    }
    for(const type of ['linear','path']){
      const p=parts(strict,xml.replace('<gradientFill/>','<gradientFill type="'+type+'" degree="45"/>'));
      checkSchema(p,strict);
      const fill=parse(entries(p)).fills[1];
      assert.deepEqual([fill.type,fill.degree],[type,45]);
    }
    for(const [from,to] of [['<alignment/><protection/>','<protection/><alignment/>'],['<alignment/>','<alignment/><alignment/>'],
      ['<protection/>','<protection locked="2"/>'],['<protection/>','<protection hidden="wrong"/>'],
      ['<gradientFill/>','<gradientFill type="radial"/>'],['<gradientFill/>','<gradientFill><invalid/></gradientFill>'],
      ['<alignment/>','<alignment readingOrder="false"/>'],['<alignment/>','<alignment horizontal="x"/>'],
      ['<xf numFmtId="1"/>','<xf applyFont="x"/>'],['</styleSheet>','<fonts/></styleSheet>'],
      ['<dxfs count="0"/>','<dxfs/><dxfs/>']]){
      const p=parts(strict,xml.replace(from,to));
      checkSchema(p,strict,false);
      assert.throws(()=>validate(entries(p)));
    }
    assert.throws(()=>validate(entries(parts(strict,xml.replace('readingOrder="2"','readingOrder="3"')))),/reading order/u);
    for(const name of ['cellStyleXfs','cellXfs','cellStyles']){
      const p=parts(strict,xml.replace(new RegExp('<'+name+'[^>]*>.*?</'+name+'>'),'<'+name+'/>'));
      checkSchema(p,strict,false);
      assert.throws(()=>validate(entries(p)),/at least one/u);
    }
  });
  test(profile+' conditional format resources and changing one of two cells sharing an xf',()=>{
    const format='<dxfs count="1"><dxf><font><i/></font></dxf></dxfs>';
    const cf='<conditionalFormatting sqref="B2"><cfRule type="expression" dxfId="0" priority="1"><formula>B2&gt;0</formula></cfRule></conditionalFormatting>';
    const make=(rule)=>parts(strict,xml.replace('<dxfs count="0"/>',format),grid.replace('</worksheet>',rule+'</worksheet>'));
    const s=session(make(cf));
    assert.equal(sheet(s).conditionalFormattingRules[0].differentialStyle.font.italic,true);
    s.apply(makeStyle('B2',{font:{italic:true}}));
    for (const b of [s,open('edit.xlsx',s.compile({mode:'full'}).bytes,opts)]){
      assert.equal(view(b,'B2').resolvedStyle.font.italic,true);
      assert.equal(view(b,'C2').resolvedStyle.font.italic,false);
      assert.equal(view(b,'C2').resolvedStyle.font.bold,true);
      assert.equal(view(b,'C2').effectiveStyleIndex,3);
      if (b!==s)b.close();
    }
    s.close();
    assert.throws(()=>validate(entries(make(cf.replace('dxfId="0"','dxfId="1"')))),/dxfs/u);
  });
}

if(fixtures)test('S-28 actual package closure by style part and owner',t=>{
  const counts={files:0,nonZip:0,strict:0,transitional:0,absent:0,xfs:0,baseXfs:0,invalidResources:0,cell:0,row:0,column:0};
  for(const name of readdirSync(fixtures).filter(name=>name.endsWith('.xlsx')).sort()){
    counts.files++;
    const bytes=readFileSync(resolve(fixtures,name));
    if(bytes[0]!==80){counts.nonZip++;continue}
    const styles=parse(openXlsxPackage(bytes).entries);
    if(!styles){counts.absent++;continue}
    const s=open(name,bytes,opts);
    try{
      counts[s.ast().workbook.conformance]++;
      counts.xfs+=styles.cellFormats.length;
      counts.baseXfs+=styles.cellStyleFormats.length;
      counts.invalidResources+=styles.invalidReferences?.size??0;
      for(const sheet of s.ast().worksheets.values()){
        for(const [bucket,items] of [['row',sheet.rows],['column',sheet.columnRanges],['cell',sheet.cells]]){
          for(const item of items??[])if(item.styleDiagnostic){
            counts[bucket]++;
            t.diagnostic(name+' '+sheet.partPath+' '+bucket+' '+(item.reference??item.index??item.min)+' '+JSON.stringify(item.styleDiagnostic));
          }
        }
      }
    }finally{s.close()}
  }
  t.diagnostic(JSON.stringify(counts));
  assert.ok(counts.strict&&counts.transitional);
  assert.equal(counts.invalidResources,0);
});

for (const strict of [false,true]) {
  const profile=strict?'Strict':'Transitional';
  test(profile+' CT_Xf optional IDs, explicit zero, apply flags and quote prefix',()=>{
    const minimal=attrs=>'<styleSheet xmlns="'+sml+'"><cellXfs><xf '+attrs+'/></cellXfs></styleSheet>';
    const p=parts(strict,minimal(''),grid.replace(/ style="1"| s="[23]"/gu,''));
    checkSchema(p,strict);
    validate(entries(p));
    assert.equal(parse(entries(p)).invalidReferences,undefined);
    for(const key of ['fontId','borderId','fillId','xfId']) {
      const explicit=parts(strict,minimal(key+'="0"'));
      assert.equal(parse(entries(explicit)).invalidReferences.get(0).attribute,key);
    }
    const flags=['applyNumberFormat','applyFont','applyFill','applyBorder','applyAlignment','applyProtection','pivotButton','quotePrefix'];
    for(const bit of [0,1]){
      const attrs=flags.map(name=>name+'="'+bit+'"').join(' ');
      const p=parts(strict,xml.replace('<xf numFmtId="1"/>','<xf numFmtId="1" '+attrs+'><extLst/></xf>'));
      checkSchema(p,strict);
      const xf=parse(entries(p)).cellFormats[1];
      for(const key of flags)assert.equal(xf[key],!!bit);
    }
  });
  test(profile+' CT_GradientStop position, required color and cardinality',()=>{
    const color='<color rgb="FFAABBCC"/>';
    const stop=value=>'<stop position="'+value+'">'+color+'</stop>';
    const make=items=>parts(strict,xml.replace('<gradientFill/>','<gradientFill>'+items+'</gradientFill>'));
    const p=make(stop(0)+stop(0.5)+stop(1));
    checkSchema(p,strict);
    assert.deepEqual(parse(entries(p)).fills[1].stops.map(s=>s.position),[0,0.5,1]);
    for(const bad of ['<stop>'+color+'</stop>','<stop position="0"/>','<stop position="0">'+color+color+'</stop>',
      '<stop position="0"><fgColor rgb="FFAABBCC"/></stop>']){
      const p=make(bad);
      checkSchema(p,strict,false);
      assert.throws(()=>validate(entries(p)));
    }
    for(const bad of [-0.01,1.01])assert.throws(()=>validate(entries(make(stop(bad)))),/gradient stop position/u);
  });
}
