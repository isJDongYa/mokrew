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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { strFromU8 as str, strToU8 as data, unzipSync, zipSync } from 'fflate';

const runFiles=xlsxSchemaCheck('style-colors', { iso: true });
const { validateXlsxPackageForSave: validate } = await xlsxPart('spreadsheet/validation.js');
const { parseXlsxStylesModel: parse, resolveXlsxStyleColor: color } = await xlsxPart('spreadsheet/styles.js');
const { XLSX_INDEXED_COLORS: palette } = await xlsxPart('spreadsheet/styleColor.js');
const { parseXlsxThemeModel: theme } = await xlsxPart('spreadsheet/theme.js');
const { openXlsxPackage } = await xlsxPart('parser/package.js');
const fixtures = runFiles.fixtures;
const ecma = runFiles.schema, iso = runFiles.iso;
const styles = 'xl/styles.xml', drawing = 'xl/theme/theme1.xml', page = 'xl/worksheets/sheet1.xml';
const relations = 'xl/_rels/workbook.xml.rels', content = '[Content_Types].xml';
const opts = {preview:false}, sheetId = 'workbook:sheet:1';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const entries = parts => new Map(Object.entries(parts));
const read = bytes => open('colors.xlsx', bytes, opts);
const model = doc => doc.ast().worksheets.get(sheetId);
const stored = xml => xml.match(/<(?:\w+:)?gs\b[^>]*\bpos="[^"]+"/gu).map(v=>v.split('"').at(-2));
const convert = (doc,conformance) => doc.apply({kind:'document.setConformance',conformance});

if (fixtures) test('S-P20 S-29 sample coverage, palette bindings and lossless full compilation', t => {
  const counts = {files:0,nonZip:0,absent:0,strict:0,transitional:0,xfs:0,baseXfs:0,
    palettes:0,entries:0,mru:0,rejectedMissingRgb:0,compiled:0,unchanged:0,blocked:[]};
  for(const file of readdirSync(fixtures).filter(name=>name.endsWith('.xlsx')).sort()) {
    const bytes = readFileSync(resolve(fixtures,file));
    counts.files++;
    if(bytes[0]!==80){counts.nonZip++;continue}
    const source = openXlsxPackage(bytes).entries, style = parse(source);
    if(!style){counts.absent++;continue}
    assert.equal(style.invalidReferences,undefined,file);
    counts.xfs+=style.cellFormats.length;
    counts.baseXfs+=style.cellStyleFormats.length;
    const before = source.get(style.partPath);
    if(style.colors.mru.length) counts.mru++;
    if(style.colors.indexed.length){
      counts.palettes++;
      counts.entries+=style.colors.indexed.length;
      const edited = str(before).replace(/(<(?:\w+:)?rgbColor\b[^>]*?)\s+rgb=(['"])[a-fA-F0-9]{8}\2/u,'$1');
      assert.notEqual(edited,str(before),file);
      const doc = read(zipSync({...unzipSync(bytes),[style.partPath]:data(edited)}));
      try {
        assert.throws(()=>doc.compile({mode:'full'}),/indexed color ARGB/u,file);
        counts.rejectedMissingRgb++;
      } finally { doc.close() }
    }
    const doc = read(bytes);
    try {
      counts[doc.ast().workbook.conformance]++;
      let compiled;
      try { compiled=doc.compile({mode:'full'}).bytes }
      catch(error) {
        assert.match(error.message,/Remove digital signatures/u,file);
        assert.equal(hash(doc.serialize()),hash(bytes),file);
        counts.blocked.push([file,String(error.message).slice(0,110)]);
        continue;
      }
      const target=openXlsxPackage(compiled).entries;
      const reopened=parse(target);
      assert.deepEqual(reopened.colors,style.colors,file);
      assert.deepEqual(reopened.cellFormats,style.cellFormats,file);
      assert.deepEqual(reopened.cellStyleFormats,style.cellStyleFormats,file);
      assert.deepEqual(reopened.fonts,style.fonts,file);
      assert.deepEqual(reopened.fills,style.fills,file);
      assert.deepEqual(reopened.borders,style.borders,file);
      if (hash(before)===hash(target.get(reopened.partPath))) counts.unchanged++;
      counts.compiled++;
    } finally { doc.close() }
  }
  t.diagnostic(JSON.stringify(counts));
  assert.ok(counts.strict && counts.transitional && counts.palettes && counts.mru);
  assert.equal(counts.rejectedMissingRgb, counts.palettes);
  assert.equal(counts.compiled+counts.blocked.length,counts.strict+counts.transitional);
});

if (fixtures) test('S-29 source 36 reports separate Strict lexical defects, migration requires valid relationships', async t=>{
  const bytes=readFileSync(resolve(fixtures,'xlsx-36-strict-gate-ledger.xlsx'));
  const doc=read(bytes), parts=unzipSync(bytes);
  const rels='xl/worksheets/_rels/sheet1.xml.rels';
  try {
    const report=await doc.validateSchema({});
    assert.ok(report.issues.some(item=>item.part===styles && item.xpath.endsWith('/x:left')));
    assert.ok(report.issues.some(item=>item.part===drawing && item.detail.includes('ST_PositiveFixedPercentage')));
    assert.throws(()=>convert(doc,'transitional'),/invalid-external-uri/u);
    assert.equal(hash(doc.serialize()),hash(bytes));
    t.diagnostic(JSON.stringify({sha256:hash(bytes),issues:report.issues.filter(item=>[styles,drawing].includes(item.part))
      .map(({part,xpath})=>({part,xpath}))}));
  } finally { doc.close() }
  // In-memory control only. No external target is fetched or changed on disk.
  parts[rels]=data(str(parts[rels]).replace('%ZZ','%25ZZ'));
  const legacy=Array.from({length:3},()=>['0','50000','100000']).flat();
  assert.deepEqual(stored(str(parts[drawing])),legacy);
  for (const mode of ['incremental','full']) {
    let input=zipSync(parts);
    for(const family of ['transitional','strict']) {
      const s=read(input);
      try {
        convert(s,family);
        input=s.compile({mode}).bytes;
      } finally { s.close() }
      const other=read(input);
      try {
        assert.equal(other.ast().workbook.conformance,family);
        assert.equal((await other.validateSchema({})).invalidParts,0);
        const out=unzipSync(input), strict=family==='strict';
        assert.match(str(out[styles]),strict?/<x:start\s*\/><x:end\s*\/>/u:/<x:left\s*\/><x:right\s*\/>/u);
        assert.deepEqual(stored(str(out[drawing])),strict?legacy.map(v=>Number(v)/1000+'%'):legacy);
      } finally { other.close() }
    }
  }
});

test('S-29 P1 §18.8.27 64 palette entries, system fallbacks and §18.8.3 tint',()=>{
  // SHA-256 of the concatenated ARGB values in table order, extracted from Part 1.
  assert.equal(palette.length,64);
  assert.equal(hash(palette.join('')),'1a51bde693bdff2a8829ffe035fd2f6cc7d45e1b387c9fc631b87309dc134e73');
  const indexed=index=>color({kind:'indexed',index});
  for (const [index,rgb] of palette.entries()) {
    assert.equal(indexed(index).rgb,'FF'+rgb.slice(2));
    assert.equal(indexed(index).unresolved,false);
  }
  assert.deepEqual([64,65,66].map(index=>indexed(index).rgb),['FF000000','FFFFFFFF','FF000000']);
  assert.ok([64,65,66].every(index=>indexed(index).unresolved));
  const tint=(rgb,tint)=>color({kind:'rgb',rgb,tint}).rgb;
  assert.equal(tint('7FC8C8C8',-.5),'7F646464');
  assert.equal(tint('80C8C8C8',-1),'80000000');
  assert.equal(tint('FF646464',.75),'FFD8D8D8');
  assert.equal(tint('FF646464',1),'FFFFFFFF');
});

const types='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const rootRel='http://schemas.openxmlformats.org/package/2006/relationships';
const seed=blank('test.xlsx',opts);
seed.apply({kind:'sheet.setRangeStyle',sheetId,range:'A1',style:{font:{bold:true}}});
const start=unzipSync(seed.serialize());
seed.close();
const patternNames='none solid mediumGray darkGray lightGray darkHorizontal darkVertical darkDown darkUp darkGrid darkTrellis lightHorizontal lightVertical lightDown lightUp lightGrid lightTrellis gray125 gray0625'.split(' ');
const fontFlags={b:'bold',i:'italic',strike:'strike',outline:'outline',shadow:'shadow',condense:'condense',extend:'extend'};
const toggles=Object.keys(fontFlags).map(k=>'<'+k+'/>').join('');
const options={u:['none','single','double','singleAccounting','doubleAccounting'],scheme:['major','minor','none'],
  vertAlign:['baseline','superscript','subscript'],family:Array.from({length:15},(_,i)=>i)};
const indexed='<indexedColors><rgbColor rgb="00AAbBcC"/><rgbColor rgb="FF102030"/></indexedColors>';
const recent='<mruColors><color auto="1"/><color theme="4"/><color auto="0" indexed="1"/><color rgb="7fabcDEF"/></mruColors>';
const colors='<colors>'+indexed+recent+'</colors>';

for (const strict of [false,true]) {
  const family=strict?'Strict':'Transitional';
  const sml=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parts=Object.fromEntries(Object.entries(start).map(([k,v])=>[k,data(str(v)
    .replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main',sml)
    .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships',rel))]));
  const xml=children=>'<styleSheet xmlns="'+sml+'">'+children+'</styleSheet>';
  const parseStyle=children=>parse(entries({...parts,[styles]:data(xml(children))}));
  const font=body=>'<fonts><font>'+body+'</font></fonts>';
  const fill=body=>'<fills><fill>'+body+'</fill></fills>';
  const fg='<fgColor auto="false" rgb="FFc8c8c8" tint="-.5"/>',bg='<bgColor indexed="65"/>';
  const pattern='<patternFill patternType="solid">'+fg+bg+'</patternFill>';
  const left=strict?'start':'left',right=strict?'end':'right';
  const border='<borders count="1"><border><'+left+' style="thin"><color auto="true"/></'+left+'><'+right+' style="medium"/></border></borders>';
  const resources=['<numFmts/>','<fonts count="2"><font><color theme="4" tint="0.5"/></font><font><color indexed="1"/></font></fonts>',
    fill(pattern),border,'<cellStyleXfs><xf/></cellStyleXfs>',
    '<cellXfs><xf xfId="0" fontId="0" fillId="0" borderId="0"/><xf xfId="0" fontId="1"/></cellXfs>',
    '<cellStyles><cellStyle name="Normal" xfId="0"/></cellStyles>','<dxfs/>','<tableStyles/>',colors,'<extLst/>'];
  const all=resources.join('');
  const grid='<worksheet xmlns="'+sml+'"><sheetPr><tabColor auto="false" theme="4" tint="0.5"/></sheetPr>'+
    '<sheetData><row r="1"><c r="A1" s="0"><v>1</v></c><c r="B1" s="1"><v>2</v></c>'+
    '<c r="C1" t="inlineStr"><is><r><rPr><b/><u/><sz val="12.5"/><color auto="0" rgb="FFc8c8c8" tint="-.5"/>'+
    '<rFont val="Test"/><scheme val="minor"/></rPr><t>Color</t></r></is></c></row></sheetData>'+
    '<conditionalFormatting sqref="A1:B1"><cfRule type="colorScale" priority="1"><colorScale>'+
    '<cfvo type="min"/><cfvo type="max"/><color auto="false" theme="4"/><color indexed="1"/>'+
    '</colorScale></cfRule></conditionalFormatting></worksheet>';
  const sample={...parts,[styles]:data(xml(all)),[page]:data(grid)};

  test(family+' S-P20 implicit workbook relation, part count, content type and ownership',()=>{
    validate(entries(sample));
    const change=(key,from,to)=>{
      const text=str(sample[key]);
      assert.notEqual(text,text.replace(from,to));
      return {...sample,[key]:data(text.replace(from,to))};
    };
    const reject=(p,re)=>assert.throws(()=>validate(entries(p)),re);
    reject(change(content,types,'application/xml'),/styles content type/u);
    reject(change(relations,/\s*<Relationship Id="rStyles"[^>]*\/>/u,''),/unreferenced or duplicate/u);
    reject(change(relations,'Target="styles.xml"','Target="unknown.xml"'),/styles.*(missing|not found|exist)/iu);
    reject(change(relations,'Target="styles.xml"','TargetMode="External" Target="https://example.invalid/s.xml"'),/styles.*internal/u);
    const relTag='<Relationship Id="r2" Type="'+rel+'/styles" Target="styles.xml"/>';
    reject(change(relations,'</Relationships>',relTag+'</Relationships>'),/multiple styles/u);
    reject({...change(content,'</Types>','<Override PartName="/xl/more.xml" ContentType="'+types+'"/></Types>'),
      'xl/more.xml':sample[styles]},/unreferenced or duplicate/u);
    reject(change(styles,sml,'urn:wrong'),/styleSheet|namespace/u);
    reject(change(styles,/styleSheet/gu,'sheetData'),/styleSheet|namespace/u);
    const relPart=tag=>data('<Relationships xmlns="'+rootRel+'">'+tag+'</Relationships>');
    reject({...sample,'xl/worksheets/_rels/sheet1.xml.rels':relPart(relTag.replace('styles.xml','../styles.xml'))},/styles relationship.*workbook/u);
    reject({...sample,'xl/_rels/styles.xml.rels':relPart(relTag.replace('/styles"','/sharedStrings"').replace('styles.xml','sharedStrings.xml'))},/styles must not reference/u);
  });

  test(family+' S-29 theme rebinding preserves colors in AST, undo/redo and both compilers',async()=>{
    const doc=read(zipSync(sample));
    function check(s,rgb,light) {
      const sheet=model(s), style=ref=>sheet.cellPresentations.get(ref).resolvedStyle;
      const a=style('A1'), b=style('B1');
      assert.deepEqual([a.font.color.kind,a.font.color.index,a.font.color.tint,a.font.color.rgb],['theme',4,.5,light]);
      assert.deepEqual([a.fill.foreground.kind,a.fill.foreground.rgb,a.fill.background.index],['rgb','FF646464',65]);
      assert.deepEqual([a.border[left].color.kind,a.border[right].style],['auto','medium']);
      assert.deepEqual([b.font.color.kind,b.font.color.index,b.font.color.rgb],['indexed',1,'FF102030']);
      assert.deepEqual(sheet.conditionalFormattingRules[0].visual.colors.map(c=>c.resolvedRgb),[rgb,'FF102030']);
      for(const [cell,expected] of [['A1',rgb],['B1','FF102030']]) {
        const details=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'details',sheetId,cell}}).xlsx;
        const match=details.items.find(item=>item.kind==='conditional');
        assert.equal(match.activeVisual.color,'#'+expected.slice(-6));
        assert.equal(details.style.font.color.kind,cell==='A1'?'theme':'indexed');
      }
      assert.deepEqual(sheet.properties.tabColor,{kind:'theme',index:4,tint:.5});
      assert.equal(sheet.cells.find(c=>c.reference==='C1').content.value.runs[0].properties.color.tint,-.5);
    }
    const set=accent1=>doc.apply({kind:'workbook.setThemeColors',colors:{accent1}});
    const red=s=>check(s,'FFFF0000','FFFF8080'), green=s=>check(s,'FF00FF00','FF80FF80');
    try {
      set('FF0000'); red(doc);
      set('00FF00'); green(doc);
      doc.undo(); red(doc); doc.redo(); green(doc);
      for(const mode of ['incremental','full']) {
        const bytes=doc.compile({mode}).bytes;
        const reopened=read(bytes), output=openXlsxPackage(bytes).entries;
        try {
          green(reopened);
          assert.equal(theme(output).colors.accent1.rgb,'FF00FF00');
          const prev=parseStyle(all),next=parse(output);
          assert.deepEqual(next.colors,prev.colors);
          assert.deepEqual(next.fonts,prev.fonts);
          assert.deepEqual(next.fills,prev.fills);
          const report=await reopened.validateSchema({});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
        } finally { reopened.close() }
      }
    } finally { doc.close() }
  });

  test(family+' CT_Font and CT_PatternFill preserve explicit writes in cell and run properties',async()=>{
    const doc=read(zipSync(sample));
    const style=font=>({kind:'sheet.setRangeStyle',sheetId,range:'A1',style:{font,
      fill:{kind:'pattern',pattern:'darkGrid',foreground:{kind:'theme',index:4},background:{kind:'indexed',index:1}},
      border:{left:{style:'dotted',color:{kind:'auto',tint:.5}}}}});
    const switches=Object.fromEntries(Object.values(fontFlags).map(k=>[k,true]));
    const props={...switches,family:14,charset:134,underline:'doubleAccounting',verticalAlignment:'superscript',scheme:'none'};
    const rich=color=>({kind:'sheet.setTypedCell',sheetId,cell:'C1',content:{kind:'inlineString',value:{kind:'rich',
      runs:[{text:'color',properties:{...props,font:'Essay',fontSize:16.5,color}}]}}});
    const runColor={kind:'indexed',index:1,tint:.25};
    const check=s=>{
      const sheet=model(s),{font,fill,border}=sheet.cellPresentations.get('A1').resolvedStyle;
      const run=sheet.cells.find(c=>c.reference==='C1').content.value.runs[0].properties;
      for(const [key,value] of Object.entries(props)) {
        assert.equal(font[key],value,key);
        assert.equal(run[key],value,key);
      }
      assert.deepEqual([font.size,font.name,run.fontSize,run.font],[16.5,'Essay',16.5,'Essay']);
      assert.deepEqual([font.color.kind,font.color.tint],['auto',.5]);
      assert.deepEqual([fill.pattern,fill.foreground.kind,fill.foreground.index,fill.background.kind,fill.background.index],
        ['darkGrid','theme',4,'indexed',1]);
      assert.equal(border[left].color.tint,.5);
      assert.deepEqual(run.color,runColor);
      assert.equal(sheet.cellPresentations.get('B1').resolvedStyle.font.color.index,1);
    };
    try {
      doc.apply(style({...props,name:'Essay',size:16.5,color:{kind:'auto',tint:.5}}));
      doc.apply(rich(runColor));
      check(doc);
      const old=doc.ast();
      for(const override of [{family:15},{underline:'bad'},{scheme:'bad'},{verticalAlignment:'side'},{color:{kind:'auto',tint:-2}}]) {
        assert.throws(()=>doc.apply(style(override)));
        assert.equal(doc.ast(),old);
      }
      assert.throws(()=>doc.apply(rich({...runColor,tint:1.1})));
      assert.equal(doc.ast(),old);
      for(const mode of ['incremental','full']) {
        const reopened=read(doc.compile({mode}).bytes);
        try {
          check(reopened);
          const report=await reopened.validateSchema({});
          assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
        } finally { reopened.close() }
      }
    } finally { doc.close() }
  });

  const cases=[];
  const add=(label,body,accept=true,old=accept,recent=old)=>cases.push({label,body,accept,old,recent});
  add('empty stylesheet','');
  add('all eleven groups',all);
  for(const [i,item] of resources.entries()) {
    add('group '+i,item,i!==6,true);
    add('duplicate group '+i,item+item,false);
    if(i)add('reversed groups '+i,item+resources[i-1],false);
  }
  add('unknown group','<foreign/>',false);
  for(const [plural,single] of [['fonts','font'],['fills','fill'],['borders','border']]) {
    const rows=body=>'<'+plural+' count="1">'+body+'</'+plural+'>';
    add(plural+' no members','<'+plural+' count="0"/>');
    add(plural+' one empty member',rows('<'+single+'/>'));
    add(plural+' wrong member',rows('<color/>'),false);
    add(plural+' count mismatch',rows(''),false,true);
    add(plural+' count invalid',rows('').replace('count="1"','count="-1"'),false);
  }
  for(const [key,values] of Object.entries(options)) {
    for(const value of [...values,'wrong'])add(key+value,font('<'+key+' val="'+value+'"/>'),value!=='wrong');
    add(key+' missing',font('<'+key+'/>'),key==='u');
  }
  for(const value of [-1,15,1.5]) add('family '+value,font('<family val="'+value+'"/>'),false);
  for(const key of ['name','charset','sz']) add('missing '+key,font('<'+key+'/>'),false);
  add('full font',font('<name val="Test"/><charset val="134"/><family val="2"/>'+toggles+
    '<color theme="1"/><sz val="11.5"/><u/><vertAlign val="baseline"/><scheme val="major"/>'));
  for(const flag of Object.keys(fontFlags))for(const value of ['false','true','0','1','wrong'])
    add(flag+' '+value,font('<'+flag+' val="'+value+'"/>'),value!=='wrong');
  for(const type of [...patternNames,'other'])add('pattern '+type,fill('<patternFill patternType="'+type+'"/>'),type!=='other');
  for(const pair of [fg+bg,fg,bg,'',bg+fg,fg+fg,bg+bg])
    add('foreground and background '+pair,fill('<patternFill>'+pair+'</patternFill>'),[fg+bg,fg,bg,''].includes(pair));
  add('font +14',font('<family val="+14"/>'));
  add('font -0',font('<family val="-0"/>'));
  add('font hex size',font('<sz val="0xa"/>'),false);
  add('font on-off',font('<b val="on"/>'),false);
  add('nonempty indexed color','<colors><indexedColors><rgbColor rgb="FF000000"><other/></rgbColor></indexedColors></colors>',false);
  add('gradient',fill('<gradientFill/>'));
  add('mixed fill',fill(pattern+'<gradientFill/>'),false);
  add('nested color',font('<color rgb="FFABCDEF"><color/></color>'),false);
  add('wrong border aliases','<borders><border><left/><right/></border></borders>',true,!strict);
  for(const inner of ['',indexed,recent,indexed+recent,recent+indexed,indexed+indexed,recent+recent,
    '<indexedColors/>','<mruColors/>','<indexedColors><color/></indexedColors>','<mruColors><rgbColor/></mruColors>'])
    add('palette '+inner,'<colors>'+inner+'</colors>',['',indexed,recent,indexed+recent].includes(inner));
  add('missing rgb','<colors><indexedColors><rgbColor/></indexedColors></colors>',false,true,false);
  for(const value of ['FFFFFFFF','00000000','fFAbcDeF','00FFA0','AABBCCDDD','AACCGGFF','00 AB CD EF','']) {
    const valid=/^[a-fA-F0-9]{8}$/u.test(value);
    add('font hex '+value,font('<color rgb="'+value+'"/>'),valid);
    add('palette hex '+value,'<colors><indexedColors><rgbColor rgb="'+value+'"/></indexedColors></colors>',valid);
  }
  for (const flag of ['0','false','1','true','wrong']) {
    add('auto '+flag,font('<color auto="'+flag+'"/>'),['1','true'].includes(flag),flag!=='wrong');
    add('auto RGB '+flag,font('<color auto="'+flag+'" rgb="FFaAbBcC"/>'),['0','false'].includes(flag),flag!=='wrong');
  }
  for (const value of ['-1.1','-1','-.5','0','0.5e0','1','1.1','0xa','wrong'])
    add('tint '+value,font('<color theme="4" tint="'+value+'"/>'),Math.abs(Number(value))<=1,/^-?[.0-9e]+$/u.test(value));
  for (const kind of ['indexed','theme']) for (const v of ['0','4','4294967295','-1','4294967296','1.5'])
    add(kind+' '+v,font('<color '+kind+'="'+v+'"/>'),Number.isInteger(+v) && +v>=0 && +v<=0xFFFFFFFF);

  test(family+' S-P20 S-29 style groups, CT_Color, CT_Font and CT_Fill controls', t=>{
    for(const {label,body,accept} of cases) {
      if (accept) assert.doesNotThrow(()=>parseStyle(body),label);
      else assert.throws(()=>parseStyle(body),undefined,label);
    }
    const allFonts=parseStyle(cases.find(c=>c.label==='full font').body).fonts;
    const first=allFonts[0];
    for(const [flag,name] of Object.entries(fontFlags)) {
      assert.equal(first[name],true);
      assert.equal(parseStyle(font('<'+flag+' val="0"/>')).fonts[0][name],false);
    }
    assert.deepEqual([first.family,first.size,first.charset,first.scheme,first.underline,first.verticalAlignment,first.name],
      [2,11.5,134,'major','single','baseline','Test']);
    for(const [name,values] of Object.entries(options)) for(const v of values)
      assert.equal(parseStyle(font('<'+name+' val="'+v+'"/>')).fonts[0][({u:'underline',vertAlign:'verticalAlignment'})[name]??name],v);
    assert.equal(parseStyle(fill('')).fills[0].pattern,'none');
    assert.equal(parseStyle(fill('<patternFill/>')).fills[0].pattern,'none');
    assert.equal(parseStyle(fill('<gradientFill/>')).fills[0].kind,'gradient');
    const table=parseStyle(colors).colors;
    assert.deepEqual(table.indexed,['00AABBCC','FF102030']);
    assert.equal(color({kind:'indexed',index:0},undefined,table).rgb,'FFAABBCC');
    assert.deepEqual(table.mru,[{kind:'auto'},{kind:'theme',index:4},{kind:'indexed',index:1},{kind:'rgb',rgb:'7FABCDEF'}]);
    t.diagnostic(JSON.stringify({family,total:cases.length,accepted:cases.filter(c=>c.accept).length,
      ecma:cases.filter(c=>c.old).length,iso2026:cases.filter(c=>c.recent).length}));
  });

  const hostControls=[
    ['tab','theme="4" tint="0.5"','theme="4294967296"'],
    ['rich text name','rFont val="Test"','rFont'],
    ['rich text size','sz val="12.5"','sz'],
    ['rich text boolean','<b/>','<b val="yes"/>'],
    ['rich text scheme','scheme val="minor"','scheme val="bad"'],
    ['rich text underline','<u/>','<u val="bad"/>'],
    ['rich text ARGB','FFc8c8c8','FFc8c8'],
    ['rule palette','indexed="1"','indexed="-1"'],
  ].map(([label,from,to])=>[label,grid.replace(from,to),false]);
  test(family+' invalid tab, run and scale properties in CT_Color hosts',()=>{
    for(const [label,bad] of hostControls) {
      assert.notEqual(bad,grid,label);
      assert.throws(()=>validate(entries({...sample,[page]:data(bad)})),undefined,label);
    }
  });
  for(const [folder,edition,key] of [[ecma,'Ecma','old'],[iso,'ISO 2026','recent']])if(folder)
    test(family+' '+edition+' original schema controls for S-P20 S-29',()=>{
      const xsd=resolve(folder,strict?'schema1':'schema4','sml.xsd');
      const input=[...cases.map(c=>[c.label,xml(c.body),c[key]]),['tab, inline run and scale',grid,true],...hostControls];
      const code=`
import sys,json
if sys.argv[2]=='old':
    from lxml import etree
    schema=etree.XMLSchema(etree.parse(sys.argv[1],etree.XMLParser(no_network=True)))
    def errors(data):
        return [] if schema.validate(etree.fromstring(data.encode())) else list(schema.error_log)
else:
    import xmlschema
    schema=xmlschema.XMLSchema10(sys.argv[1],validation='lax',allow='local',use_fallback=False)
    issues=[e.message for e in schema.all_errors]
    assert len(issues)==7 and sum('xml:space' in e for e in issues)==5,issues
    assert all(sum('default value '+repr(v) in e for e in issues)==1 for v in ('true','false')),issues
    assert schema.types['CT_RgbColor'].attributes['rgb'].use=='required'
    assert schema.types['CT_Color'].attributes['auto'].default=='false'
    def errors(data):
        return list(schema.iter_errors(data,use_defaults=False))
for label,data,valid in json.load(sys.stdin):
    issues=errors(data)
    if bool(issues)==valid: raise ValueError((label,issues))
`;
      const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,xsd,key],{input:JSON.stringify(input)});
      assert.equal(result.status,0,String(result.stderr));
    });
}

test('a replacement color cannot inherit a previous theme tint',()=>{
  const session=blank('replace-color.xlsx',opts);
  const apply=color=>session.apply({kind:'sheet.setRangeStyle',sheetId,range:'D4',
    style:{font:{color},fill:{pattern:'darkGrid',foreground:color,background:color}}});
  const verify=doc=>{
    const style=model(doc).cellPresentations.get('D4').resolvedStyle;
    for(const swatch of [style.font.color,style.fill.foreground,style.fill.background]){
      assert.equal(swatch.kind,'rgb');
      assert.equal(swatch.rgb,'FFFF0000');
      assert.equal(swatch.tint,undefined);
    }
  };
  try {
    apply({kind:'theme',index:6,tint:.6});
    apply({kind:'rgb',rgb:'FFFF0000'});
    verify(session);
    const saved=read(session.serialize());
    try {verify(saved)}finally{saved.close()}
  } finally { session.close() }
});
