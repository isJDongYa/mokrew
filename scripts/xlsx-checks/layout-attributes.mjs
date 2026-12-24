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
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('layout-attributes');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures,output=runFiles.reportFile,schema=runFiles.schema;
const sheetId='workbook:sheet:1',sheet='xl/worksheets/sheet1.xml',styles='xl/styles.xml';
const ns='http://schemas.microsoft.com/office/spreadsheetml/',ac=ns+'2009/9/ac',mis=ns+'2018/08/main';
const sha=b=>createHash('sha256').update(b).digest('hex');
const zbytes=z=>Buffer.from(zipSync(z));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const model=s=>s.ast().worksheets.get(sheetId),style=s=>s.ast().textResources.styles;
const api=(s,scope,selector={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...selector}}).xlsx;
const row=(s,fields)=>s.apply({kind:'sheet.setRowProperties',sheetId,row:1,...fields});
const format=(s,fields)=>s.apply({kind:'sheet.setFormatProperties',sheetId,...fields});
const ignored=(s,rule)=>s.apply({kind:'sheet.setIgnoredErrors',sheetId,errors:rule && [rule]});
const setStyle=(s,range,style)=>s.apply({kind:'sheet.setRangeStyle',sheetId,range,style});
const rewrite=(source,key,search,replace)=>{
  const xml=strFromU8(source[key]),updated=xml.replace(search,replace);
  assert.notEqual(updated,xml,String(search));
  return {...source,[key]:strToU8(updated)};
};
const file=fixtures && readdirSync(fixtures).find(f=>f.startsWith('xlsx-131-')&&f.endsWith('.xlsx'));
const bytes=file && readFileSync(join(fixtures,file)),source=bytes&&unzipSync(bytes);
const report={source:file&&{file,sha256:sha(bytes)},outputs:[],negative:[]};
const probes=[];
const code='[$€-de-DE]0.000';
function extended(){
  let z=rewrite(source,styles,'<fonts ',`<numFmts count="1"><numFmt numFmtId="164" formatCode="0" x16r2:formatCode16="${code}"/></numFmts><fonts `);
  z=rewrite(z,styles,'<font>','<font x14ac:knownFonts="false">');
  z=rewrite(z,styles,'<cellXfs count="1">','<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>');
  z=rewrite(z,styles,'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>','<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>');
  z=rewrite(z,styles,'<dxfs count="0"/>','<dxfs count="1"><dxf><numFmt numFmtId="165" formatCode="0.00" x16r2:formatCode16="0.0000"/></dxf></dxfs>');
  z=rewrite(z,sheet,'<c r="B1">','<c r="B1" s="1">');
  z=rewrite(z,sheet,'<c r="C1"><v>2</v>', '<c r="C1"><f>B1/2</f><v>2</v>');
  z=rewrite(z,sheet,'<row r="1"','<row r="1" customHeight="0"');
  z=rewrite(z,sheet,'<sheetFormatPr ','<sheetFormatPr customHeight="0" ');
  z=rewrite(z,sheet,'mc:Ignorable="x14ac ',`xmlns:err="${mis}" xmlns:v="urn:vendor" mc:Ignorable="err v x14ac `);
  return rewrite(z,sheet,'<extLst>', '<ignoredErrors><ignoredError sqref="C1" v:misleadingFormat="opaque" err:misleadingFormat="true"/></ignoredErrors><extLst>');
}

function check(s,{r=1,dy=0.45,base=0.45,declared=false,flag=true,extra=false,rule=true,oldCode=code}={}){
  const data=api(s,'sheet',{sheetId}),line=data.items.find(i=>i.row===r);
  assert.equal(api(s,'overview').knownFonts,true);
  assert.equal(style(s).knownFonts,true);
  assert.equal(line.dyDescent,dy??undefined);
  assert.equal(line.customHeight,dy!==null||declared);
  if(dy!==null)assert.equal(line.declaredCustomHeight,declared);
  assert.equal(data.format.dyDescent,base??undefined);
  assert.equal(data.format.customHeight,base!==null);
  const state={row:r,dyDescent:line.dyDescent??null,customHeight:line.customHeight,
    declared:line.declaredCustomHeight,sheetDyDescent:data.format.dyDescent??null,
    sheetHeightFlag:data.format.customHeight,knownFonts:style(s).knownFonts};
  if(extra){
    const styleSheet=style(s);
    assert.equal(styleSheet.fonts[0].knownFonts,false);
    const base=styleSheet.numberFormatExtensions.get(164);
    assert.deepEqual(base,{formatCode:'0',formatCode16:oldCode});
    assert.equal(styleSheet.numberFormats.get(164),oldCode);
    assert.deepEqual(styleSheet.differentialFormats[0].numberFormat,{id:165,formatCode:'0.00',formatCode16:'0.0000',code:'0.0000'});
    const detail=api(s,'details',{sheetId,cell:'B'+r});
    assert.equal(detail.numberFormat,oldCode);
    const grid=s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:r,rowCount:1,columnStart:2,columnCount:2});
    const display=grid.rows[0].cells.find(c=>c.ref==='B'+r).value;
    if(oldCode===code)assert.equal(display,'€4.000');
    Object.assign(state,{numberFormats:base,differential:styleSheet.differentialFormats[0].numberFormat,
      display,fontKnown:styleSheet.fonts[0].knownFonts,formula:api(s,'cell',{sheetId,cell:'C'+r}).cell.formula.text});
    assert.equal(state.formula,'B'+r+'/2');
    if(rule){
      assert.equal(model(s).ignoredErrors[0].misleadingFormat,flag);
      assert.equal(data.ignoredErrors.items[0].misleadingFormat,flag);
      assert.deepEqual(data.ignoredErrors.items[0].ranges,['C'+r]);
      state.ignore={ranges:data.ignoredErrors.items[0].ranges,misleadingFormat:flag};
    }else assert.equal(model(s).ignoredErrors.length,0);
  }
  return state;
}
function take(z,label,negative){
  for (const p of Object.keys(z).filter(x=>x===styles||/^xl\/worksheets\/sheet\d+\.xml$/u.test(x))){
    if(negative&&negative!==p)continue;
    probes.push({label,path:p,xml:strFromU8(z[p]),negative:!!negative});
  }
}
function roundtrip(s,label,expected,verify){
  const input=check(s,expected);
  for(const mode of ['incremental','full']){
    const {bytes,report:plan}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(plan.unplanned,[]);
    const z=unzipSync(bytes);validate(z);take(z,label+'/'+mode);
    const t=open(label+'.xlsx',bytes);
    try{
      const actual=check(t,expected);
      assert.deepEqual(actual,input);
      verify?.(t,strFromU8(z[sheet]),strFromU8(z[styles]));
      report.outputs.push({label,mode,...actual,styles:sha(z[styles]),sheet:sha(z[sheet])});
    }finally{t.close()}
  }
}
if(file){
  test('S-A003/005 xlsx-131 sheet and row metrics with original font collection',()=>{
    validate(source);take(source,'131');
    const s=open(file,bytes);
    try{
      assert.equal(sha(s.serialize()),sha(bytes));
      report.source.unedited=true;
      report.source.before=check(s);
      assert.equal(row(s,{dyDescent:0.45}).changed,false);
      for(const m of s.ast().worksheets.values()){
        assert.equal(m.format.dyDescent,0.45);
        assert.ok(m.rows.every(row=>row.dyDescent===0.45&&row.customHeight));
      }
      s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:99}});
      roundtrip(s,'unrelated',{},(t,_,raw)=>{
        assert.equal(api(t,'cell',{sheetId,cell:'AZ99'}).cell.value,99);
        assert.equal(raw.replaceAll('\r\n','\n'),strFromU8(source[styles]).replaceAll('\r\n','\n'));
      });
      row(s,{height:30,customHeight:false});
      row(s,{height:45});
      roundtrip(s,'resized',{declared:true},(t,xml)=>{
        assert.equal(model(t).rows[0].height,45);
        assert.match(xml,/<row r="1"[^>]*customHeight="1"/u);
      });
    }finally{s.close()}
  });
  test('S-A003–006 controlled overrides survive style and row insertion, editing and clearing',()=>{
    const z=extended();validate(z);take(z,'derived');
    const packed=zbytes(z),s=open('layout.xlsx',packed);
    try {
      const input={extra:true};
      assert.equal(sha(s.serialize()),sha(packed));
      report.derivedUnedited=true;
      report.before=check(s,input);
      s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:99}});
      roundtrip(s,'derived-unrelated',input,t=>assert.equal(api(t,'cell',{sheetId,cell:'AZ99'}).cell.value,99));
      row(s,{dyDescent:0.75,height:22,customHeight:false});
      format(s,{dyDescent:0,customHeight:false});
      ignored(s,{ranges:['C1'],evalError:true});
      setStyle(s,'B1',{font:{bold:true}});
      setStyle(s,'D1',{numberFormat:'0.00000'});
      const edited={...input,dy:0.75,base:0};
      roundtrip(s,'styled',edited,(t,xml)=>{
        assert.equal(style(t).fonts.length,2);
        assert.equal(api(t,'details',{sheetId,cell:'D1'}).numberFormat,'0.00000');
        assert.equal(model(t).ignoredErrors[0].evalError,true);
        assert.match(xml,/v:misleadingFormat="opaque"/u);
      });
      ignored(s,{ranges:['C1'],misleadingFormat:false});
      assert.ok(s.undo());check(s,edited);assert.ok(s.redo());
      s.apply({kind:'sheet.insertRows',sheetId,beforeRow:1,count:1});
      roundtrip(s,'inserted',{...edited,r:2,flag:false},(t,xml)=>{
        assert.match(xml,/v:misleadingFormat="opaque"/u);
        assert.match(xml,/err:misleadingFormat="0"/u);
      });
      row(s,{row:2,dyDescent:null});
      format(s,{dyDescent:null});
      ignored(s,null);
      roundtrip(s,'cleared',{...input,r:2,base:null,dy:null,rule:false},(_,xml)=>{
        assert.doesNotMatch(xml,/<row r="2"[^>]*dyDescent|<sheetFormatPr[^>]*dyDescent|<ignoredErrors/u);
      });
    }finally{s.close()}
  });
  test('S-A003–006 lexical and namespace isolation, valid alternate prefixes and ST_Xstring',()=>{
    let z=extended();
    z=rewrite(z,styles,/x16r2/gu,'fmt');
    z=rewrite(z,styles,/x14ac/gu,'dec');
    z=rewrite(z,sheet,/x14ac/gu,'desc');
    z=rewrite(z,sheet,'desc:dyDescent="0.45"','desc:dyDescent=" +4.5E-1 "');
    z=rewrite(z,styles,'dec:knownFonts="1"','dec:knownFonts=" true "');
    z=rewrite(z,styles,code,'[$_x20AC_-de-DE,0001]0.000');
    z=rewrite(z,sheet,'err:misleadingFormat="true"','err:misleadingFormat=" false "');
    const s=open('aliases.xlsx',zbytes(z));
    try{
      setStyle(s,'B1',{font:{italic:true}});
      row(s,{dyDescent:0.125});
      roundtrip(s,'aliases',{extra:true,dy:0.125,flag:false,oldCode:'[$€-de-DE,0001]0.000'},(_,xml,style)=>{
        assert.match(xml,/desc:dyDescent="0.125"/u);
        assert.match(style,/fmt:formatCode16="\[\$_x20AC_-de-DE,0001\]0.000"/u);
      });
    }finally{s.close()}
  });
  test('S-A003–006 reject malformed values, wrong hosts and missing MCE only on the selected content',()=>{
    const z=extended();
    const bad=(key,p,from,to,reason,xsd=false,readable=false)=>{
      const m=rewrite(z,p,from,to);
      assert.throws(()=>validate(m),e=>{
        assert.match(e.message,reason);
        report.negative.push({key,reason:e.message});return true;
      });
      if(xsd)take(m,key,p);
      if(readable){
        const t=open('input.xlsx',zbytes(m));
        try{assert.equal(api(t,'cell',{sheetId,cell:'B1'}).cell.value,4)}finally{t.close()}
      }
    };
    for(const x of ['','0x10','INF','1e999']){
      bad('descent-'+x,sheet,'dyDescent="0.45"','dyDescent="'+x+'"',/dyDescent/,x===''||x==='0x10');
    }
    bad('font-collection',styles,'knownFonts="1"','knownFonts="TRUE"',/knownFonts/,true);
    bad('font',styles,'knownFonts="false"','knownFonts="off"',/knownFonts/,true);
    bad('mislead',sheet,'err:misleadingFormat="true"','err:misleadingFormat="2"',/misleadingFormat/,true);
    bad('length',styles,code,'0'.repeat(256),/formatCode16/);
    bad('sections',styles,code,'0;0;0;0;0',/four sections/);
    bad('dy-owner',sheet,'<c r="B1"','<c x14ac:dyDescent="3" r="B1"',/dyDescent.*host/,false,true);
    bad('font-owner',styles,'<fills ','<fills x14ac:knownFonts="1" ',/knownFonts.*host/,false,true);
    bad('code-owner',styles,'<fills ','<fills x16r2:formatCode16="0" ',/formatCode16.*host/,false,true);
    bad('error-owner',sheet,'<c r="B1"','<c err:misleadingFormat="true" r="B1"',/misleadingFormat.*host/,false,true);
    bad('missing-dy-mce',sheet,'err v x14ac ','err v ',/dyDescent.*Ignorable/,false,true);
    bad('missing-font-mce',styles,'x14ac x16r2 ','x16r2 ',/knownFonts.*Ignorable/,false,true);
    const t=open('negative.xlsx',zbytes(z));
    try{
      assert.throws(()=>ignored(t,{ranges:['C1'],misleadingFormat:'false'}),/misleadingFormat/);
      assert.throws(()=>row(t,{dyDescent:NaN}),/dyDescent/);
      assert.throws(()=>format(t,{dyDescent:Infinity}),/dyDescent/);
      check(t,{extra:true});
    }finally{t.close()}
  });
}
test('new attributes update mc:Ignorable and do not use a preoccupied prefix',()=>{
  const original=blank('new.xlsx'),base=unzipSync(original.serialize());original.close();
  const z=rewrite(base,sheet,'<worksheet ',`<worksheet xmlns:x14ac="urn:opaque" xmlns:ac2="${ac}" xmlns:x19="urn:other" `);
  // The row inherits a conflicting prefix from sheetData. Sheet-level
  // dyDescent can still use the root binding.
  const shadowed=rewrite(z,sheet,'<sheetData','<sheetData xmlns:ac2="urn:vendor"');
  const s=open('new.xlsx',zbytes(shadowed));
  try{
    format(s,{dyDescent:0.25});
    row(s,{dyDescent:0});
    ignored(s,{ranges:['C1'],misleadingFormat:true});
    for(const mode of ['incremental','full']){
      const {bytes}=s.compile({mode}),out=unzipSync(bytes);validate(out);take(out,'new/'+mode);
      const t=open('new.xlsx',bytes);
      try{
        const xml=strFromU8(out[sheet]);
        assert.deepEqual(new Set(xml.match(/mc:Ignorable="([^"]+)"/u)[1].split(' ')),new Set(['ac2','x14ac2','x192']));
        assert.match(xml,/x14ac2:dyDescent="0"/u);
        assert.equal(model(t).format.dyDescent,0.25);
        assert.equal(model(t).rows[0].dyDescent,0);
        assert.equal(model(t).rows[0].customHeight,true);
        assert.equal(model(t).ignoredErrors[0].misleadingFormat,true);
        report.outputs.push({label:'new',mode,sheet:sha(out[sheet]),dyDescent:0,misleadingFormat:true});
      }finally{t.close()}
    }
  }finally{s.close()}
});
if(schema)test('MS-XLSX §§5.5, 5.11, 5.24 attributes and complete legacy SpreadsheetML hosts',()=>{
  assert.ok(file,'XLSX fixture 131 required for full schema verification');
  const py=String.raw`
from pathlib import Path
from lxml import etree as et
from collections import Counter
import hashlib,sys,json,re,zipfile
root=Path(sys.argv[1])
doc=(root/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
text=doc.decode()
sml=et.XMLSchema(et.parse(str(root/'schema4/sml.xsd')))
xs='{http://www.w3.org/2001/XMLSchema}'
xmlns='http://schemas.microsoft.com/office/spreadsheetml/'
mc='http://schemas.openxmlformats.org/markup-compatibility/2006'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
parser=et.XMLParser(resolve_entities=False,no_network=True)
targets={}
# Global declarations need a temporary attribute-bearing element for standalone validation.
for suffix in ['2009/9/ac','2015/02/main','2018/08/main']:
 uri=xmlns+suffix
 raw=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',text,re.S).group()
 source=et.fromstring(raw.encode(),parser)
 for decl in source.findall(xs+'attribute'):
  name=decl.get('name')
  qname='{'+uri+'}'+name
  check=et.Element(xs+'schema',nsmap={'xsd':xs[1:-1],'a':uri},targetNamespace=uri)
  if decl.get('type')=='x:ST_Xstring':
   # The distributed ISO XSD declares ST_Xstring in the shared namespace.
   common=et.parse(str(root/'schema4/shared-commonSimpleTypes.xsd')).getroot()
   check.append(common.find(xs+'simpleType[@name="ST_Xstring"]'))
   decl.set('type','a:ST_Xstring')
  check.append(decl)
  e=et.SubElement(check,xs+'element',name='probe')
  et.SubElement(et.SubElement(e,xs+'complexType'),xs+'attribute',ref='a:'+name,use='required')
  targets[qname]=et.XMLSchema(check)
assert len(targets)==4
good,bad,parts,inventory=Counter(),Counter(),Counter(),{}
allowed={'dyDescent':['row','sheetFormatPr'],'knownFonts':['font','fonts'],'formatCode16':['numFmt'],'misleadingFormat':['ignoredError']}
def attrs(raw):
 for e in raw.iter():
  for k,v in e.attrib.items():
   if k in targets:yield e,k,v
n,skip=0,0
for f in sorted(Path(sys.argv[2]).iterdir()):
 if f.suffix.lower() not in ['.xlsm','.xlsx']:continue
 if not zipfile.is_zipfile(f):skip+=1;continue
 n+=1
 with zipfile.ZipFile(f) as z:
  for path in z.namelist():
   if not path.endswith('.xml'):continue
   data=z.read(path)
   if not any(et.QName(q).localname.encode() in data for q in targets):continue
   for e,q,v in attrs(et.fromstring(data,parser)):
    key=et.QName(e).localname+'@'+et.QName(q).localname+'='+v
    inventory.setdefault(f.name,{}).setdefault(path,Counter())[key]+=1
for entry in json.load(sys.stdin):
 tree=et.fromstring(entry['xml'].encode(),parser)
 negatives=0
 for e,q,v in attrs(tree):
  local=et.QName(q).localname
  assert et.QName(e).namespace==x and et.QName(e).localname in allowed[local]
  probe=et.Element('{'+et.QName(q).namespace+'}probe')
  probe.set(q,v)
  if not targets[q].validate(probe):
   bad[local]+=1
   negatives+=1
  elif not entry['negative']:good[local]+=1
 assert bool(negatives)==entry['negative'],entry['label']
 if entry['negative']:continue
 # Legacy view: remove MC attributes and attributes declared ignorable on these samples.
 for element in reversed(list(tree.iter())):
  skipns={mc}
  for p in [element,*element.iterancestors()]:
   skipns.update(p.nsmap[k] for k in p.get('{'+mc+'}Ignorable','').split())
  for q in list(element.attrib):
   if et.QName(q).namespace in skipns:del element.attrib[q]
 sml.assertValid(tree)
 parts[et.QName(tree).localname]+=1
assert len(good)==4 and sum(bad.values())==5
print(json.dumps(dict(standard=hashlib.sha256(doc).hexdigest(),packages=n,nonZip=skip,originals=inventory,positive=good,negative=bad,parts=parts)))
`;
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',py,schema,fixtures],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  report.schema=JSON.parse(result.stdout);
});
after(()=>{if(output){
  assert.ok(file&&report.schema&&report.outputs.length===16,'full report requires fixtures, schema, and all dual-mode outputs');
  writeFileSync(output,JSON.stringify(report,null,2)+'\n');
}});
