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
import {batch,formula,set} from '../xlsx-function-roundtrip.mjs';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('calculation-extensions');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');

const root=runFiles.fixtures,output=runFiles.reportFile;
const sheetId='workbook:sheet:1',catalog=s=>s.ast().worksheets.get(sheetId);
const {parseXlsxDynamicArrayMetadata}=await xlsxPart('spreadsheet/formulaMetadata.js');
const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const book='xl/workbook.xml',part='xl/worksheets/sheet1.xml';
const guid='{ABCDEFBC-8555-4FFD-9CAC-644853637B57}';
const read=(s,scope='overview',extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const view=(s,showDataTypeIcons)=>s.apply({kind:'sheet.setViewState',sheetId,workbookViewId:0,showDataTypeIcons});
const custom=(s,showDataTypeIcons)=>s.apply({kind:'sheet.setCustomViews',sheetId,views:[{guid,showDataTypeIcons}]});
const sha=b=>createHash('sha256').update(b).digest('hex');
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const pack=z=>Buffer.from(zipSync(z));
const report={originals:[],edits:[],rejections:[]},checks=[];
const check=(z,p,valid=true)=>checks.push([strFromU8(z[p]),valid]);
const fixture=n=>readFileSync(join(root,readdirSync(root).find(f=>f.startsWith('xlsx-'+n+'-')&&f.endsWith('.xlsx'))));
const meta=z=>Object.keys(z).find(p=>/^xl\/metadata(?:\d*|\/formulas)\.xml$/i.test(p));
function change(z,p,from,to){
  const old=strFromU8(z[p]),xml=old.replace(from,to);
  assert.notEqual(old,xml,String(from));
  return {...z,[p]:strToU8(xml)};
}
function modes(s,verify){
  for(const mode of ['incremental','full']){
    const {bytes,report:plan}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(plan.unplanned,[]);
    const z=unzipSync(bytes);validate(z);
    const t=open('again.xlsx',bytes);
    try {verify(t,z,mode);} finally{t.close();}
  }
}
function reject(z,key,reason,xsd){
  assert.throws(()=>validate(z),e=>{
    assert.match(e.message,reason);
    report.rejections.push({key,reason:e.message});
    return true;
  });
  if(xsd)check(z,xsd,false);
}
function probe(s) {
  s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ999',content:{kind:'number',value:18}});
  assert.equal(read(s,'cell',{sheetId,cell:'AZ999'}).cell.value,18);
}
if(root){
  test('S-G082 preserves authored spellings, order, additional feature names and isolated foreign content',()=>{
    const b=fixture(131),z=unzipSync(b),expected=['microsoft.com:RD','microsoft.com:FV','microsoft.com:LET_WF'];
    report.originals.push({number:131,sha256:sha(b),path:book,expected});
    const end='</xcalcf:calcFeatures>';
    for(const extra of [false,true]){
      const features=extra?[...expected,'Microsoft.com:LET_WF','microsoft.com:Single','vendor:Other & More']:expected;
      const input=extra?change(z,book,end,'<xcalcf:feature name="Microsoft.com:LET_WF"/><xcalcf:feature name="microsoft.com:Single"/><xcalcf:feature name="vendor:Other &amp; More"/>'+end):z;
      check(input,book);
      const s=open('features.xlsx',extra?pack(input):b);
      const verify=t=>{
        assert.deepEqual(t.ast().workbook.calculationFeatures,features);
        assert.deepEqual(read(t).calculationFeatures.items.map(x=>x.name),features);
        assert.deepEqual(read(t,'overview',{offset:1,limit:1}).calculationFeatures.items.map(x=>x.name),['microsoft.com:FV']);
      };
      try{verify(s);probe(s);modes(s,(t,out,mode)=>{verify(t);check(out,book);report.edits.push({number:131,mode,features});});}
      finally{s.close();}
    }
    for(const [a,b,schema] of [
      [/<xcalcf:feature [^>]+\/>/g,'',true],['name="microsoft.com:RD"','',true],['<xcalcf:feature ','<xcalcf:extra ',true],
      ['<xcalcf:calcFeatures>','<xcalcf:calcFeatures bad="1">',true],['{B58B0392','{00000000',false],
      [end,end+'<xcalcf:calcFeatures><xcalcf:feature name="vendor:Another"/></xcalcf:calcFeatures>',false],
    ]) reject(change(z,book,a,b),String(a),/calcFeatures/,schema?book:null);
  });
  for(const n of [15,17,18,21,26,69,76,129,130])test('S-G087 metadata and edited package '+n,()=>{
    const b=fixture(n),z=unzipSync(b),path=meta(z);
    const records=obj=>Array.from(parseXlsxDynamicArrayMetadata(new Map(Object.entries(obj)),path,main).values());
    const expected=records(z);assert.ok(expected.length);check(z,path);
    report.originals.push({number:n,sha256:sha(b),path,records:expected.length});
    const s=open('dynamic.xlsx',b);
    try {probe(s);modes(s,(t,out,mode)=>{
      assert.equal(read(t,'cell',{sheetId,cell:'AZ999'}).cell.value,18);
      const actual=records(out);
      assert.deepEqual(actual.map(v=>({...v,sourceUri:v.sourceUri.toUpperCase()})),expected.map(v=>({...v,sourceUri:v.sourceUri.toUpperCase()})));
      check(out,path);report.edits.push({number:n,mode,path,records:actual.length});
    });} finally{s.close();}
  });
  test('S-G087 optional flags, nonzero collapsed, future extensions, bad namespaces and duplicates',()=>{
    const z=unzipSync(fixture(15)),p=meta(z),start='fDynamic="1" fCollapsed="0"';
    for(const [replace,count] of [['',0],['fDynamic=" false "',0],['fDynamic=" true " fCollapsed="false"',1]]){
      const out=change(z,p,start,replace);check(out,p);
      assert.equal(parseXlsxDynamicArrayMetadata(new Map(Object.entries(out)),p,main).size,count);
    }
    const close=/\s*\/><\/x:ext>/,tail='</xda:dynamicArrayProperties></x:ext>';
    const extensions='<xda:extLst><x:ext uri="local"><v:custom xmlns:v="urn:vendor">safe</v:custom></x:ext></xda:extLst>';
    const input=change(z,p,close,'>'+extensions+tail);
    check(input,p);
    const s=open('future.xlsx',pack(input));
    try{probe(s);modes(s,(_,out)=>{check(out,p);assert.match(strFromU8(out[p]),/safe/);});}finally{s.close();}
    for(const [a,b,schema] of [[start,'fCollapsed="true"',false],[start,'fDynamic="TRUE"',true],[start,'fCollapsed="2"',true],
      [start,'notDynamic="0"',true],[close,'><xda:bad/>'+tail,true],[close,'>'+extensions+extensions+tail,true],
      [close,'><xda:extLst bad="1">BAD</xda:extLst>'+tail,true],
      [close,'><xda:extLst><x:ext uri="vendor"/></xda:extLst>'+tail,true],
      [close,'><xda:extLst><x:ext><x:ext/><x:ext/></x:ext></xda:extLst>'+tail,true],
      ['</x:extLst>','<x:ext uri="bogus"><d:dynamicArrayProperties xmlns:d="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" fCollapsed="true"/></x:ext></x:extLst>',false],
      ['bdbb8cdc','00000000',false]])reject(change(z,p,a,b),String(b),/fDynamic|fCollapsed|XLDAPR/,schema?p:null);
  });
}

test('An active dynamic-array record without an anchor formula is readable as evidence only',()=>{
  const original=blank('anchor.xlsx');
  let z;
  try {
    batch(original,set('A1',5),{...set('B1',null),formula:{kind:'dynamicArray',text:'_xlfn.SEQUENCE(2,1,11)',range:'B1:B2'}},
      formula('C1','B1+1'),formula('C2','IFERROR(B1,9)'),formula('C3','SUM(B1:B2)'),formula('D1','IF(FALSE,B1,3)'));
    z=unzipSync(original.serialize());
  } finally { original.close(); }
  validate(z);
  const lost=change(z,part,/<f t="array"[^>]*>_xlfn\.SEQUENCE\(2,1,11\)<\/f>/,'');
  const failure={code:'XLSX_MISSING_ARRAY_FORMULA'};
  for (const cached of [true,false]) {
    const parts=cached?lost:change(lost,part,'<v>11</v>','');
    reject(parts,'missing-array-'+cached,/dynamic-array metadata on B1 requires an array formula/);
    const input=pack(parts);
    const s=open('anchor.xlsx',input,{preview:true,paged:true,calculateOnOpen:true});
    try {
      const before=s.state(),get=cell=>read(s,'cell',{sheetId,cell}).cell;
      assert.equal(read(s).readOnly,true);
      assert.equal(read(s,'diagnostics',{sheetId}).items.find(item=>item.code===failure.code)?.cell,'B1');
      assert.equal(get('A1').value,5);
      assert.equal(get('B2').value,12);
      assert.equal(get('D1').value,3);
      assert.equal(get('D1').calculationIssue,undefined);
      const anchor=get('B1');
      assert.equal(anchor.value,cached?11:null);
      assert.equal(anchor.valueKind,cached?'number':'unavailable');
      assert.equal(anchor.formula,undefined);
      assert.equal(anchor.calculationIssue.state,cached?'cached':'pending');
      assert.equal(anchor.resultSource,cached?'part-cache':'missing');
      for(const [cell,value] of [['C1',12],['C2',11],['C3',23]]) {
        const c=get(cell);
        assert.equal(c.value,value);
        assert.equal(c.calculationIssue.state,'cached');
        assert.equal(c.calculationIssue.source,'Sheet1!B1');
      }
      const area={rowStart:1,rowCount:3,columnStart:1,columnCount:4};
      const page=s.readWorkbookPage({sheetId,...area}).rows[0].cells;
      assert.deepEqual(page[1].calculationIssue,anchor.calculationIssue);
      assert.equal(page[2].calculationIssue.source,'Sheet1!B1');
      const grid=s.readWorkbookView({view:'grid',sheet:sheetId,...area}).rows[0].cells;
      assert.equal(grid[1].occupied,true);
      assert.deepEqual(grid[1].calculationIssue,anchor.calculationIssue);
      assert.equal(grid[2].calculationIssue.source,'Sheet1!B1');
      assert.match(s.readWorkbookView({view:'selection-reference',sheet:sheetId,ranges:['B1:C1'],materialize:true}).text,/缺少动态数组公式 Sheet1!B1/);
      const status=read(s,'availability',{sheetId,commandKind:'sheet.setCell',parameters:{cell:'A1',value:1}});
      assert.equal(status.status,'protected');
      assert.equal(status.code,failure.code);
      assert.match(status.reason,/Sheet1!B1/);
      assert.equal(get('A1').availability,'protected');
      assert.throws(()=>s.assertEditable(),failure);
      assert.throws(()=>s.prepare(set('A1',7)),failure);
      assert.throws(()=>s.apply(set('B1',7)),failure);
      assert.throws(()=>batch(s,set('A1',8),set('B1',9)),failure);
      assert.throws(()=>s.apply({kind:'workbook.recalculate'}),failure);
      assert.throws(()=>s.compile({mode:'full'}),failure);
      assert.deepEqual(s.state(),before);
      assert.equal(sha(s.serializeForSave()),sha(input));
      assert.equal(sha(s.compile({mode:'incremental'}).bytes),sha(input));
    } finally { s.close(); }
  }
  const inactive=change(lost,meta(lost),'fDynamic="1"','fDynamic="0"');
  for(const valid of [z,inactive]){
    const s=open('writable.xlsx',pack(valid));
    try {s.assertEditable();probe(s);validate(unzipSync(s.serialize()));} finally {s.close();}
  }
  reject(change(lost,part,'cm="1"','cm="999"'),'invalid-index',/metadata/i);
  reject(change(lost,part,'<v>11</v>','<f>11</f><v>11</v>'),'wrong-formula',/dynamic-array/i);
});

if(root)test('S-G087 a nested foreign copy does not activate an inactive record or receive new anchors',()=>{
  const z=unzipSync(fixture(15)),p=meta(z);
  const inner='<xda:extLst><x:ext><v:wrap xmlns:v="urn:vendor"><xda:dynamicArrayProperties fDynamic="1"/></v:wrap></x:ext></xda:extLst>';
  const inactive=change(z,p,'fDynamic="1"','fDynamic="0"');
  const input=change(inactive,p,/\s*\/><\/x:ext>/,'>'+inner+'</xda:dynamicArrayProperties></x:ext>');
  check(input,p);
  const s=open('nested.xlsx',pack(input));
  try {
    s.apply({kind:'sheet.setCell',sheet:sheetId,cell:'AZ2',value:null,
      formula:{kind:'dynamicArray',text:'_xlfn.SEQUENCE(2,1,1)',range:'AZ2:AZ3'}});
    modes(s,(t,out)=>{
      const a=read(t,'cell',{sheetId,cell:'AZ2'}).cell;
      assert.ok(a.formula, JSON.stringify(a));assert.equal(a.formula.kind,'dynamicArray');assert.equal(a.formula.dynamicMetadata.futureMetadataIndex,1);
      assert.equal(read(t,'cell',{sheetId,cell:'AZ3'}).cell.value,2);
      assert.match(strFromU8(out[p]),/urn:vendor/);check(out,p);
    });
  }finally{s.close();}
});

function withIcons(){
  const s=blank('icons.xlsx');
  s.apply({kind:'sheet.setRichValue',sheetId,cell:'D2',richValue:{type:'Site',
    entries:[{key:'_DisplayString',valueType:'string',value:'North'},{key:'_Icon',valueType:'string',value:'City'}],
    fallback:{type:'string',value:'North'}}});
  s.apply({kind:'workbook.upsertCustomView',name:'Icons',activeSheet:0,guid});
  custom(s,true);view(s,false);return s;
}
function verifyIcons(s,normal,saved){
  const info=read(s,'sheet',{sheetId});
  assert.equal(info.views.items[0].showDataTypeIcons,normal);
  assert.equal(info.customViews.items[0].guid,guid);
  assert.equal(info.customViews.items[0].showDataTypeIcons,saved);
  const grid=s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:1,rowCount:4,columnStart:1,columnCount:5});
  const cell=grid.rows.find(r=>r.index===2).cells.find(c=>c.ref==='D2');
  assert.equal(cell.value,'North');assert.equal(cell.textKind,'text');
  assert.deepEqual(cell.dataType.icon,{kind:'named',value:'City',visible:normal});
  const workbench=s.readWorkbookView({view:'workbench'}).workbook.sheets[0];
  assert.equal(workbench.hasDataTypeIcons,true);
  assert.equal(workbench.customViews[0].showDataTypeIcons,saved);
}
test('S-G108/109 normal and custom view switches are independent and undoable',()=>{
  const s=withIcons();
  try{
    verifyIcons(s,false,true);
    const verify=(normal,saved)=>modes(s,(t,z,mode)=>{
      verifyIcons(t,normal,saved);check(z,part);
      report.edits.push({normal,saved,mode});
    });
    verify(false,true);view(s,true);verifyIcons(s,true,true);assert.ok(s.undo());verifyIcons(s,false,true);
    view(s,true);custom(s,false);verify(true,false);
    assert.throws(()=>custom(s,'false'),/boolean/);verifyIcons(s,true,false);
    assert.ok(s.undo());verifyIcons(s,true,true);
  }finally{s.close();}
});
test('S-G108/109 URI preservation, independent defaults, malformed declarations and vendor wrappers',()=>{
  const s=withIcons();const z=unzipSync(s.serialize());s.close();
  const f='visible="0"',c='visible="1"';
  const altered=change(change(z,part,f,''),part,c,'visible="false"');
  const customName='showDataTypeIconsCustomSheetView';
  const sibling=change(altered,part,'</extLst>',
    '<ext uri="urn:v"><v:child xmlns:v="urn:opaque"><v:showDataTypeIcons/><sdti:showDataTypeIcons xmlns:sdti="http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons" visible="0"/></v:child></ext></extLst>');
  const fixture=change(sibling,part,'uri="http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons"','uri="urn:preserve"');
  const t=open('test.xlsx',pack(fixture));
  try{
    verifyIcons(t,true,false);view(t,false);custom(t,true);
    modes(t,(r,out)=>{
      verifyIcons(r,false,true);check(out,part);
      assert.match(strFromU8(out[part]),/urn:preserve/);assert.match(strFromU8(out[part]),/urn:opaque/);
    });
  }finally{t.close();}
  const bare=change(z,part,/ uri="http:\/\/schemas.microsoft.com\/office\/spreadsheetml\/2023\/showDataTypeIcons"/g,'');
  validate(bare);
  const r=open('no-uri.xlsx',pack(bare));
  try {verifyIcons(r,false,true);view(r,true);custom(r,false);modes(r,(t,out)=>{verifyIcons(t,true,false);check(out,part);});}
  finally {r.close();}
  for (const [a,b,schema] of [[f,'visible="yes"',true],[c,'visible="TRUE"',true],[f,'extra="0"',true],
    [customName,'showDataTypeIcons',false],['sdti:showDataTypeIcons ','sdti:'+customName+' ',false],
    [/<sdti:showDataTypeIcons [^>]+\/>/,'$&$&',false],
    [/<sdti:showDataTypeIconsCustomSheetView [^>]+\/>/,'$&$&',false]])reject(change(z,part,a,b),String(a),/showDataTypeIcons/,schema?part:null);
});
test('S-G109 inherited container and view namespaces survive replacement and append',()=>{
  const s=withIcons();const z=unzipSync(s.serialize());s.close();
  const local='xmlns:sdti="http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons"';
  const input=change(change(change(change(z,part,'<sdti:showDataTypeIconsCustomSheetView '+local,'<sdti:showDataTypeIconsCustomSheetView'),
    part,'<customSheetViews>','<customSheetViews xmlns:sdti="urn:shadowed" xmlns:vendor="urn:local">'),
    part,'<customSheetView guid','<customSheetView '+local+' guid'),part,'</extLst></customSheetView>',
    '<ext uri="test"><vendor:opaque/></ext></extLst></customSheetView>');
  validate(input);
  const t=open('inherited.xlsx',pack(input));
  try{
    const next='{11CDEFBC-8555-4FFD-9CAC-644853637B57}';
    t.apply({kind:'workbook.upsertCustomView',name:'Second',activeSheet:0,guid:next});
    t.apply({kind:'sheet.setCustomViews',sheetId,append:true,views:[{guid:next,showDataTypeIcons:false}]});
    modes(t,(r,out)=>{verifyIcons(r,false,true);check(out,part);});
    custom(t,false);modes(t,(r,out)=>{
      verifyIcons(r,false,false);check(out,part);
      assert.match(strFromU8(out[part]),/urn:local/);assert.match(strFromU8(out[part]),/vendor:opaque/);
    });
  }finally{t.close();}
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});

test('MS-XLSX §§5.22, 5.25, 5.43 independent positive and negative schema probes',()=>{
  const code=String.raw`
from pathlib import Path
from lxml import etree as et
import sys,re,hashlib,json
base=Path(sys.argv[1])
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '', doc.decode(),flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ns='http://www.w3.org/2001/XMLSchema'
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for node in et.parse(str(base/'schema4'/'sml.xsd')).getroot():
 if node.get('name') in ['CT_Extension','CT_ExtensionList','EG_ExtensionList']:legacy.append(node)
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url!='xlbasictypes.xsd':raise ValueError(url)
  return self.resolve_string(et.tostring(legacy),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
schemas={}
hits={}
for suffix in ['2018/calcfeatures','2017/dynamicarray','2023/showDataTypeIcons']:
 uri='http://schemas.microsoft.com/office/spreadsheetml/'+suffix
 schema=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 raw=et.fromstring(schema.encode(),parser)
 check=et.XMLSchema(raw)
 for decl in raw.findall('{'+ns+'}element'):
  schemas['{'+uri+'}'+decl.get('name')]=check
for xml,expected in json.load(sys.stdin):
 elements=[el for el in et.fromstring(xml.encode(),parser).iter() if el.tag in schemas]
 assert elements
 results=[schemas[el.tag].validate(el) for el in elements]
 assert all(results)==expected,(results,expected,[et.tostring(e) for e in elements])
 for el,ok in zip(elements,results):
  counts=hits.setdefault(et.QName(el).localname,{'valid':0,'invalid':0})
  counts['valid' if ok else 'invalid']+=1
print(json.dumps({'sourceSha256':hashlib.sha256(doc).hexdigest(),'elements':hits}))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],{input:JSON.stringify(checks),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
});
