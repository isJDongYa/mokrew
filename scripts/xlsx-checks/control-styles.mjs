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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('control-styles');
const root=runFiles.fixtures,output=runFiles.reportFile;
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const file='xlsx-131-excel-authored-sparklines.xlsx',part='xl/styles.xml',sheetId='workbook:sheet:1';
const bytes=readFileSync(join(root,file)),source=unzipSync(bytes),xml=strFromU8(source[part]);
const sha=b=>createHash('sha256').update(b).digest('hex');
const summary={source:file,sha256:sha(bytes),edits:[],rejections:[]},checks=[];
const withStyle=s=>({...source,[part]:strToU8(s)});
const pack=s=>Buffer.from(zipSync(withStyle(s)));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const families=[
  ['x14','slicer','2009/9','{46F421CA-312F-682F-3DD2-61675219B42D}','SlicerStyleLight1','selectedItemWithData','FFFF0000'],
  ['x15','timeline','2010/11','{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}','TimeSlicerStyleLight1','selectedTimeBlock','FF0000FF']
];
function replace(s,a,b){
  const changed=s.replace(a,b); assert.notEqual(changed,s,String(a));return changed;
}
const base=families.map(([,kind])=>'<tableStyle name="'+kind+'Test" table="0" pivot="0" count="0"/>').join('');
let combined=replace(xml,/<tableStyles count="0"([^>]*)\/>/,'<tableStyles count="2"$1>'+base+'</tableStyles>');
for(const [prefix,kind,ns,id,def,type,rgb] of families){
  const tag=prefix+':'+kind+'Style';
  const group='<'+tag+' name="'+kind+'Test"><'+tag+'Elements><'+tag+'Element type="'+type+'" dxfId="0"/></'+tag+'Elements></'+tag+'>';
  combined=replace(combined,def+'"/>',def+'">'+group+'</'+tag+'s>');
  const ext='<ext uri="'+id+'" xmlns:'+prefix+'="http://schemas.microsoft.com/office/spreadsheetml/'+ns+'/main">'+
    '<'+prefix+':dxfs count="1"><dxf><font><color rgb="'+rgb+'"/></font></dxf></'+prefix+':dxfs></ext>';
  combined=replace(combined,'</extLst></styleSheet>',ext+'</extLst></styleSheet>');
}
function verify(s,custom,omitIds){
  const groups=s.ast().textResources.styles.controlStyles;
  const rows=read(s,{scope:'extensions',limit:100}).items.filter(r=>r.kind.startsWith('control-'));
  assert.equal(groups.length,2);
  assert.equal(rows.length,custom?6:2);
  assert.deepEqual(rows,rows.map((_,offset)=>read(s,{scope:'extensions',offset,limit:1}).items[0]));
  for(const [i,[,kind,,,def,type,rgb]] of families.entries()){
    const g=groups[i],records=rows.filter(r=>r.family===kind);
    assert.equal(g.kind,kind);
    assert.equal(g.defaultStyle,def);
    assert.equal(records[0].defaultStyle,def);
    assert.ok(records.every(r=>r.partPath===part && r.readOnly));
    assert.equal(g.styles.length,Number(custom));
    assert.equal(g.differentialFormats.length,Number(custom));
    if(custom){
      const style={name:kind+'Test',elements:[omitIds?{type}:{type,dxfId:0}]};
      assert.deepEqual(g.styles,[style]);
      assert.deepEqual(records[1].elements,style.elements);
      assert.equal(records[2].index,0);
      assert.deepEqual(records[2].font,g.differentialFormats[0].font);
      assert.ok(JSON.stringify(records[2].font).includes(rgb.slice(2)),JSON.stringify(records[2]));
    }
  }
}
for(const [label,src,custom,omitIds] of [
  ['original',bytes,false,false],
  ['two-dxf-zeros',pack(combined),true,false],
  ['optional-dxfId',pack(combined.replaceAll(' dxfId="0"','')),true,true],
])test(label+' / AST and agent pagination, both save modes',()=>{
  const s=open(file,src,{preview:false});
  try{
    verify(s,custom,omitIds);
    const initial=strFromU8(unzipSync(src)[part]);
    checks.push([initial,true]);
    const ext=initial.slice(initial.indexOf('<extLst>'));
    s.apply({kind:'sheet.setCell',sheet:sheetId,cell:'AZ99',value:37});
    s.apply({kind:'sheet.setRangeStyle',sheetId,range:'AZ99',style:{font:{bold:true}}});
    for(const mode of ['incremental','full']){
      const {bytes:out,report}=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
      const saved=unzipSync(out),style=strFromU8(saved[part]);validate(saved);
      assert.notEqual(initial,style);
      assert.ok(style.endsWith(ext));
      checks.push([style,true]);
      const t=open(file,out,{preview:false});
      try{
        verify(t,custom,omitIds);
        assert.equal(read(t,{scope:'cell',sheetId,cell:'AZ99'}).cell.value,37);
        assert.ok(t.ast().worksheets.get(sheetId).cellPresentations.get('AZ99').resolvedStyle.font.bold);
        summary.edits.push({label,mode,extensionSha256:sha(ext),styleSha256:sha(style)});
      }finally{t.close();}
    }
  }finally{s.close();}
});

for(const [prefix,kind,,id,def,type] of families)test(kind+' / structure, unique names, enum, bounds and selection of format table',()=>{
  const tag=prefix+':'+kind+'Style',element='<'+tag+'Element type="'+type+'" dxfId="0"/>';
  const bad=(label,from,to,reason,xsd=false)=>{
    const changed=replace(combined,from,to);
    assert.throws(()=>validate(withStyle(changed)),e=>{
      assert.match(e.message,reason);
      summary.rejections.push({kind,label,reason:e.message});
      return true;
    });
    if(xsd)checks.push([changed,false]);
  };
  bad('URI',id,'{BAD}',/extension or URI/);
  bad('count',prefix+':dxfs count="1"',prefix+':dxfs count="2"',/dxfs count/);
  bad('negative count',prefix+':dxfs count="1"',prefix+':dxfs count="-1"',/dxfs count/,true);
  bad('missing default',new RegExp(' default[^ =]+="'+def+'"'),'',/length/,true);
  bad('length',def,'A'.repeat(256),/length/);
  bad('missing base',tag+' name="'+kind+'Test"',tag+' name="Other"',/incompatible/);
  bad('used by table',kind+'Test" table="0"',kind+'Test" table="1"',/incompatible/);
  bad('name', '</'+tag+'s>', '<'+tag+' name="'+kind+'Test"/></'+tag+'s>',/duplicate/);
  bad('type',element,element.replace(type,'other'),/Element type/,true);
  bad('duplicate type',element,element+element,/Element type/);
  bad('empty group',element,'',/empty/,true);
  bad('dxfId',element,element.replace('"0"','"1"'),/out of bounds/);
  bad('dxfId -1',element,element.replace('"0"','"-1"'),/dxfId/,true);
  const start='<'+prefix+':dxfs count="1"><dxf>';
  bad('dxf sequence',start,start+'<fill/>',/dxf child/,true);
  bad('dxf duplicate',start,start+'<font/>',/dxf child/,true);
  bad('dxf unexpected',start,start+'<bogus/>',/dxf child/,true);
  bad('wrong namespace','<'+prefix+':dxfs count="1"><dxf>','<'+prefix+':dxfs count="1"><dxf xmlns="urn:wrong">',/expected dxf/,true);
  const without=replace(combined,new RegExp('<ext uri="\\'+id.replace('}','\\}')+'".*?</ext>'),'');
  assert.throws(()=>validate(withStyle(without)),/out of bounds/);
  summary.rejections.push({kind,label:'do not borrow dxfId 0 from the other family'});
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(summary,null,2)+'\n');});

test('Independent schema probes for x14 and x15 styles and dxfs',()=>{
  const code=String.raw`
from pathlib import Path
from lxml import etree as et
import sys,re,hashlib,json
base=Path(sys.argv[1]).resolve()
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',doc.decode(),flags=re.S)
main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ns='http://www.w3.org/2001/XMLSchema'
parser=et.XMLParser(resolve_entities=False,no_network=True)
sml=base/'schema4'/'sml.xsd'
schemas={}
for family,suffix in [('Slicer','2009/9'),('Timeline','2010/11')]:
 uri='http://schemas.microsoft.com/office/spreadsheetml/'+suffix+'/main'
 schema=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 tree=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:uri,'x':main},targetNamespace=uri,elementFormDefault='qualified')
 et.SubElement(tree,'{'+ns+'}import',namespace=main,schemaLocation=sml.as_uri())
 for name in [family.lower()+'Styles','dxfs']:
  tree.append(et.fromstring(('<xsd:element xmlns:xsd="'+ns+'" '+re.search(r'<xsd:element (name="'+name+r'" type="[^"]+"/>)',schema).group(1)).encode(),parser))
 for tag,key in [('complexType','CT_'+family+'Style'+suffix) for suffix in ['','s','Element','Elements']]+[('simpleType','ST_'+family+'StyleType')]:
  raw=re.search(r'<xsd:'+tag+r' name="'+key+r'">.*?</xsd:'+tag+r'>',schema,re.S).group()
  tree.append(et.fromstring(raw.replace('<xsd:'+tag,'<xsd:'+tag+' xmlns:xsd="'+ns+'"',1).encode(),parser))
 schemas[uri]=(family,et.XMLSchema(et.fromstring(et.tostring(tree),parser)))
tally={}
for xml,valid in json.load(sys.stdin):
 root=et.fromstring(xml.encode(),parser)
 result=[]
 for node in root.findall('{'+main+'}extLst/{'+main+'}ext/*'):
  key=et.QName(node)
  if key.namespace not in schemas or key.localname not in ('slicerStyles','timelineStyles','dxfs'):continue
  family,validator=schemas[key.namespace]
  ok=validator.validate(node)
  if valid and not ok:raise ValueError(str(validator.error_log))
  result.append(ok)
  stats=tally.setdefault(family+'.'+key.localname,{'valid':0,'invalid':0})
  stats['valid' if ok else 'invalid']+=1
 assert len(result) in (2,4) and all(result)==valid and result.count(False)==int(not valid),result
print(json.dumps({'sourceSha256':hashlib.sha256(doc).hexdigest(),'smlSha256':hashlib.sha256(sml.read_bytes()).hexdigest(),'probes':tally}))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],
    {input:JSON.stringify(checks),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  summary.schema=JSON.parse(proc.stdout);
});
