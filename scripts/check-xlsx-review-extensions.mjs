import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const load=path=>import(pathToFileURL(join(tree,path+'.js')));
const {createXlsxDocumentSession:open}=await load('session');
const {validateXlsxPackageForSave:validate}=await load('spreadsheet/validation');
const home=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
assert.ok(home,'Supply the fixture directory');
const python=process.env.MOKREW_XMLSCHEMA_PYTHON??'python3';
const results={sources:[],edits:[],rejected:[]},schemaInput=[];
after(()=>{if(process.argv[3])writeFileSync(process.argv[3],JSON.stringify(results,null,2)+'\n')});
const ns='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',xm='http://schemas.microsoft.com/office/excel/2006/main';
const x19='http://schemas.microsoft.com/office/spreadsheetml/2018/08/main';
const protectionId='{FC87AEE6-9EDD-4A0A-B7FB-166176984837}',errorId='{01252117-D84E-4E92-8308-4BE1C098FCBB}';
const inventory=String.raw`
from pathlib import Path
from xml.etree import ElementTree as et
import sys,json,zipfile
seen={k:[] for k in ['protectedRanges','ignoredErrors']}
scanned=0
for file in sorted(Path(sys.argv[1]).glob('*.xlsx')):
 if not zipfile.is_zipfile(file):continue
 with zipfile.ZipFile(file) as z:
  scanned+=1
  for path in z.namelist():
   if not path.endswith('.xml'):continue
   raw=z.read(path)
   if not any(v in raw for v in (b'protectedRanges',b'ignoredErrors',b'\xff\xfe',b'\xfe\xff')):continue
   try:root=et.fromstring(raw)
   except et.ParseError:continue
   for local in seen:
    if any(True for item in root.iter('{'+sys.argv[2]+'}'+local)):seen[local].append([file.name,path])
print(json.dumps({'scanned':scanned,'occurrences':seen}))
`;
const scan=spawnSync(python,['-c',inventory,home,ns],{encoding:'utf8'});
assert.equal(scan.status,0,scan.stderr);
results.inventory=JSON.parse(scan.stdout);
const hash=data=>createHash('sha256').update(data).digest('hex');
const page='xl/worksheets/sheet2.xml',sheetId='workbook:sheet:2',first='workbook:sheet:1',locked='xl/worksheets/locked.xml';
const input=file=>{
  const bytes=readFileSync(join(home,file));
  results.sources.push({file,sha256:hash(bytes)});
  return unzipSync(bytes);
};
const original=input('xlsx-101-harbor-linked-intake.xlsx');
const calibration=['transitional','strict'].map(family=>[family,input('xlsx-39-'+family+'-calibration-schema.xlsx')]);
const raw=pkg=>zipSync(pkg,{mtime:new Date(2026,11,16)});
const source=(t,pkg)=>{
  const s=open('review.xlsx',raw(pkg),{preview:false});t.after(()=>s.close());return s;
};
const grid=(s,id=sheetId)=>s.ast().worksheets.get(id);
const agent=(s,scope='sheet',id=sheetId)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:id}}).xlsx;
const change=(s,cell,id=sheetId)=>s.apply({kind:'sheet.setCell',sheet:id,cell,value:27});
const unprotect=s=>s.apply({kind:'sheet.setProtection',sheetId,protection:null});
const area=(n=8192,col='H')=>Array.from({length:n},(_,i)=>col+(i*2+2));
const all=area(),sqref=all.join(' ');
const names=`xmlns:v="${ns}" xmlns:rng="${xm}" xmlns:err="${x19}"`;
const known=`<x:ext uri="urn:foreign"><foreign:keep xmlns:foreign="urn:other" value="retained"/></x:ext>`;
const protect=body=>`<x:ext uri="${protectionId}"><v:protectedRanges ${names}>${body}</v:protectedRanges></x:ext>`;
const ignore=body=>`<x:ext uri="${errorId}"><v:ignoredErrors ${names}>${body}</v:ignoredErrors></x:ext>`;
const editable=(title,refs,extra='',flags='')=>`<v:protectedRange name="${title}" ${extra}><rng:sqref ${flags}>${refs}</rng:sqref></v:protectedRange>`;
const rule=(refs=sqref,flags='evalError="true"',attrs='')=>`<v:ignoredError ${flags}><rng:sqref ${attrs}>${refs}</rng:sqref></v:ignoredError>`;
const grant=editable('录入区 1','F3:G4 J1','password="0000"','adjust="1" adjusted="true" split="0" edited="true"');
const descriptor=editable('Registry','D4','securityDescriptor="D:(A;;GR;;;BU)"');
const legacy=editable('Legacy','D5','password="ABCD"');
const modern='algorithmName="SHA-512" hashValue="QUJDRA==" saltValue="U1NTUw==" spinCount="2"';
const hashed=editable('Protected','F5',modern);
const applyError=(s,errors)=>s.apply({kind:'sheet.setIgnoredErrors',sheetId,errors});
const applyProtection=(s,ranges)=>s.apply({kind:'sheet.setProtectedRanges',sheetId,ranges});
function add(body,base=original,path=page){
  return {...base,[path]:xml(text(base[path]).replace('</x:worksheet>',`<x:extLst>${body}${known}</x:extLst></x:worksheet>`))};
}
function round(s,label,check,path=page){
  check(s);
  const modes=[];
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes,pkg=unzipSync(bytes);
    validate(new Map(Object.entries(pkg)));
    const part=text(pkg[path]);
    schemaInput.push([label+' '+mode,part,true]);
    const reopened=open('review.xlsx',bytes,{preview:false});
    try{check(reopened,part)}finally{reopened.close()}
    modes.push({mode,partSha256:hash(pkg[path])});
  }
  assert.equal(s.state().legacyFallbackCount,0);
  results.edits.push({label,path,modes});
}
for(const [family,base] of calibration)test('S-G010 original and extended '+family,t=>{
  const native=source(t,base);
  change(native,'Z17');
  round(native,'original '+family,d=>assert.equal(grid(d,first).protectedRanges[0].name,'Calibration entries'),locked);
  const s=source(t,add(protect(grant+descriptor+legacy+hashed),base,locked));
  const g=grid(s,first);
  assert.equal(g.protectedRanges.length,5);
  const data=agent(s,'sheet',first);
  assert.ok(!JSON.stringify(data).includes('QUJDRA==')&&!JSON.stringify(data).includes('D:(A;'));
  assert.deepEqual(data.protectedRanges.items.filter(i=>i.name==='录入区 1').map(i=>[i.reference,i.requiresAuthorization]),
    [['F3:G4',false],['J1',false]]);
  const ext=agent(s,'extensions',first).items.find(i=>i.kind==='protectedRanges');
  assert.equal(ext.recordCount,4);
  for(const cell of ['D4','D5','F5','K9'])assert.throws(()=>change(s,cell,first),{code:'XLSX_PROTECTED'});
  change(s,'F3',first);assert.ok(s.undo());assert.ok(s.redo());
  round(s,'protected edits '+family,(d,part)=>{
    const model=grid(d,first),records=model.protectedRanges;
    assert.equal(model.cells.find(c=>c.reference==='F3').content.value,27);
    assert.equal(records[0].verifier.kind,family==='strict'?'modern':'legacy');
    assert.deepEqual(records[1].referenceFlags,{adjust:true,adjusted:true,split:false,edited:true});
    assert.deepEqual(records[2].securityDescriptors,['D:(A;;GR;;;BU)']);
    assert.equal(records[3].verifier.kind,'legacy');assert.equal(records[4].verifier.spinCount,2);
    if(part)assert.match(part,/value="retained"/u);
  },locked);
});
test('S-G010, S-G011 author through AST, mix baseline, update and remove',t=>{
  const s=source(t,original);
  unprotect(s);
  const create=[{name:'Native',ranges:['A2']},{name:'Registry',ranges:['D3:E4'],source:'x14',securityDescriptors:['D:(A;;GR;;;BU)']}];
  applyProtection(s,create);
  const ordinary={ranges:['B3'],formula:true,misleadingFormat:true};
  const rich={source:'x14',ranges:all,numberStoredAsText:true};
  applyError(s,[ordinary,rich]);
  round(s,'author two vocabularies',d=>{
    const gridData=grid(d);
    assert.deepEqual(gridData.protectedRanges.map(v=>v.name),['Native','Registry']);
    assert.equal(gridData.ignoredErrors[1].ranges.length,8192);
    assert.equal(gridData.ignoredErrors[1].numberStoredAsText,true);assert.equal(gridData.ignoredErrors[1].formula,false);
    assert.equal(gridData.ignoredErrors[0].misleadingFormat,true);
  });
  applyProtection(s,[create[0],{name:'Registry',ranges:['D4:E5']}]);
  applyError(s,[{...ordinary,misleadingFormat:false},{ranges:all,formulaRange:true}]);
  round(s,'update existing x14 and S-A006',d=>{
    const [a,b]=grid(d).ignoredErrors;
    assert.equal(a.misleadingFormat,false);assert.equal(b.formulaRange,true);assert.equal(b.numberStoredAsText,false);
    assert.equal(grid(d).protectedRanges[1].source,'x14');
    assert.deepEqual(grid(d).protectedRanges[1].securityDescriptors,['D:(A;;GR;;;BU)']);
    assert.deepEqual(grid(d).protectedRanges[1].ranges,['D4:E5']);
    const view=agent(d).ignoredErrors.items;
    assert.equal(view[1].source,'x14');assert.equal(view[1].formulaRange,true);
  });
  applyProtection(s,null);applyError(s,null);
  round(s,'explicit clears',d=>{
    assert.deepEqual(grid(d).protectedRanges,[]);assert.deepEqual(grid(d).ignoredErrors,[]);
  });
});
