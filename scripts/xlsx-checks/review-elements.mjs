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

const runFiles=xlsxSchemaCheck('review-elements');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');

const root=runFiles.fixtures,output=runFiles.reportFile;
const sheetId='workbook:sheet:1',catalog=s=>s.ast().worksheets.get(sheetId);
const parts=(z)=>Object.keys(z).filter(k=>k.endsWith('.xml')&&/\/(?:threadedComments|persons)\//i.test(k));
const sha=b=>createHash('sha256').update(b).digest('hex');
const inputs=[],report={originals:[],edited:[],rejected:[]};
const pack=z=>Buffer.from(zipSync(z));
const text='你好 @A _x0041_',stamp='2026-12-16T00:00:00';
const author={displayName:'本地 _x0041_',userId:'local._x005F_',providerId:'_x0042_'};
const add=(s,cell,createdAt=stamp)=>s.apply({kind:'sheet.addThreadedComment',sheetId,cell,text,author,createdAt});
const mentionId='{217F7BF8-A2F8-4EFD-824F-9A11305D74A1}';
const threadPath='xl/threadedComments/threadedComment1.xml',peoplePath='xl/persons/person1.xml';
function change(z,key,match,replace){
  const before=strFromU8(z[key]),after=before.replace(match,replace);
  assert.notEqual(before,after,key+' '+match);
  return {...z,[key]:strToU8(after)};
}
function round(s,label,original){
  const record={label,parts:{},messages:catalog(s).threadedComments.length};
  for(const mode of ['incremental','full']){
    const {bytes,report:build}=s.compile({mode}),z=unzipSync(bytes),next=open('round.xlsx',bytes);
    try{
      if(mode==='incremental')assert.deepEqual(build.unplanned,[]);
      assert.deepEqual(catalog(next).threadedComments,catalog(s).threadedComments);
      assert.equal(parts(z).length,2);
      for(const key of parts(z)){
        const hash=sha(z[key]);
        if(original)assert.equal(hash,sha(original[key]));
        record.parts[key]??={};
        record.parts[key][mode]=hash;
        inputs.push([label+' '+mode+' '+key,strFromU8(z[key]),true]);
      }
    }finally{next.close()}
  }
  (original?report.originals:report.edited).push(record);
}
for(const n of ['04','56','67','78','101-harbor'])test('review elements preserve authors and thread nodes '+n,()=>{
  const file=readdirSync(root).find(f=>f.startsWith('xlsx-'+n+'-')&&f.endsWith('.xlsx'));
  const source=readFileSync(join(root,file)),s=open(file,source);
  try{
    const initial=catalog(s).threadedComments;
    assert.ok(initial.length);
    s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:29}});
    assert.deepEqual(catalog(s).threadedComments,initial);
    round(s,file,unzipSync(source));
  }finally{s.close()}
});
function seed(){
  const s=blank('test.xlsx');
  try{
    add(s,'C3');
    const z=unzipSync(s.compile().bytes);
    const personId=catalog(s).threadedComments[0].personId;
    const body='<mentions><mention mentionpersonId="'+personId+'" mentionId="'+mentionId+'" startIndex="3" length="2"/></mentions>';
    return change(z,threadPath,'</text>','</text>'+body);
  }finally{s.close()}
}
const source=seed();
test('mention links survive copy and original edit, with literal ST_Xstring and UTC timestamps',()=>{
  const s=open('mention.xlsx',pack(source));
  const get=cell=>catalog(s).threadedComments.find(m=>m.reference===cell);
  const read=()=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'objects',sheetId}}).xlsx.items.filter(item=>item.kind==='threadedComment');
  try{
    const m=get('C3');
    assert.equal(m.text,text);
    assert.equal(m.createdAt,stamp+'.000Z');
    assert.equal(m.author.displayName,author.displayName);
    assert.equal(m.author.userId,author.userId);
    assert.equal(m.author.providerId,author.providerId);
    assert.equal(m.mentions[0].id,mentionId);
    assert.equal(m.mentions[0].personId,m.personId);
    assert.deepEqual(read()[0].mentions,m.mentions);
    assert.doesNotMatch(JSON.stringify(read()),/userId|providerId|local\./);
    add(s,'D4','2026-12-16T08:00:00+08:00');
    assert.equal(get('D4').createdAt,m.createdAt);
    assert.equal(get('D4').personId,m.personId);
    s.apply({kind:'sheet.copyCell',sourceSheetId:sheetId,destinationSheetId:sheetId,sourceCell:'C3',destinationCell:'D6',paste:'all'});
    const copy=get('D6');
    assert.notEqual(copy.mentions[0].id,m.mentions[0].id);
    assert.equal(copy.mentions[0].personId,m.personId);
    round(s,'copy');
    s.apply({kind:'sheet.setThreadedCommentText',sheetId,commentId:m.id,text:'new _x0041_'});
    assert.equal(get('C3').mentions,undefined);
    assert.equal(get('C3').text,'new _x0041_');
    assert.deepEqual(get('D6'),copy);
    s.undo();assert.deepEqual(get('C3'),m);
    s.redo();assert.equal(get('C3').mentions,undefined);
    round(s,'edit');
  }finally{s.close()}
});
test('invalid calendar date is rejected before adding a person',()=>{
  const s=blank('bad.xlsx');
  try{
    assert.throws(()=>add(s,'C3','2025-02-29T10:00:00Z'),/createdAt/);
    assert.equal(catalog(s).threadedComments.length,0);
  }finally{s.close()}
});
for(const [key,match,replace,reason,schema=false] of [
  [threadPath,'length="2"','length="19"',/exceeds/,true],
  [threadPath,'length="2"','length="-1"',/length/],
  [threadPath,'startIndex="3"','startIndex="4294967296"',/startIndex/],
  [threadPath,'startIndex="3"','',/startIndex/],
  [threadPath,'mentionId="','mentionId="BAD',/GUID/],
  [threadPath,/(<mention [^>]+\/>)/,'$1$1',/Duplicate XLSX mention/,true],
  [threadPath,'</text>','</text><text/>',/unexpected review child/],
  [threadPath,'</mentions>','</mentions><text/>',/unexpected review child/],
  [threadPath,'<threadedComment ','<threadedComment done="on" ',/done/],
  [threadPath,'2026-12-16T','2026-02-29T',/dT/],
  [threadPath,'</threadedComment>','</threadedComment><extLst/><extLst/>',/unexpected review child/],
  [peoplePath,'<person ','<extLst/><person ',/unexpected review child/],
  [peoplePath,'displayName="','unrelated="',/displayName/],
  [peoplePath,'</personList>','<extra/></personList>',/unexpected review child/],
])test('reject '+key+' '+match+' → '+replace,()=>{
  const z=change(source,key,match,replace);
  assert.throws(()=>validateXlsxPackageForSave(new Map(Object.entries(z))),error=>{
    assert.match(error.message,reason);
    report.rejected.push({key,case:String(match),replace,reason:error.message});
    return true;
  });
  inputs.push([key+' '+match,strFromU8(z[key]),schema]);
});

test('MS §5.23 author, text, thread and mention schemas',()=>{
  const code=String.raw`
import sys,hashlib,json,re
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '', doc.decode(),flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ns='http://www.w3.org/2001/XMLSchema'
uri='http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for file,names in [('sml.xsd',['CT_Extension','CT_ExtensionList','EG_ExtensionList','ST_Ref']),('shared-commonSimpleTypes.xsd',['ST_Xstring','ST_Guid'])]:
 for el in et.parse(str(base/'schema4'/file)).getroot():
  if el.get('name') in names:legacy.append(el)
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url!='urn:sml':raise ValueError(url)
  return self.resolve_string(et.tostring(legacy),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
raw=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
schema=raw[:raw.index('>')+1]+'<xsd:import namespace="'+x+'" schemaLocation="urn:sml"/>'+raw[raw.index('<xsd:element name="personList"'):]
check=et.XMLSchema(et.fromstring(schema.encode(),parser))
out={'sourceSha256':hashlib.sha256(doc).hexdigest(),'elements':[]}
for name,payload,expected in json.load(sys.stdin):
 element=et.fromstring(payload.encode(),parser)
 ok=check.validate(element)
 if ok!=expected:raise ValueError(name+' '+str(check.error_log))
 out['elements'].append([name,ok])
print(json.dumps(out))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],
    {input:JSON.stringify(inputs),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
