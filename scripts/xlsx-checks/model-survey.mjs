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
import {readFileSync,readdirSync,writeFileSync,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('model-survey');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures;
const read=file=>readFileSync(join(fixtures,file));
const output=runFiles.reportFile,report={packages:{},nonZip:[],models:[],surveys:[],roundTrips:[],cases:[]};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sheet='workbook:sheet:1',types='[Content_Types].xml';
const model='xl/model/field-student-model.data';
const survey='xl/surveys/soundings-intake.xml',table='xl/tables/soundings.xml',links='xl/tables/_rels/soundings.xml.rels';
const modelName='xlsx-73-harbor-analysis-and-model.xlsx',formName='xlsx-67-soundings-extension-register.xlsx';
const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const surveyRole='http://schemas.microsoft.com/office/2010/relationships/Survey';
const surveyType='application/vnd.ms-excel.Survey+xml',modelType='application/vnd.openxmlformats-officedocument.model+data';
const agent=(s,scope)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:100}}).xlsx.items;
const issues=(s,code)=>agent(s,'diagnostics').filter(item=>item.code===code);
const rows=(s,kind)=>agent(s,'extensions').filter(item=>item.kind===kind);
const forms=s=>s.readWorkbookView({view:'surveyIntake',sheet}).sources;
const check=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const touch=b=>b.apply({kind:'sheet.setTypedCell',sheetId:sheet,cell:'AA2',content:{kind:'number',value:17}});
const records=kind=>entry=>entry.kind===kind;
const form=()=>unzipSync(read(formName));
let total=0;
function verify(name,fn){
  total++;
  test(name,()=>{
    fn();
    report.cases.push(name);
  });
}
function change(z,path,from,to){
  const old=strFromU8(z[path]),next=old.replace(from,to);
  assert.notEqual(next,old,path);
  z[path]=strToU8(next);
}
function round(s,file,verify){
  const digests={};
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const copy=open(file,bytes);
    try{
      verify(copy,unzipSync(bytes));
      digests[mode]=sha(bytes);
    }finally{copy.close()}
  }
  return digests;
}
verify('MS-XLSX §2.1.6 and §2.1.9 corpus scan',()=>{
  for(const file of readdirSync(fixtures).filter(f=>/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(f)).sort()){
    const bytes=read(file);
    if(bytes.readUInt32LE(0)!==0x04034b50){report.nonZip.push(file);continue}
    const ext=file.split('.').at(-1);
    report.packages[ext]=(report.packages[ext]??0)+1;
    const parts=unzipSync(bytes,{filter:e=>e.name.endsWith('.rels')||e.name===types});
    const ct=strFromU8(parts[types]).toLowerCase();
    if(ct.includes(modelType))report.models.push(file);
    const related=Object.entries(parts).some(([path,bytes])=>path.endsWith('.rels')&&strFromU8(bytes).includes(surveyRole));
    assert.equal(related,ct.includes(surveyType.toLowerCase()),file);
    if(related)report.surveys.push(file);
  }
  assert.deepEqual(report.models,[modelName,'xlsx-81-harbor-xml-maps.xlsx']);
  assert.deepEqual(report.surveys,['xlsx-101-harbor-linked-intake.xlsx',formName]);
});
for(const file of [modelName,'xlsx-81-harbor-xml-maps.xlsx',formName,'xlsx-101-harbor-linked-intake.xlsx']){
  verify('preserve linked metadata and payload bytes on '+file,()=>{
    const bytes=read(file),z=unzipSync(bytes),s=open(file,bytes);
    try{
      const item={file,source:sha(bytes)};
      let keys,parts;
      if(z[model]){
        keys=['data-model','model-command','model-column'];
        parts=[model];
        const [summary]=rows(s,'data-model');
        assert.equal(summary.partPath,model);
        assert.equal(summary.state,'inspected');
        assert.equal(summary.execution,'blocked');
        assert.deepEqual(summary.references,[{sourcePart:'xl/workbook.xml',relationshipId:'rFieldModel',
          relationshipType:'http://schemas.openxmlformats.org/officeDocument/2006/relationships/powerPivotData'}]);
        const commands=rows(s,'model-command'),attributes=rows(s,'model-column');
        assert.equal(attributes.length,20);
        assert.deepEqual(commands.map(c=>[c.ordinal,c.type,c.fullName,c.table,c.column,c.aggregation,c.application,c.shortColumnId]),[
          [1,'Implicit','Sum of Grade','tbl_Grades','Grade','Sum','Excel','D'],
          [2,'Implicit','Max of Grade','tbl_Grades','Grade','Max','Excel','D'],
          [3,'Implicit','Count of Class Name','tbl_Classes','Class Name','Count','Excel','B'],
        ]);
        for(const command of commands){
          assert.deepEqual(command.issues,['missing-Name','invalid-Aggregation']);
          assert.equal(attributes.filter(a=>a.table===command.table&&a.column===command.column&&a.shortColumnId===command.shortColumnId).length,1);
          assert.equal(command.text,undefined);
        }
        assert.equal(issues(s,'XLSX_MODEL_ANNOTATION').length,6);
        item.model={summary,commands,shortIdsPerTable:Object.fromEntries(Object.entries(Object.groupBy(attributes,a=>a.table))
          .map(([name,fields])=>[name,fields.map(f=>f.shortColumnId)]))};
      }else{
        keys=['survey','survey-question'];
        parts=[survey,links,table];
        const [summary]=rows(s,'survey');
        assert.deepEqual([summary.id,summary.sheetId,summary.tableName,summary.relationshipId,summary.questionCount],
          [9,sheet,'SoundingsReadings','rSoundingSurvey',2]);
        const questions=rows(s,'survey-question');
        assert.deepEqual(questions.map(q=>[q.binding,q.text,q.columnName,q.required,q.type]),[
          [1,'Identify your station','Station',true,undefined],[2,'Record north water level','North gate',true,undefined],
        ]);
        assert.equal(forms(s)[0].fields.length,2);
        assert.deepEqual(issues(s,'XLSX_SURVEY'),[]);
        item.survey={summary,questions};
      }
      const snapshot=doc=>agent(doc,'extensions').filter(item=>keys.includes(item.kind));
      const original=snapshot(s);
      touch(s);
      assert.deepEqual(snapshot(s),original);
      s.undo();
      assert.deepEqual(snapshot(s),original);
      s.redo();
      item.parts=Object.fromEntries(parts.map(p=>[p,sha(z[p])]));
      item.outputs=round(s,file,(copy,out)=>{
        assert.deepEqual(snapshot(copy),original);
        for(const p of parts)assert.deepEqual(out[p],z[p],p);
        if(z[model]){
          const records=entries=>strFromU8(entries['xl/_rels/workbook.xml.rels']).replaceAll(' />','/>').match(/<Relationship\s+.*?\/>/gu);
          const input=records(z);
          assert.deepEqual(records(out),input.filter(value=>!value.includes('/calcChain"')));
          assert.deepEqual(records(out).filter(value=>value.includes('rFieldModel')),input.filter(value=>value.includes('rFieldModel')));
        }
      });
      report.roundTrips.push(item);
    }finally{s.close()}
  });
}

// Minimal, in-memory metadata-only backup envelope for positive and
// negative annotation tests. No data pages, scripts or add-ins are run.
const engine='http://schemas.microsoft.com/analysisservices/2003/engine';
const operators=['SUM','MAX','COUNTA','AVERAGE','STDEV.S','STDEV.P','VAR.S','DISTINCTCOUNT'];
const implicit={Type:'Implicit',Application:'Test',Table:'Levels',Column:'Depth',Name:'Max level',Aggregation:'MAX(Levels.Depth)'};
function storage(commands,packed=false){
  const anns=properties=>'<Annotations>'+Object.entries(properties).map(([k,v])=>
    '<Annotation><Name>'+k+'</Name><Value>'+v+'</Value></Annotation>').join('')+'</Annotations>';
  const frame=inner=>strToU8('<Load xmlns="'+engine+'"><ObjectDefinition>'+inner+'</ObjectDefinition></Load>');
  const parts=[
    ['script','MdxScript.scr.xml',frame('<MdxScript><ID>Sample</ID><Commands>'+commands.map(c=>
      '<Command><Text>private-expression-ignored</Text>'+anns(c)+'</Command>').join('')+'</Commands></MdxScript>')],
    ['dimension','source.dim.xml',frame('<Dimension><Name>Levels</Name><Attributes><Attribute><ID>depth</ID><Name>Depth</Name>'+
      anns({ShortColumnId:'A'})+'</Attribute></Attributes></Dimension>')],
  ];
  const log=strToU8('<BackupLog><FileGroups><FileGroup><FileList>'+parts.map(([key,path,data])=>
    '<BackupFile><Path>'+path+'</Path><StoragePath>'+key+'</StoragePath><Size>'+data.length+'</Size></BackupFile>').join('')+
    '</FileList></FileGroup></FileGroups></BackupLog>');
  const header=Buffer.alloc(4096);
  let offset=header.length;
  const chunks=[header];
  const files=[...parts,['LOG','',log]].map(([key,,data])=>{
    if(packed&&key!=='LOG'){
      const blocks=[];
      for(let i=0;i<data.length;i+=4096){
        const b=data.slice(i,i+4096),marker=Buffer.alloc(4);
        marker.writeUInt16LE(b.length,0);
        marker.writeUInt16LE(b.length,2);
        blocks.push(marker,b);
      }
      data=Buffer.concat(blocks);
    }
    const descriptor='<BackupFile><Path>'+key+'</Path><Size>'+data.length+'</Size><m_cbOffsetHeader>'+offset+'</m_cbOffsetHeader></BackupFile>';
    offset+=data.length;
    chunks.push(data);
    return descriptor;
  });
  const directory=Buffer.from('<VirtualDirectory>'+files.join('')+'</VirtualDirectory>','utf16le');
  header.write('\ufeffSTREAM_STORAGE_SIGNATURE_)!@#$%^&*(<BackupLog><Fault>false</Fault><EncryptionFlag>false</EncryptionFlag>'+
    '<ApplyCompression>'+packed+'</ApplyCompression><m_cbOffsetHeader>'+offset+'</m_cbOffsetHeader><DataSize>'+directory.length+
    '</DataSize><Files>3</Files></BackupLog>',0,'utf16le');
  return Buffer.concat([...chunks,directory]);
}
function withModel(bytes,run){
  const z=unzipSync(read(modelName));
  z[model]=bytes;
  const b=open(modelName,zipSync(z));
  try{run(b,z)}finally{b.close()}
}
for(const packed of [true,false])verify('MS §2.1.6.1–2 all eight aggregations and explicit measures, framed='+packed,()=>{
  const commands=operators.map(op=>({...implicit,Name:op,Aggregation:op+'(Levels.Depth)'}));
  commands.push({Type:'Explicit',Name:'Manual'},{Type:'Implicit',Name:'No aggregation',Table:'Levels',Column:'Depth',Application:'Test'});
  withModel(storage(commands,packed),(b,z)=>{
    const verify=copy=>{
      assert.deepEqual(issues(copy,'XLSX_MODEL_ANNOTATION'),[]);
      const items=rows(copy,'model-command');
      assert.equal(items.length,10);
      assert.ok(items.slice(0,8).every(c=>c.shortColumnId==='A'&&!c.issues.length));
      assert.equal(items[8].type,'Explicit');
      assert.ok(!JSON.stringify(items).includes('private-expression-ignored'));
    };
    verify(b);
    touch(b);
    round(b,modelName,(copy,out)=>{
      verify(copy);
      assert.deepEqual(Buffer.from(out[model]),Buffer.from(z[model]));
    });
  });
});
verify('invalid command annotation domains remain read-only diagnostics',()=>{
  withModel(storage([{Type:'Implicit'},{Type:'invalid'},{Type:'Explicit',Aggregation:'MAX(Levels.Depth)'},
    {...implicit,Aggregation:'MAX(Other.Depth)'},{...implicit,Aggregation:'COUNT(Levels.Depth)'},{...implicit,Aggregation:'MAX(Levels.Other)'}]),b=>{
    assert.deepEqual(rows(b,'model-command').map(x=>x.issues),[
      ['missing-Name','missing-Table','missing-Column','missing-Application'],['invalid-Type'],
      ['invalid-Aggregation'],['invalid-Aggregation'],['invalid-Aggregation'],['invalid-Aggregation'],
    ]);
  });
});
for(const mode of ['truncated','invalid-block','unknown'])verify('isolate '+mode+' model storage without dropping the binary',()=>{
  let bytes=storage([implicit],true);
  if(mode==='truncated')bytes=bytes.subarray(0,-40);
  if(mode==='invalid-block')bytes.fill(255,4096,4100);
  if(mode==='unknown')bytes=strToU8('unrecognized storage');
  withModel(bytes,b=>{
    assert.equal(issues(b,'XLSX_MODEL_OPAQUE').length,1);
    assert.deepEqual(rows(b,'model-command'),[]);
    touch(b);
    round(b,modelName,(copy,out)=>{
      assert.equal(rows(copy,'data-model')[0].state,'opaque');
      assert.deepEqual(Buffer.from(out[model]),Buffer.from(bytes));
    });
  });
});
verify('a /model suffix alone does not designate a model',()=>{
  const z=unzipSync(read(modelName));
  change(z,types,modelType,'application/octet-stream');
  change(z,'xl/_rels/workbook.xml.rels','http://schemas.openxmlformats.org/officeDocument/2006/relationships/powerPivotData','urn:unrelated/model');
  const b=open(modelName,zipSync(z));
  try{
    assert.deepEqual(rows(b,'data-model'),[]);
    assert.ok(!b.ast().workbook.advancedData.artifacts.some(records('data-model')));
  }finally{b.close()}
});
verify('questions match numeric column IDs rather than physical order',()=>{
  const z=form();
  change(z,survey,'binding="1"','binding="02"');
  change(z,survey,'binding="2"','binding="+1"');
  const b=open(formName,zipSync(z));
  try{
    const verify=copy=>{
      assert.deepEqual(forms(copy)[0].fields.map(q=>[q.index,q.target]),[[1,'North gate'],[0,'Station']]);
      assert.deepEqual(rows(copy,'survey-question').map(q=>[q.binding,q.columnName]),[[2,'North gate'],[1,'Station']]);
      const results=copy.inspectPackage({view:'workbook-package',section:'extensions'});
      assert.deepEqual(results.rows.find(records('survey')).details,['Identify your station · North gate','Record north water level · Station']);
    };
    verify(b);
    touch(b);
    round(b,formName,(copy,out)=>{verify(copy);assert.deepEqual(out[survey],z[survey])});
  }finally{b.close()}
});
const typeNames=['checkBox','choice','date','time','multipleLinesOfText','number','singleLineOfText'];
const formatNames=['generalDate','longDate','shortDate','longTime','shortTime','generalNumber','standard','fixed','percent','currency'];
for(const [index,format] of formatNames.entries())verify('MS §2.6.142–145 preserve survey fields and '+format,()=>{
  const type=typeNames[index%typeNames.length],z=form();
  const raw='<survey xmlns="'+x15+'" id="0" guid="{67EAB799-7347-4663-A5D8-EB20420A0EF2}" title="High_x0020_water">'+
    '<surveyPr cssClass="custom" top="-10" left="3" position="absolute"/><titlePr position="inherit"/><descriptionPr width="255"/>'+
    '<questions><questionsPr right="-5"/><question binding="1" type="'+type+'" format="'+format+'" decimalPlaces="15" '+
    'helpText="explain" defaultValue="yes" rowSource="open;&quot;;&quot;;closed"><questionPr height="8" bottom="12" position="relative"/>'+
    '</question></questions></survey>';
  z[survey]=strToU8(raw);
  const b=open(formName,zipSync(z));
  try{
    touch(b);
    round(b,formName,(copy,out)=>{
      const [q]=rows(copy,'survey-question'),[header]=rows(copy,'survey');
      assert.deepEqual([header.title,header.surveyPr,header.titlePr,header.descriptionPr,header.questionsPr],
        ['High water',{cssClass:'custom',top:-10,left:3,position:'absolute'},{position:'inherit'},{width:255},{right:-5}]);
      assert.deepEqual([q.type,q.format,q.required,q.decimalPlaces,q.helpText,q.defaultValue,q.choices,q.questionPr],
        [type,format,false,15,'explain','yes',['open',';','closed'],{height:8,bottom:12,position:'relative'}]);
      assert.deepEqual(out[survey],z[survey]);
    });
  }finally{b.close()}
});
for(const [name,reason,mutate] of [
  ['external target',/expected internal survey/u,z=>change(z,links,'Target="../surveys/soundings-intake.xml"','TargetMode="External" Target="https://example.invalid/form"')],
  ['foreign role',/missing table Survey/u,z=>change(z,links,surveyRole,'urn:other/Survey')],
  ['wrong owner',/originate at a worksheet table/u,z=>{
    change(z,links,/<Relationship [^>]*rSoundingSurvey[^>]*\/>/u,'');
    change(z,'xl/_rels/workbook.xml.rels','</Relationships>',
      '<Relationship Id="unbound" Type="'+surveyRole+'" Target="surveys/soundings-intake.xml"/></Relationships>');
  }],
  ['invalid MIME',/invalid survey content/u,z=>change(z,types,surveyType,'application/xml')],
  ['wrong namespace',/expected survey root/u,z=>change(z,survey,x15,'urn:foreign')],
  ['duplicate id',/duplicate survey id/u,z=>{
    z['xl/surveys/second.xml']=z[survey];
    change(z,links,'</Relationships>','<Relationship Type="'+surveyRole+'" Id="other" Target="../surveys/second.xml"/></Relationships>');
    change(z,types,'</Types>','<Override PartName="/xl/surveys/second.xml" ContentType="'+surveyType+'"/></Types>');
  }],
  ['unknown column',/unknown survey table column id/u,z=>change(z,survey,'binding="1"','binding="99"')],
  ['empty list',/empty survey questions/u,z=>change(z,survey,/<questions>.*<\/questions>/u,'<questions/>')],
  ['invalid guid',/survey guid/u,z=>change(z,survey,'67EAB799','67eab799')],
  ['invalid id',/invalid survey integer/u,z=>change(z,survey,'id="9"','id="4294967296"')],
  ['bad type',/question type/u,z=>change(z,survey,'binding="1"','binding="1" type="text"')],
  ['bad format',/question format/u,z=>change(z,survey,'binding="1"','binding="1" format="money"')],
  ['bad position',/survey position/u,z=>change(z,survey,'<questions>','<titlePr position="sticky"/><questions>')],
  ['negative width',/survey integer/u,z=>change(z,survey,'<questions>','<surveyPr width="-1"/><questions>')],
  ['invalid precision',/decimalPlaces/u,z=>change(z,survey,'binding="1"','binding="1" decimalPlaces="16"')],
  ['invalid boolean',/required flag/u,z=>change(z,survey,'required="1"','required="yes"')],
  ['invalid choice',/survey rowSource/u,z=>change(z,survey,'binding="1"','binding="1" rowSource="_x0000_"')],
]){
  verify('MS §2.1.9 reject '+name,()=>{
    const z=form();
    mutate(z);
    assert.throws(()=>check(z),reason);
    const b=open('bad.xlsx',zipSync(z));
    try{
      assert.ok(issues(b,'XLSX_SURVEY').some(i=>reason.test(i.reason)));
      assert.deepEqual(forms(b),[]);
      assert.deepEqual(unzipSync(b.serialize())[survey],z[survey]);
    }finally{b.close()}
  });
}
const schemaRoot=runFiles.schema;
if(schemaRoot&&existsSync(join(schemaRoot,'ms-xlsx.txt')))verify('MS §5.3 local survey XSD against source and modified survey parts',()=>{
  const valid=strFromU8(form()[survey]);
  const cases=[
    [true,valid],
    [true,strFromU8(unzipSync(read('xlsx-101-harbor-linked-intake.xlsx'))[survey])],
    [true,valid.replace('binding="1"','binding="1" type="choice" format="standard"')],
    [false,valid.replace('binding="1"','binding="1" type="unknown"')],
    [false,valid.replace('binding="1"','binding="1" format="money"')],
    [false,valid.replace('binding="1"','')],
    [false,valid.replace('required="1"','required="yes"')],
    [false,valid.replace('id="9"','id="-1"')],
    [false,valid.replace('67EAB799','67eab799')],
    [false,valid.replace(/<questions>.*<\/questions>/u,'<questions/>')],
    [false,valid.replace('<questions>','<surveyPr width="-1"/><questions>')],
    [false,valid.replace('<questions>','<titlePr position="sticky"/><questions>')],
  ];
  const source=String.raw`
import sys,re,pathlib,json,hashlib,copy
from lxml import etree as et
folder=pathlib.Path(sys.argv[1])
ns='http://www.w3.org/2001/XMLSchema'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ms=(folder/'ms-xlsx.txt').read_text()
assert '[MS-XLSX] - v20261118' in ms
header=re.search(r'<xsd:schema [^>]*targetNamespace="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"[^>]*>',ms).group()
part=re.search(r'<xsd:element name="survey" type="CT_Survey"/>.*?<xsd:simpleType name="ST_SurveyPosition">.*?</xsd:simpleType>',ms[ms.index(header):],re.S).group()
part=re.sub(r'\f[^\n]*\n(?:[^\n]*\n){4}','',part)
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for file,keys in [('sml.xsd',{'CT_Extension','CT_ExtensionList','EG_ExtensionList'}),('shared-commonSimpleTypes.xsd',{'ST_Xstring','ST_Guid'})]:
 for node in et.parse(str(folder/'schema4'/file)).getroot():
  if node.get('name') in keys:legacy.append(copy.deepcopy(node))
class Local(et.Resolver):
 def resolve(self,url,pubid,context):
  if url!='urn:local-sml':raise ValueError(url)
  return self.resolve_string(et.tostring(legacy),context)
parser=et.XMLParser(no_network=True,resolve_entities=False)
parser.resolvers.add(Local())
xml=header+'<xsd:import namespace="'+x+'" schemaLocation="urn:local-sml"/>'+part+'</xsd:schema>'
schema=et.XMLSchema(et.fromstring(xml.encode(),parser))
print(json.dumps({'schemaSha256':hashlib.sha256(et.tostring(legacy)+xml.encode()).hexdigest(),'valid':[schema.validate(et.fromstring(v.encode(),parser)) for v in json.load(sys.stdin)]}))`;
  const res=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',source,schemaRoot],
    {input:JSON.stringify(cases.map(([,xml])=>xml)),encoding:'utf8'});
  assert.equal(res.status,0,res.stderr);
  report.xsd=JSON.parse(res.stdout);
  assert.deepEqual(report.xsd.valid,cases.map(([ok])=>ok));
  for(const [ok,xml] of cases){
    const z=form();
    z[survey]=strToU8(xml);
    if(ok)check(z);
    else assert.throws(()=>check(z));
  }
});
after(()=>{if(output&&report.cases.length===total)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
