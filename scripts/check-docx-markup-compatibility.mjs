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
import { buildId, installed } from './document-check.mjs';
// MC-03/05/06/08: real package copies, projected markup, native edits and conversion gates.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {readFileSync,writeFileSync,readdirSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {SaxesParser} from 'saxes';
const { createDocxDocumentSession: open,inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const source=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const output=resolve(process.argv[3]??'dist/test-results/docx-markup-compatibility');
mkdirSync(output,{recursive:true});
const report={build:buildId(),samples:{},cases:[],inventory:[],refused:[],plans:[],saved:[]};
const hash=data=>createHash('sha256').update(data).digest('hex');
function read(name){
  const b=readFileSync(join(source,name));
  report.samples[name]=hash(b);
  return b;
}
after(()=>{
  for(const [name,digest] of Object.entries(report.samples))assert.equal(hash(readFileSync(join(source,name))),digest);
  assert.equal(buildId(),report.build);
  writeFileSync(join(output,'markup-compatibility.json'),JSON.stringify(report,null,2)+'\n');
});
const brief='brief.xml',links='_rels/brief.xml.rels',types='[Content_Types].xml';
const T={name:'docx-67-intake-transitional.docx',family:'transitional',w:'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r:'http://schemas.openxmlformats.org/officeDocument/2006/relationships',m:'http://schemas.openxmlformats.org/officeDocument/2006/math',
  a:'http://schemas.openxmlformats.org/drawingml/2006/main'};
const S={name:'docx-67-calibration-strict.docx',family:'strict',w:'http://purl.oclc.org/ooxml/wordprocessingml/main',
  r:'http://purl.oclc.org/ooxml/officeDocument/relationships',m:'http://purl.oclc.org/ooxml/officeDocument/math',a:'http://purl.oclc.org/ooxml/drawingml/main'};
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
function patch(parts,key,old,replacement){
  const raw=strFromU8(parts[key]),next=raw.replace(old,replacement);
  assert.notEqual(raw,next,key);
  parts[key]=strToU8(next);
}
function variant(base,action){
  const parts=unzipSync(read(base.name));
  action(parts);
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
}
const fragment=(base,value)=>variant(base,p=>patch(p,brief,/<w:body>[\s\S]*?<\/w:body>/u,
  '<w:body xmlns:mc="'+mc+'" xmlns:q="urn:unavailable">'+value+'</w:body>'));
const paragraph=t=>'<w:p><w:r><w:t>'+t+'</w:t></w:r></w:p>';
const choose=(requires,body,extra='')=>'<mc:Choice Requires="'+requires+'"'+extra+'>'+body+'</mc:Choice>';
const fallback=body=>'<mc:Fallback>'+body+'</mc:Fallback>';
const alt=content=>'<mc:AlternateContent>'+content+'</mc:AlternateContent>';
function edit(s,command){
  const original=s.serialize(),before=s.ast();
  const receipt=s.apply(command),after=s.ast();
  assert.equal(receipt.changed,true);
  assert.ok(s.undo()&&s.ast()===before);
  assert.ok(Buffer.from(s.serialize()).equals(original));
  assert.ok(s.redo()&&s.ast()===after);
}
function persist(s,label){
  const bytes=s.save();
  s.close();
  const file=label+'.docx';
  writeFileSync(join(output,file),bytes);
  const cold=open(file,readFileSync(join(output,file)));
  report.saved.push({file,sha256:hash(bytes),family:cold.ast().word.documentFamily});
  return cold;
}
for(const base of [S,T])test('MC-03 '+base.family+' nested choices, lexical scopes, inactive preservation and invalid placements',()=>{
  const hidden=choose('w q',paragraph('HiddenA')+'<mc:Choice/>');
  const secondary=choose('w',paragraph('HiddenB'));
  const dropped=fallback(paragraph('HiddenC'));
  const noChoice=alt(choose('q',paragraph('HiddenD')));
  const nested=alt(choose('q',paragraph('HiddenE'),' xmlns:q="urn:declined"')+fallback(paragraph('Nested')));
  const success=choose('w q',paragraph('First')+nested,' xmlns:q="'+base.r+'"');
  const text=alt(hidden+success+secondary+dropped)+noChoice+
    alt(choose('q',paragraph('HiddenF'))+fallback(paragraph('Restored')));
  const s=open('choices.docx',fragment(base,text));
  const inspect=(doc,expected)=>{
    const {blocks,compatibility:{alternateContent:choices}}=doc.ast().word;
    assert.deepEqual(blocks.map(p=>p.text),['First',expected,'Restored']);
    assert.deepEqual(choices.map(c=>c.selected),[1,'fallback',null,'fallback']);
    assert.deepEqual(choices[0].choices.map(c=>c.supported),[false,true,true]);
    assert.deepEqual(choices[0].choices[1].requires.map(r=>r.namespace),[base.w,base.r]);
    const raw=doc.readPart(brief).toString();
    for(const xml of [hidden,secondary,dropped,noChoice,choose('q',paragraph('HiddenE'),' xmlns:q="urn:declined"')])
      assert.ok(raw.includes(xml),'lost inactive branch '+xml);
    return choices;
  };
  inspect(s,'Nested');
  edit(s,{kind:'word.editTextSelection',paragraphId:s.ast().word.blocks[1].id,startOffset:0,endOffset:6,text:'Changed'});
  inspect(s,'Changed');
  const r=persist(s,'choices-'+base.family);
  const choices=inspect(r,'Changed');
  report.cases.push({label:'choices-'+base.family,choices,paragraphs:r.ast().word.blocks.map(p=>p.text)});
  r.close();
  for(const [tag,invalid,expected] of [
    ['orphan-Choice',choose('w',paragraph('orphan')),/Choice must be a direct child/u],
    ['orphan-Fallback',fallback(paragraph('orphan')),/Fallback must be a direct child/u],
    ['bare-text',alt('unexpected'+success),/outside a Choice/u],
    ['no-Requires',alt('<mc:Choice/>'),/Choice Requires/u],
    ['unknown-prefix',alt(choose('w other',paragraph('x'))),/Choice Requires/u],
    ['no-Choice',alt(dropped),/must have Choice/u],
    ['fallback-first',alt(dropped+success),/must have Choice/u],
    ['double-fallback',alt(success+dropped+dropped),/must have Choice/u],
  ])assert.throws(()=>open(tag+'.docx',fragment(base,invalid)),error=>{
    assert.match(error.message,/brief\.xml: MCE/u);
    assert.match(error.message,expected);
    report.refused.push({tag,family:base.family,reason:error.message});
    return true;
  });
});

const parse=(xml,inspect)=>{
  const parser=new SaxesParser({xmlns:true});
  parser.on('opentag',inspect);
  parser.write(xml).close();
};
function familyOf(uri){
  return /^http:\/\/purl\.oclc\.org\/ooxml\/(?:wordprocessingml|drawingml|officeDocument)\//u.test(uri)?'strict':
    /^http:\/\/schemas\.openxmlformats\.org\/(?:wordprocessingml\/2006\/|drawingml\/2006\/|officeDocument\/2006\/(?:math|relationships))/u.test(uri)?'transitional':undefined;
}
function inspectFamilies(s){
  const {word,container}=s.ast();
  const main=word.documentPart,expected=word.documentFamily==='strict'?S:T;
  const diagnostics=word.partDiagnostics?.filter(d=>/family-mismatch|conformance-mismatch/u.test(d.code))??[];
  const result={family:expected.family,main,relationships:0,parts:0,math:0,drawing:0,diagnostics};
  const relsets=container.relationshipSets;
  for(const set of relsets)for(const rel of set.relationships){
    const family=familyOf(rel.type);
    if(!family)continue;
    result.relationships++;
    if(family!==expected.family) assert.ok(diagnostics.some(d=>d.id===rel.id&&d.type===rel.type),rel.type);
  }
  const decoder=new TextDecoder();
  for(const {path,contentType} of container.parts){
    if(path!==main&&!/^application\/vnd\.openxmlformats-officedocument\.(?:wordprocessingml|drawingml|theme)/u.test(contentType))continue;
    if(!contentType.endsWith('+xml'))continue;
    let root=true;
    const data=s.readPart(path);
    parse(data[0]===255&&data[1]===254?new TextDecoder('utf-16le').decode(data):
      data[0]===254&&data[1]===255?new TextDecoder('utf-16be').decode(data):decoder.decode(data),node=>{
      const family=familyOf(node.uri);
      if(root){
        if(path===main) {
          assert.equal(node.uri,expected.w);
          result.declared=Object.values(node.attributes).find(a=>a.local==='conformance')?.value;
          if(result.declared&&result.declared!==expected.family)assert.ok(diagnostics.some(d=>d.code==='conformance-mismatch'));
        }
        if(family&&family!==expected.family)assert.ok(diagnostics.some(d=>d.part===path&&d.namespace===node.uri),path);
        result.parts++; root=false;
      }
      if(node.uri.endsWith('/math'))result.math++;
      if(node.uri.includes('/drawingml/'))result.drawing++;
      if(family&&family!==expected.family) (result.foreign??=[]).push({path,uri:node.uri,local:node.local});
    });
  }
  return result;
}
test('MC-05 inventory and original-byte saves of the clear OOXML fixtures',()=>{
  for(const name of readdirSync(source).filter(n=>/\.do[tc][xm]$/iu.test(n)&&!n.startsWith('~$')).sort()){
    const bytes=read(name);
    if(inspectDocxContainer(bytes).kind!=='ooxml'||['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'].includes(name))continue;
    const s=open(name,bytes);
    const status=inspectFamilies(s);
    const saved=s.save();
    s.close();
    assert.equal(hash(saved),hash(bytes),name);
    report.inventory.push({name,...status,saved:hash(saved)});
  }
  // Check the original corpus separately from later additions. Prefixes only
  // identify candidates. The final hash covers every full digest, family and
  // duplicate, including distinct copies with identical bytes.
  const prefixes=new Set(`
    00c391bd9ca3 0442cf3878e6 07aca519153f 0a4fafbbbbe3 0b1dc1172e55 11bf27de1764 11de8aee09a6 179fe56d3182
    19bcc28450df 19cc3799b5fd 1a992ae90dcf 1bc40bcbcb26 1ec461eccb7f 20d6721f2d34 214022a1ec49 2361c6e59194
    24059e6b9efd 2743e4e95937 2bc95f277d97 2eef563838e1 2fd461846742 340ccba955dd 346cde852c5e 34c29098396e
    371e17e94df1 3802ca01a370 393f1ff85150 3f61bde2b971 46e6c9e4df5a 47e00f93372f 4803838814b8 489d199aacc6
    493b109eebf1 497597f0fffb 4a0ee85e4089 4c98b1101952 4e16423d222e 50e9e8a4c63d 50f31cb3ebdc 518e41906a90
    523f7d8b353b 54c56b269531 552e77b3db3b 5552e6d4d9b3 57e35981316d 5a423ac5b47f 61b42412d548 6219391855de
    629a721c6698 65aa9f687c30 670e30226c96 6c4a8ae5e8f7 6ddb1280d9d1 6eab190416ac 7146108a9ab8 7323da9462db
    7332288cdcb9 7410b8be7c5d 77b4e20b02b8 78909bf3d4d2 7979e6e6903c 7b0c144c9690 7c5f4966f4b8 8012866143ff
    8129b1bedcfb 81fc6a4b6367 83c0e1323e2f 84b2852c8046 84b98925c5cc 8647cf1b27f4 878d53aece09 88f5ba936608
    8bfec9c385fb 90c80c10f125 92c675b63567 92f877c8e79b 93e236ef58bf 94443539c57e 95e667bf59c5 9655682dd98a
    96f46cd486a8 9722dbc0a1e5 9976a8f82288 9a3a82329f85 9cdca40f2b63 9d0919499897 9d52ea333e1d 9df6eed58cbf
    9f3da2f52af2 a18d9fd34184 a33d9d31fef7 a41e96ae161d a49c12be6ebe a4bedf390d7d a5f1b118614e a87c042b7a22
    a92ae6f55859 ab1ff2750739 ab6442379d61 ad0fc0b68ed6 aea340e3d9b0 aec09aa38df4 b11f061587ca b15e98481325
    b2d67feba834 b56221e92fcf b903798485ec b9643d2f56f4 ba21a2ff9e70 ba444a1b4f00 bbe7a7fff9b3 bc9511d0ab71
    bd0262fa9ac9 beb8f1737d1a bf4a879503a6 c05a1691cfbf c4a73598cc29 c755eb38cba6 c9c113ba436d cc9d05511e03
    d08889c4ae2a d0e7a34e23b6 d13eed1bd614 d2de73a475a8 d35f1ef6580a d49119f76aea d614d845c8e0 d72aa2e4470e
    db76e0e6e9f1 de00a6ecb519 e02f62ef4a7f e1800ae62d00 e2d430391b0c e7df7e523214 e815feda2543 e96b89768d87
    ec198d55cbdf ee68b3982cab eec74a4c46b3 f12ca4428346 fc35d3f94c47 fd5a3a1e6307 fd9122f61300 fe5ea3fba69c
    ff0ed5624987
  `.trim().split(/\s+/u));
  const original=report.inventory.filter(item=>prefixes.has(item.saved.slice(0,12)));
  assert.deepEqual([S,T].map(b=>original.filter(i=>i.family===b.family).length),[6,144]);
  assert.equal(hash(original.map(i=>i.family+':'+i.saved).sort().join('\n')),
    '60bc4aa69926011254d4ca93f45cfaedfb94342c41af162190f1ab7b0de7f0d5');
  report.additional=report.inventory.filter(item=>!prefixes.has(item.saved.slice(0,12)));
});
const math=m=>'<w:p><m:oMath xmlns:m="'+m+'"><m:r><m:t>x</m:t></m:r></m:oMath></w:p>';
const insert=(p,xml)=>patch(p,brief,'<w:body>','<w:body>'+xml);
function settings(p,base,w){
  patch(p,links,'</Relationships>','<Relationship Id="rSet" Type="'+base.r+'/settings" Target="parts/options.xml"/></Relationships>');
  patch(p,types,'</Types>','<Override PartName="/parts/options.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>');
  p['parts/options.xml']=strToU8('<w:settings xmlns:w="'+w+'"><w:zoom w:percent="100'+(w===S.w?'%':'')+'"/></w:settings>');
}
const append={kind:'word.insertParagraph',text:'Local review'};
async function plan(s,target,label,ready){
  const original=s.serialize();
  const before=await s.convertConformance(target.family);
  const published=[];
  const actual=await s.convertConformance(target.family,data=>published.push(data));
  assert.deepEqual(before,actual);
  assert.equal(actual.ready,ready,label+' '+JSON.stringify(actual.issues.slice(0,3)));
  assert.equal(published.length,ready?1:0);
  assert.ok(Buffer.from(s.serialize()).equals(original));
  report.plans.push({label,...actual});
  return {report:actual,bytes:published[0]};
}
for(const [base,other] of [[T,S],[S,T]])test('MC-05 '+base.family+' detect active cross-family elements, relationship types and aliases',async()=>{
  const probes=[
    ['declared',p=>patch(p,brief,'w:conformance="'+base.family+'"','w:conformance="'+other.family+'"'),'conformance-mismatch',brief],
    ['word',p=>insert(p,'<w:p xmlns:f="'+other.w+'"><f:r><f:t>x</f:t></f:r></w:p>'),'word-family-mismatch',brief],
    ['math',p=>insert(p,math(other.m)),'math-family-mismatch',brief],
    ['settings',p=>settings(p,base,other.w),'word-family-mismatch','parts/options.xml'],
    ['rel',p=>patch(p,links,base.r+'/hyperlink',other.r+'/hyperlink'),'relationship-family-mismatch',links],
    ['attribute',p=>insert(p,'<w:p><w:hyperlink xmlns:f="'+other.r+'" f:id="rDesk"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>'),'relationship-attribute-family-mismatch',brief],
    ['drawing',p=>insert(p,'<w:p><w:r><w:drawing><a:graphic xmlns:a="'+other.a+'"/></w:drawing></w:r></w:p>'),'drawing-family-mismatch',brief],
  ];
  for(const [kind,mutate,code,part] of probes){
    const label=base.family+'-mixed-'+kind,input=variant(base,mutate);
    const s=open('mixed.docx',input);
    const check=doc=>{
      const issue=doc.ast().word.partDiagnostics?.find(d=>d.code===code&&d.part===part);
      assert.ok(issue,label);
      assert.ok(doc.read({scope:'package',id:part}).word.part.diagnostics.some(d=>d.code===code));
      return issue;
    };
    const issue=check(s);
    assert.equal(hash(s.save()),hash(input));
    if(kind==='rel'||kind==='declared'){
      const outcome=await plan(s,other,label,false);
      assert.ok(outcome.report.issues.some(i=>i.part===part&&i.reason===(kind==='rel'?'relationship':'identity')));
    }
    edit(s,append);
    const r=persist(s,label);
    assert.deepEqual(check(r),issue);
    report.cases.push({label,issue});
    r.close();
  }
  const alias=variant(base,p=>patch(p,brief,/xmlns:w=|\bw:/gu,m=>m==='xmlns:w='?'xmlns:lit=':'lit:'));
  const s=open('alias.docx',alias);
  const check=doc=>{
    assert.equal(doc.ast().word.documentFamily,base.family);
    assert.ok(!doc.ast().word.partDiagnostics?.some(d=>d.code.includes('family')));
    const aliases=doc.ast().word.compatibility.prefixAliases;
    assert.ok(aliases.some(a=>a.prefix==='lit'&&a.namespace===base.w&&a.part===brief));
    return aliases;
  };
  check(s);edit(s,append);
  const r=persist(s,base.family+'-alias');
  report.cases.push({label:'prefix-'+base.family,aliases:check(r)});
  assert.equal(r.ast().word.blocks.at(-1).text,append.text);
  r.close();
});

const formatting=(scale,width)=>'<w:p><w:r><w:rPr><w:w w:val="'+scale+'"/><w:position w:val="-3pt"/><w:sz w:val="12pt"/></w:rPr><w:t>Measure</w:t></w:r></w:p>'+
  '<w:tbl><w:tblPr><w:tblW w:type="pct" w:w="'+width+'"/></w:tblPr><w:tblGrid><w:gridCol w:w="2040"/></w:tblGrid>'+
  '<w:tr><w:tc><w:tcPr><w:tcW w:w="'+width+'" w:type="pct"/></w:tcPr>'+paragraph('Width')+'</w:tc></w:tr></w:tbl>';
for(const [base,target] of [[S,T],[T,S]])test('MC-06 '+base.family+' conversion, scoped settings, measures, percentages, drawings and mathematical markup',async()=>{
  const sample=variant(base,p=>{
    settings(p,base,base.w);
    insert(p,formatting(...(base===T?['125','1251']:['125%','25.02%']))+math(base.m));
  });
  const label=base.family+'-to-'+target.family;
  const s=open(base.name,sample);
  const values=doc=>{
    const run=doc.ast().word.blocks[0].runs[0];
    return [run.text,run.scaling,run.position,run.fontSize,doc.ast().word.settings.view.zoomPercent,doc.ast().word.blocks[1].width];
  };
  const expected=['Measure',125,-3,12,100,{type:'percent',value:25.02}];
  assert.deepEqual(values(s),expected);
  edit(s,append);
  const {report:preview,bytes}=await plan(s,target,label,true);
  const main=preview.parts.find(p=>p.part===brief);
  assert.equal(main.disposition,'convert');
  assert.equal(main.normalizedValues,base===T?5:0);
  assert.equal(preview.parts.find(p=>p.part==='parts/options.xml').disposition,'convert');
  const result=unzipSync(bytes);
  const xml=strFromU8(result[brief]);
  assert.ok(xml.includes('w:conformance="'+target.family+'"'));
  assert.ok(xml.includes('xmlns:m="'+target.m+'"'));
  assert.ok(xml.includes('w:w w:val="125%"'));
  assert.equal(xml.split('w:w="25.02%"').length-1,2);
  assert.ok(xml.includes('w:val="-3pt"')&&xml.includes('w:val="12pt"'));
  if(base===T){
    assert.match(xml,/<w:b w:val="true"/u);
    assert.match(xml,/<w:textInput>.*?<w:default w:val="on"/u);
    assert.match(xml,/<w:checkBox>.*?<w:default w:val="true"/u);
    assert.deepEqual(result['media/calibration.png'],unzipSync(sample)['media/calibration.png']);
    assert.ok(xml.includes('xmlns:a="'+target.a+'"'));
  }
  assert.ok(strFromU8(result['parts/options.xml']).includes(target.w));
  writeFileSync(join(output,label+'.docx'),bytes);
  const r=open(label+'.docx',readFileSync(join(output,label+'.docx')));
  assert.deepEqual(values(r),expected);
  assert.equal(r.ast().word.blocks.at(-1).text,append.text);
  const families=inspectFamilies(r);
  assert.equal(families.family,target.family);
  assert.deepEqual(families.foreign??[],[]);
  assert.deepEqual(families.diagnostics,[]);
  assert.deepEqual(r.ast().container.missingTargets,[]);
  assert.ok(r.ast().container.relationshipSets.flatMap(set=>set.relationships).some(link=>link.type===target.r+'/hyperlink'
    &&link.target==='https://example.org/canal#service'));
  const schema=await r.validateSchema();
  assert.equal(schema.issueCount,0);
  assert.ok(schema.checkedParts>=2);
  report.cases.push({label,sha256:hash(bytes),families,values:values(r),checked:schema.checkedParts,issues:schema.issueCount});
  r.close();s.close();
});
test('MC-06 legacy VML, unrepresentable enumeration and invalid input cannot publish converted bytes',async()=>{
  for(const [label,name,bytes,reason,match] of [
    ['vml','docx-67-overlay-vml.docx',read('docx-67-overlay-vml.docx'),'legacy-markup',/vml/u],
    ['left',T.name,variant(T,p=>insert(p,'<w:p><w:pPr><w:jc w:val="left"/></w:pPr></w:p>')),'target-schema',/left/u],
    ['invalid-length',T.name,variant(T,p=>insert(p,'<w:p><w:r><w:rPr><w:sz w:val="12px"/></w:rPr><w:t>bad</w:t></w:r></w:p>')),'source-schema',/12px/u],
  ]){
    const s=open(name,bytes);
    const outcome=await plan(s,S,label,false);
    assert.ok(outcome.report.issues.some(i=>i.part===brief&&i.reason===reason&&match.test(i.detail)),label);
    assert.equal(hash(s.save()),hash(bytes));
    assert.equal(outcome.report.parts.find(p=>p.part===brief).disposition,'blocked');
    s.close();
  }
});

for(const [base,target] of [[T,S],[S,T]])test('MC-07 '+base.family+' aliases, default, signed lengths, scaling and overflow with target-schema revalidation',async()=>{
  const truth=['true','1',...(base===T?['on']:[])];
  const falsehood=['false','0',...(base===T?['off']:[])];
  const vals=[...truth,...falsehood,'present','absent'];
  const sizes=['12pt','1pc','1pi','24'];
  const inputs=vals.map((flag,i)=>({flag,size:sizes[i%4],position:i%2?'-3pt':'-6',scale:base===T&&i%2?'125':'125%'}));
  const run=({flag,size,position,scale},i)=>'<w:p><w:r><w:rPr>'+
    (flag==='absent'?'':flag==='present'?'<w:b/>':'<w:b w:val="'+flag+'"/>')+
    '<w:w w:val="'+scale+'"/><w:position w:val="'+position+'"/><w:sz w:val="'+size+'"/></w:rPr><w:t>R'+i+'</w:t></w:r></w:p>';
  const input=variant(base,p=>insert(p,inputs.map(run).join('')));
  const s=open(base.name,input);
  const check=doc=>{
    const visible=doc.ast().word.blocks.slice(0,inputs.length).map(p=>{
      const run=p.runs[0];
      return [run.bold,run.fontSize,run.position,run.scaling];
    });
    assert.deepEqual(visible,inputs.map(({flag})=>[flag==='absent'?undefined:truth.includes(flag)||flag==='present',12,-3,125]));
    return visible;
  };
  check(s);
  edit(s,{kind:'word.setRunFormat',paragraphId:s.ast().word.blocks[0].id,startOffset:0,endOffset:2,format:{italic:true}});
  const r=persist(s,'lexical-'+base.family);
  check(r);
  const status=await r.validateSchema();
  assert.equal(status.issueCount,0,JSON.stringify(status.issues.slice(0,3)));
  const result=await plan(r,target,'lexical-'+base.family,true);
  const cold=open('converted.docx',result.bytes);
  const values=check(cold);
  assert.equal(cold.ast().word.blocks[0].runs[0].italic,true);
  const validation=await cold.validateSchema();
  assert.equal(validation.issueCount,0);
  const invalid=[
    {flag:'absent',size:'-1pt',position:'-3pt',scale:'601%'},
    {flag:'absent',size:'99999999999999999999999pt',position:'99999999999999999999999pt',scale:'99999999999999999999999%'},
    {flag:'absent',size:'1e2',position:'3e0',scale:'-1%'},
    ...(base===S?[{flag:'on',size:'12pt',position:'-3pt',scale:'125'},{flag:'off',size:'12pt',position:'-3pt',scale:'125'}]:[]),
  ];
  const bad=open('invalid.docx',variant(base,p=>insert(p,invalid.map(run).join(''))));
  const errors=await bad.validateSchema();
  assert.ok(errors.issueCount>0);
  const rejected=bad.ast().word.blocks.slice(0,invalid.length).map(p=>p.runs[0]);
  assert.ok(rejected.every(r=>r.scaling===undefined&&r.bold===undefined));
  assert.ok(rejected.slice(0,3).every(r=>r.fontSize===undefined));
  assert.ok(rejected.slice(1,3).every(r=>r.position===undefined));
  await plan(bad,target,'invalid-lexical-'+base.family,false);
  report.cases.push({label:'lexical-'+base.family,inputs,values,target:target.family,output:hash(result.bytes),
    checked:validation.checkedParts,issues:validation.issueCount,invalid,invalidIssues:errors.issueCount});
  bad.close();cold.close();r.close();
});
