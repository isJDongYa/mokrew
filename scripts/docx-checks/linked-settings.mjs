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
import { buildId, installed } from '../document-check.mjs';
// PT-13/15/18/19. Relationships observed in original packages and controls
// derived in memory. Ordinary open, edit, save and reopen remain offline.
import assert from 'node:assert/strict';
import {channel} from 'node:diagnostics_channel';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8,strToU8} from 'fflate';
import {SaxesParser} from 'saxes';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { parseWordMergeTable } = await installed('growth.document.docx/dist/engine/docxRuntime/wordMailMergeSource.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { OOXML_NAMESPACE: ns } = await installed('document/dist/opc/ooxml/namespaces.js');
import {capture,independent,astDigest,xmlDigest} from '../check-docx-compile-inputs.mjs';
import {samples,sha} from '../docx-extension-records.mjs';
import {frames,transform,letter,roster,sourceHashes,main,links,settings,settingsLinks,web,webLinks,
  relation,strict,columns,rows,chapter,description,xsl,verified,link,archive,replace,frameDocument,
  transformDocument,headerDocument,addHeader} from '../docx-linked-settings.mjs';

const [,,root,manifest,out]=process.argv;
assert.ok(root&&manifest&&out,'Expected test1, original read/write manifest and new folder');
mkdirSync(out);

const report={tree:buildId(),sources:sourceHashes,original:[],controls:[],sockets:0,tables:[]};
const ledger=samples(root,manifest);
const read=name=>verified(name,readFileSync(join(root,'__echoink_document_fixtures__','docx',name)));
const types='[Content_Types].xml';
const webType='application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml';
const peer=channel('net.client.socket'),socket=()=>{report.sockets++};
const merge=doc=>doc.ast().word.settings.mailMerge;
const settingsOf=doc=>doc.ast().word.settings;
const frame=doc=>doc.ast().container.auxiliary.frameset;
const issues=(doc,role)=>settingsOf(doc).diagnostics?.filter(x=>x.role===role)??[];
const data=doc=>doc.ast().word.mailMergeSource;
const command={kind:'word.insertParagraph',text:'Check web and merge settings.'};

function index(){
  const counts={webSettings:0,frame:0,transform:0,mailMergeHeaderSource:0};
  for(const sample of ledger){
    const original=sample.read(),doc=open(sample.name,original);
    try{
      const {container,word}=doc.ast();
      const family=sample.family==='strict'?strict:relation;
      const namespace=family===strict?ns.strictWordprocessingml:ns.wordprocessingml;
      const found=[];
      for(const set of container.relationshipSets)for(const item of set.relationships){
        const role=item.type.split('/').at(-1);
        if(!Object.hasOwn(counts,role))continue;
        assert.equal(item.type,family+'/'+role);
        counts[role]++;
        const record={role,source:set.sourcePart,id:item.id,mode:item.targetMode,target:item.target};
        if(role==='webSettings'){
          assert.equal(set.sourcePart,sample.main);
          assert.equal(item.targetMode,'Internal');
          const part=item.resolvedTarget;
          assert.equal(container.parts.find(p=>p.path===part).contentType,webType);
          const bytes=readOoxmlArchive(original).get(part),parser=new SaxesParser({xmlns:true});
          let depth=0,encoding,frames=0;
          parser.on('opentag',element=>{
            if(depth===0)assert.deepEqual([element.uri,element.local],[namespace,'webSettings']);
            if(element.uri===namespace&&depth===1&&element.local==='encoding')
              encoding=Object.values(element.attributes).find(a=>a.uri===namespace&&a.local==='val')?.value;
            if(element.uri===namespace&&element.local==='frameset')frames++;
            depth++;
          });
          parser.on('closetag',()=>{depth--});
          parser.write(strFromU8(bytes)).close();
          assert.equal(word.webSettings.partPath,part);
          assert.equal(word.webSettings.encoding,encoding);
          assert.equal(frames,sample.id==='D075'?2:0);
          assert.equal(!!frame(doc),frames>0);
          const query=doc.read({scope:'package',id:part,limit:1}).word.part.webSettings;
          assert.equal(query.owner,'document');
          assert.equal(query.encoding,encoding);
          Object.assign(record,{part,sha256:sha(bytes),namespace,encoding:encoding??null,frames});
        }else{
          assert.equal(item.targetMode,'External');
          if(role==='frame')assert.deepEqual([sample.id,set.sourcePart,item.target],['D075',web,chapter]);
          if(role==='transform')assert.deepEqual([sample.id,set.sourcePart,item.target],['D052',settings,xsl]);
        }
        found.push(record);
      }
      if(found.length)report.original.push({id:sample.id,sha256:sample.hash,found});
    }finally{doc.close()}
  }
  assert.deepEqual(counts,{webSettings:115,frame:1,transform:1,mailMergeHeaderSource:0});
  assert.equal(report.original.filter(x=>x.found.some(v=>v.role==='webSettings')).length,115);
  report.counts=counts;
}
function persisted(key,bytes){
  const file=join(out,key+'.docx');
  writeFileSync(file,bytes,{flag:'wx'});
  const input=readFileSync(file);
  assert.equal(sha(input),sha(bytes));
  return input;
}
function cycle(name,key,bytes,check){
  const input=persisted(key+'-input',bytes),doc=open(name,input);
  const row={key,input:sha(input),writes:[]};
  try{
    const initial=doc.ast();
    const verify=(s,changed)=>{
      const active=s.ast();
      assert.equal(active.word.blocks.some(b=>b.text===command.text),changed);
      const preview=s.preview();
      assert.ok(!preview.word.blocks.some(b=>b.text?.includes('Downstream Lift Gate Procedure')));
      const outputs=Object.keys(preview.resources??{});
      assert.ok(!outputs.some(path=>[chapter,description,columns,rows,xsl,'word/external.xsl'].includes(path)));
      assert.equal(s.state().format,'docx');
      const summary=check(s);
      assert.equal(active,s.ast());
      return summary;
    };
    row.view=verify(doc,false);
    assert.ok(doc.apply(command).changed);
    const edited=doc.ast();
    assert.deepEqual(verify(doc,true),row.view);
    assert.ok(doc.undo()&&doc.ast()===initial);assert.deepEqual(verify(doc,false),row.view);
    assert.ok(doc.redo()&&doc.ast()===edited);
    const frozen=capture(doc),{bytes:outputs}=independent(frozen);
    assert.deepEqual([...frozen.xml.values()].filter(p=>p.modified).map(p=>p.path),[main]);
    const original=readOoxmlArchive(input);
    for(const [mode,output] of Object.entries(outputs)){
      const kept=persisted(key+'-'+mode,output),parts=readOoxmlArchive(kept);
      assert.deepEqual([...parts.keys()].sort(),[...original.keys()].sort());
      for(const [path,content] of parts){
        const prior=original.get(path),changed=sha(prior)!==sha(content);
        if(path===main)assert.ok(changed);
        if(!changed)continue;
        const xml=frozen.xml.get(path);
        assert.ok(xml,key+' changed opaque '+path);
        if(path!==main){
          assert.equal(mode,'full');
          assert.equal(xmlDigest(prior),xmlDigest(content));
        }
        assert.equal(xmlDigest(content),astDigest(xml.tree));
      }
      const cold=open(name,kept);
      try{
        assert.deepEqual(verify(cold,true),row.view);
        assert.deepEqual(cold.ast().container.relationshipSets,initial.container.relationshipSets);
        row.writes.push({mode,sha256:sha(kept)});
      }finally{cold.close()}
    }
  }finally{doc.close()}
  report.controls.push(row);
}
function checkFrames(doc,extended=false,expected){
  const {children,part,title,layout}=frame(doc);
  assert.deepEqual([part,title,layout,children.length],[web,'Lift gate handover','rows',2]);
  const [primary,set]=children,secondary=set.children[0];
  assert.deepEqual([primary.name,primary.size,primary.marginWidth,primary.scrollbar],['Operation log','216','12','auto']);
  assert.deepEqual([set.title,set.layout,secondary.name],['Relief team','cols','Unassigned terminal']);
  assert.equal(primary.reference.id,'rFrameLog');
  assert.equal(secondary.reference.id,'rFrameArchiveMissing');
  assert.equal(secondary.reference.targetMode,undefined);
  const {diagnostics}=doc.ast().container.auxiliary;
  const faults=diagnostics.map(item=>[item.id,item.reason]);
  assert.deepEqual(faults,[...(expected?[['rFrameLog',expected]]:[]),['rFrameArchiveMissing','missing-relationship']]);
  assert.equal(primary.reference.targetMode,expected?undefined:'External');
  if(!expected)assert.equal(primary.reference.target,chapter);
  const browser=doc.ast().word.webSettings;
  assert.equal(browser.encoding,extended?'GB18030':undefined);
  assert.equal(doc.read({scope:'package',id:web}).word.part.webSettings.encoding,browser.encoding);
  if(extended){
    assert.equal(secondary.title,'Relief archive');
    assert.deepEqual([secondary.description.id,secondary.description.target,secondary.description.targetMode],
      ['rReliefNote',description,'External']);
  }
  return {part,faults,encoding:browser.encoding,title,alternative:secondary.title,description:secondary.description?.target};
}
function frameCases(){
  const original=read(frames),copy=frameDocument(original);
  cycle(frames,'frame-source',original,s=>checkFrames(s));
  cycle(frames,'frame-description',copy,s=>checkFrames(s,true));
  for(const [key,part,find,value,reason] of [
    ['owner',links,relation+'/webSettings',strict+'/webSettings','definition-family'],
    ['root',web,ns.wordprocessingml,ns.strictWordprocessingml,'definition-family'],
    ['wrong-root',web,/w:webSettings/gu,'w:settings','definition-root'],
    ['content',types,webType,'application/xml','definition-content-type'],
    ['linked',links,'Target="webSettings.xml"','Target="webSettings.xml" TargetMode="External"','external-definition'],
    ['duplicate',links,'</Relationships>',link('rWeb2',relation+'/webSettings','webSettings.xml',false)+'</Relationships>','ambiguous-definition'],
  ]){
    const parts=unzipSync(copy);
    replace(parts,part,find,value);
    cycle(frames,'frame-'+key,archive(parts),s=>{
      const word=s.ast().word;
      assert.equal(word.webSettings,undefined);
      assert.equal(frame(s),undefined);
      const issue=word.partDiagnostics.find(x=>x.role==='webSettings');
      assert.deepEqual([issue.part,issue.code],[main,reason]);
      return issue;
    });
  }
  for(const [key,find,value,problem] of [
    ['family',relation+'/frame',strict+'/frame','invalid-relationship'],
    ['type',relation+'/frame',relation+'/hyperlink','invalid-relationship'],
    ['internal','TargetMode="External"','TargetMode="Internal"','invalid-relationship'],
    ['uri',chapter,'https://example.invalid/%zz','invalid-external-uri'],
  ]){
    const parts=unzipSync(copy);
    replace(parts,webLinks,find,value);
    cycle(frames,'frame-'+key,archive(parts),s=>checkFrames(s,true,problem));
  }
}

function transformCases(){
  const original=read(transform);
  const check=(doc,enabled,problem)=>{
    const value=settingsOf(doc);
    assert.equal(value.flags.useXSLTWhenSaving,enabled);
    const reference=value.saveTransform;
    const diagnostics=issues(doc,'transform');
    if(problem){
      assert.equal(reference,undefined);
      assert.deepEqual(diagnostics.map(v=>[v.code,v.part,v.id]),[[problem,settings,'rTransform']]);
    }else{
      assert.deepEqual(reference,{id:'rTransform',type:relation+'/transform',target:xsl,targetMode:'External',
        solutionId:'WestReachNotice'});
      assert.deepEqual(diagnostics,[]);
    }
    return {enabled,reference,diagnostics};
  };
  cycle(transform,'transform-source',original,doc=>check(doc,undefined));
  for(const enabled of [true,false])cycle(transform,'transform-'+enabled,transformDocument(original,enabled),doc=>check(doc,enabled));
  for(const [key,find,value,problem] of [
    ['type',relation+'/transform',relation+'/image','invalid-relationship'],
    ['family',relation+'/transform',strict+'/transform','invalid-relationship'],
    ['missing','Id="rTransform"','Id="rOther"','missing-relationship'],
    ['uri',xsl,'https://example.invalid/%xz','invalid-external-uri'],
    ['internal','Target="'+xsl+'" TargetMode="External"','Target="external.xsl" TargetMode="Internal"','invalid-relationship'],
  ]){
    const parts=unzipSync(transformDocument(original));
    replace(parts,settingsLinks,find,value);
    if(key==='internal'){
      parts['word/external.xsl']=strToU8('<xsl:stylesheet version="1.0" xmlns:xsl="http://www.w3.org/1999/XSL/Transform"/>');
      replace(parts,types,'</Types>','<Override PartName="/word/external.xsl" ContentType="application/xml"/></Types>');
    }
    cycle(transform,'transform-'+key,archive(parts),doc=>check(doc,true,problem));
  }
}

const mapping='First Name';
function tableChecks(){
  const recipients=read(roster);
  const split=recipients.indexOf(10)+1;
  assert.ok(split>1);
  // Separately supplied, read-only test files. The external URI is never an
  // instruction to fetch a resource. No recipient rows are logged.
  const header=recipients.subarray(0,split),body=recipients.subarray(split);
  const table=parseWordMergeTable(Buffer.concat([header,body]),roster);
  assert.equal(table.columns.length,13);
  assert.equal(table.records.length,4);
  assert.deepEqual(table.columns.slice(0,3),['Recipient','Given','Family']);
  report.tables.push({header:sha(header),body:sha(body),columns:table.columns.length,records:table.records.length});
  for(const [problem,title] of [['missing',','],['duplicate','Recipient,Recipient'],['short','Recipient,Given']]){
    assert.throws(()=>parseWordMergeTable(Buffer.concat([Buffer.from(title+'\n'),body]),roster),/named columns/u);
    report.tables.push({problem,rejected:true});
  }
  const session=open(letter,read(letter));
  let embedded;
  try{
    assert.ok(session.apply({kind:'word.setMailMergeSource',sourceName:roster,dataBase64:recipients.toString('base64')}).changed);
    const mappings={...data(session).mappings,[mapping]:'Given','Last Name':'Family'};
    assert.ok(session.apply({kind:'word.setMailMergeMappings',mappings}).changed);
    embedded=session.save();
  }finally{session.close()}
  for(const key of ['equal','column','name','internal']){
    const parts=unzipSync(embedded);
    addHeader(parts);
    if(key==='internal'){
      const path='word/mailMerge/columns.csv';
      parts[path]=header;
      replace(parts,types,'</Types>','<Override PartName="/'+path+'" ContentType="text/csv"/></Types>');
      replace(parts,settingsLinks,'Target="'+columns+'" TargetMode="External"',
        'Target="mailMerge/columns.csv" TargetMode="Internal"');
    }
    const pair='<w:mappedName w:val="First Name"/><w:column w:val="1"/>';
    if(key==='column'||key==='name')replace(parts,settings,pair,pair.replace('val="1"','val="'+(key==='column'?15:2)+'"'));
    cycle(letter,'header-mapped-'+key,archive(parts),doc=>{
      const info=merge(doc),source=data(doc);
      assert.equal(source.kind,'table');
      assert.deepEqual(source.columns,table.columns);
      assert.deepEqual(source.records,table.records);
      assert.equal(source.mappings[mapping],'Given');
      assert.equal(sha(doc.readPart(info.dataSourcePartPath)),sha(recipients));
      assert.equal(info.odso.sourcePartPath,info.dataSourcePartPath);
      const index=info.odso.fieldMappings.findIndex(m=>m.mappedName===mapping);
      assert.ok(index>=0);
      if(key==='internal'){
        assert.equal(info.headerSource,undefined);
        assert.equal(info.headerSourcePartPath,'word/mailMerge/columns.csv');
        assert.equal(sha(doc.readPart(info.headerSourcePartPath)),sha(header));
        assert.deepEqual(issues(doc,'mailMergeHeaderSource').map(i=>i.code),['invalid-relationship']);
      }else{
        assert.equal(info.headerSource.target,columns);
        assert.equal(info.headerSourcePartPath,undefined);
      }
      const problems=source.headerProblems??[];
      assert.deepEqual(problems,key==='column'?[{field:index,column:15,reason:'missing-column'}]:
        key==='name'?[{field:index,column:2,reason:'different-name'}]:[]);
      return {problems,external:info.headerSource?.id,internal:info.headerSourcePartPath,
        count:source.records.length,field:index,column:info.odso.fieldMappings[index].column};
    });
  }
}

function headerCases(){
  const copy=headerDocument(read(letter));
  const check=(doc,problem)=>{
    const info=merge(doc);
    assert.deepEqual(info.dataSource,{id:'rId88',type:relation+'/mailMergeSource',target:rows,targetMode:'External'});
    assert.deepEqual(data(doc),{kind:'external',sourceName:'rows.csv'});
    assert.equal(info.headerSourcePartPath,undefined);
    assert.equal(info.odso.firstRowHeader,false);
    assert.deepEqual(info.odso.fieldMappings.map(m=>[m.name,m.mappedName,m.column]),[['Recipient','Unique',0]]);
    const faults=issues(doc,'mailMergeHeaderSource');
    if(problem){
      assert.equal(info.headerSource,undefined);
      assert.deepEqual(faults.map(f=>[f.id,f.part,f.code]),[['rHeader',settings,problem]]);
    }else{
      assert.deepEqual(info.headerSource,{id:'rHeader',type:relation+'/mailMergeHeaderSource',target:columns,targetMode:'External'});
      assert.deepEqual(faults,[]);
    }
    const fields=doc.read({scope:'fields'}).word;
    assert.equal(fields.mailMergeSource.kind,'external');
    assert.ok(!JSON.stringify(fields).includes('example.invalid'));
    return {header:info.headerSource,source:info.dataSource,mappings:info.odso.fieldMappings,faults};
  };
  cycle(letter,'header-external',copy,check);
  for(const [key,find,value,problem] of [
    ['type',relation+'/mailMergeHeaderSource',relation+'/mailMergeSource','invalid-relationship'],
    ['family',relation+'/mailMergeHeaderSource',strict+'/mailMergeHeaderSource','invalid-relationship'],
    ['uri',columns,'https://example.invalid/%zz','invalid-external-uri'],
    ['owner',link('rHeader',relation+'/mailMergeHeaderSource',columns),'','missing-relationship'],
    ['missing','Id="rHeader"','Id="rAbsent"','missing-relationship'],
  ]){
    const parts=unzipSync(copy);
    replace(parts,settingsLinks,find,value);
    if(key==='owner')replace(parts,links,'</Relationships>',find+'</Relationships>');
    cycle(letter,'header-'+key,archive(parts),s=>check(s,problem));
  }
  tableChecks();
}

async function strictControl(){
  const sample=ledger.find(x=>x.id==='D133');
  const source=unzipSync(sample.read());
  const target='word/view/browser.xml',owner='word/controls/metadata.xml';
  const strictWord=ns.strictWordprocessingml;
  const rels=inner=>strToU8('<Relationships xmlns="'+ns.relationships+'">'+inner+'</Relationships>');
  const declaration=' xmlns:w="'+strictWord+'" xmlns:r="'+strict+'"';
  replace(source,main,ns.wordprocessingml,strictWord);
  replace(source,'_rels/.rels',relation,strict);
  replace(source,types,'</Types>','<Override PartName="/'+target+'" ContentType="'+webType+'"/>'+
    '<Override PartName="/'+owner+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>');
  source[links]=rels(link('rBrowser',strict+'/webSettings','view/browser.xml',false)+
    link('rMetadata',strict+'/settings','controls/metadata.xml',false));
  source[target]=strToU8('<w:webSettings'+declaration+'><w:frameset><w:frameLayout w:val="cols"/>'+
    '<w:frame><w:name w:val="Archive"/><w:sourceFileName r:id="rArchive"/></w:frame></w:frameset>'+
    '<w:encoding w:val="UTF-8"/></w:webSettings>');
  source['word/view/_rels/browser.xml.rels']=rels(link('rArchive',strict+'/frame',chapter));
  source[owner]=strToU8('<w:settings'+declaration+'><w:mailMerge><w:mainDocumentType w:val="formLetters"/>'+
    '<w:dataType w:val="textFile"/><w:dataSource r:id="rRows"/><w:headerSource r:id="rTitle"/></w:mailMerge>'+
    '<w:useXSLTWhenSaving w:val="false"/><w:saveThroughXslt r:id="rSheet"/></w:settings>');
  source['word/controls/_rels/metadata.xml.rels']=rels(link('rRows',strict+'/mailMergeSource',rows)+
    link('rTitle',strict+'/mailMergeHeaderSource',columns)+link('rSheet',strict+'/transform',xsl));
  const payload=archive(source),doc=open(sample.name,payload);
  try{
    const status=doc.ast().word;
    assert.equal(status.documentFamily,'strict');
    assert.deepEqual((await doc.validateSchema()).issues,[]);
    cycle(sample.name,'strict-relocated',payload,s=>{
        const browser=s.ast().word.webSettings,info=settingsOf(s),links=merge(s);
        assert.deepEqual([browser.partPath,browser.encoding],[target,'UTF-8']);
        assert.equal(frame(s).children[0].reference.targetMode,'External');
        assert.equal(frame(s).children[0].reference.target,chapter);
        assert.equal(info.partPath,owner);
        assert.deepEqual([links.headerSource.target,links.dataSource.target],[columns,rows]);
        assert.equal(info.saveTransform.target,xsl);
        assert.equal(info.flags.useXSLTWhenSaving,false);
        return {target,owner,frame:frame(s).children[0].reference.id,transform:info.saveTransform,
          header:links.headerSource,data:links.dataSource};
    });
  }finally{doc.close()}
}

peer.subscribe(socket);
try{
  frameCases();transformCases();headerCases();
  await strictControl();
  index();
  assert.equal(report.sockets,0);
  assert.equal(report.tree,buildId());
  for(const name of Object.keys(sourceHashes))read(name);
}finally{
  peer.unsubscribe(socket);
  writeFileSync(join(out,'linked-settings.json'),JSON.stringify(report,null,2)+'\n',{flag:'wx'});
}
console.log(report.counts,report.controls.length+' dual-writer cases; no outgoing sockets.');
