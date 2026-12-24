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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {readdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {SaxesParser} from 'saxes';

const checkFiles = documentCheck('docx', 'main-parts');
const { createDocxDocumentSession: open,inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const { fixtures: source, output: out } = checkFiles;
const read=name=>readFileSync(join(source,name)),sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const output={build:buildId(),sources:{},inventory:[],rejected:[],variants:[],history:[]};
const strict='docx-37-canal-service-notice-strict.docx',ledger='docx-36-north-weir-package-ledger.docx';
const glossary='docx-40-field-register.docx';
const strictW='http://purl.oclc.org/ooxml/wordprocessingml/main',looseW='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const strictR='http://purl.oclc.org/ooxml/officeDocument/relationships/',looseR='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const types='[Content_Types].xml',rels='_rels/.rels',main='brief.xml',document='word/document.xml';
const mime='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const identities={
  [mime+'document.main+xml']:'document',[mime+'template.main+xml']:'template',
  'application/vnd.ms-word.document.macroEnabled.main+xml':'macroDocument',
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml':'macroTemplate',
};
const bodyMime=mime+'document.main+xml';
const tag=(id,type,target,mode='')=>'<Relationship Id="'+id+'" Type="'+type+'" Target="'+target+'"'+mode+'/>';
const relationships=links=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+links+'</Relationships>';
const text=(parts,path)=>Buffer.from(parts[path]).toString();
const patch=(parts,path,old,replacement)=>{
  const value=text(parts,path),updated=value.replace(old,replacement);
  assert.notEqual(updated,value,'expected source fragment at '+path);
  parts[path]=Buffer.from(updated);
};
const override=(parts,path,contentType)=>patch(parts,types,'</Types>','<Override PartName="/'+path+'" ContentType="'+contentType+'"/></Types>');
const variant=(name,label,change)=>{
  const bytes=read(name),parts=unzipSync(bytes);
  output.sources[name]=sha(bytes);
  change(parts);
  const data=Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
  output.variants.push({name,label,hash:sha(data)});
  return data;
};
const reject=(name,action,pattern)=>{
  assert.throws(action,error=>{
    assert.match(error.message,pattern,name);
    output.rejected.push({name,code:error.code,message:error.message});
    return true;
  });
};
after(()=>{
  writeFileSync(join(out,'verification.json'),JSON.stringify(output,null,2)+'\n');
  for(const [name,digest] of Object.entries(output.sources))assert.equal(sha(read(name)),digest);
});

// The independent XML reader inspects the compiled package, without relying on
// a conventional filename, prefix or the editor's interpretation of sections.
function inspectMain(bytes) {
  const decoder=new TextDecoder(bytes[0]===0xfe||bytes[0]===0?'utf-16be':bytes[0]===0xff||bytes[1]===0?'utf-16le':'utf-8');
  const parser=new SaxesParser({xmlns:true}),stack=[],children=[],sectionHeaders=[];
  let uri,bodies=0,breaks=0;
  parser.on('opentag',node=>{
    if(!stack.length){
      assert.equal(node.local,'document');uri=node.uri;
      assert.ok(uri===strictW||uri===looseW);
    }
    if(stack.length===1&&node.local==='body'&&node.uri===uri)bodies++;
    if(stack.length===2&&stack.at(-1)==='body'&&node.uri===uri)children.push(node.local);
    if(stack.join('/')==='document/body/p/pPr'&&node.local==='sectPr'&&node.uri===uri)breaks++;
    if(node.local==='headerReference'&&node.uri===uri&&stack.at(-1)==='sectPr'){
      const id=Object.values(node.attributes).find(a=>a.local==='id')?.value;
      sectionHeaders.push({owner:stack.at(-2),id});
    }
    stack.push(node.local);
  });
  parser.on('closetag',()=>stack.pop());
  parser.write(decoder.decode(bytes)).close();
  assert.equal(bodies,1);
  if(children.includes('sectPr'))assert.equal(children.indexOf('sectPr'),children.length-1);
  return {uri,children,breaks,sectionHeaders};
}

test('PT-10 independently locate the main document and final section in every opened package',()=>{
  for(const name of readdirSync(source).filter(n=>/\.do[tc][xm]$/iu.test(n)&&!n.startsWith('~$')).sort()){
    const bytes=read(name);
    output.sources[name]=sha(bytes);
    if(inspectDocxContainer(bytes).kind!=='ooxml')continue;
    if(['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'].includes(name)){
      reject(name,()=>open(name,bytes),/ZIP (central directory|checksum)/u);continue;
    }
    const s=open(name,bytes);
    try{
      const {container,word,mainPart}=s.ast();
      const {relationshipSets,contentType,identity,documentPart}=container;
      const links=relationshipSets.find(set=>set.sourcePart==='').relationships
        .filter(link=>[strictR+'officeDocument',looseR+'officeDocument'].includes(link.type));
      assert.equal(links.length,1,name);
      const [link]=links;
      assert.equal(link.targetMode,'Internal');
      assert.equal(link.resolvedTarget,documentPart);
      assert.equal(word.documentPart,documentPart);
      assert.equal(mainPart.path,documentPart);
      assert.equal(identity,identities[contentType]);
      const {uri,children,breaks}=inspectMain(s.readPart(documentPart));
      const family=uri===strictW?'strict':'transitional';
      assert.equal(word.documentFamily,family);
      assert.equal(s.read({scope:'package'}).word.standard.profile,family);
      assert.equal(link.type,(uri===strictW?strictR:looseR)+'officeDocument');
      assert.equal(word.sections.length,breaks+1,name);
      assert.equal(word.sections.at(-1).endBlockIndex,word.blocks.length,name);
      assert.equal(children.at(-1),'sectPr',name);
      const associated=relationshipSets.find(set=>set.sourcePart===documentPart)?.relationships??[];
      const role=key=>associated.find(r=>r.type===(uri===strictW?strictR:looseR)+key)?.resolvedTarget;
      const definitions={styles:role('styles'),numbering:role('numbering'),glossary:role('glossaryDocument'),
        companion:associated.find(r=>r.type==='http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects')?.resolvedTarget};
      assert.equal(word.styleSheet?.partPath,definitions.styles,name);
      assert.equal(word.numbering?.partPath,definitions.numbering,name);
      assert.equal(word.styleCompanions?.[0]?.partPath,definitions.companion,name);
      output.inventory.push({name,documentPart,identity,contentType,family,mainRelationship:link.id,
        blocks:word.blocks.length,final:children.at(-1),breaks,...definitions});
    } finally {s.close()}
  }
  assert.ok(output.inventory.length>=150);
  assert.ok(output.inventory.some(o=>o.documentPart==='manuscript/pages/field-ledger.xml'));
  assert.ok(output.inventory.some(o=>o.documentPart===main));
  assert.equal(new Set(output.inventory.map(r=>r.identity)).size,4);
});

test('PT-10 reject ambiguous package relationships, invalid body and invalid final section order',()=>{
  const original=read(strict),base=open(strict,original),initial=base.ast();
  const duplicate=(parts,namespace)=>{
    parts['other.xml']=parts[main];
    override(parts,'other.xml',bodyMime);
    patch(parts,rels,'</Relationships>',tag('rOther',namespace+'officeDocument','other.xml')+'</Relationships>');
  };
  const mainLink=strictR+'officeDocument';
  for(const [label,change,reason] of [
    ['foreign-suffix',p=>patch(p,rels,mainLink,'urn:foreign/officeDocument'),/relationship is missing/u],
    ['secondary-alternative',p=>duplicate(p,strictR),/multiple officeDocument/u],
    ['mixed-duplicate',p=>duplicate(p,looseR),/multiple officeDocument/u],
    ['external-main',p=>patch(p,rels,'Target="brief.xml"','Target="brief.xml" TargetMode="External"'),/must be internal/u],
    ['dangling-main',p=>patch(p,rels,'Target="brief.xml"','Target="absent.xml"'),/target is missing/u],
    ['foreign-mime',p=>patch(p,types,bodyMime,mime+'glossary+xml'),/main part content type/u],
    ['invalid-root',p=>patch(p,main,/w:document/gu,'w:glossaryDocument'),/root.*document/u],
    ['invalid-namespace',p=>patch(p,main,strictW,'urn:unrelated'),/invalid namespace/u],
    ['missing-body',p=>patch(p,main,/w:body/gu,'w:other'),/body is missing/u],
    ['duplicate-body',p=>patch(p,main,'</w:document>','<w:body/></w:document>'),/multiple bodies/u],
    ['second-final',p=>patch(p,main,'</w:body>','<w:sectPr/></w:body>'),/multiple final sectPr/u],
    ['late-paragraph',p=>patch(p,main,'</w:body>','<w:p/></w:body>'),/follows.*sectPr/u],
    ['late-control',p=>patch(p,main,'</w:body>','<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:body>'),/follows.*sectPr/u],
  ]){
    const input=variant(strict,label,change);
    reject(label,()=>open(strict,input),reason);
    if(label!=='secondary-alternative'&&label!=='mixed-duplicate')
      reject(label+'-compile',()=>compileDocxArchive(initial,readOoxmlArchive(input)),
        label==='invalid-root'||label==='invalid-namespace'||label.includes('body')||label.includes('final')||label.startsWith('late-')
          ? /main XML does not match/u:reason);
    assert.strictEqual(base.ast(),initial);
    assert.deepEqual(base.serialize(),original);
  }
  base.close();
});

function verifyCycle(name,label,bytes,commands,inspect) {
  const s=open(name,bytes);
  const commit={label,name,initial:inspect(s,0),history:[]};
  try{
    for(const [i,command] of commands.entries()){
      const before=s.ast(),receipt=s.apply(command);
      assert.equal(receipt.changed,true);
      const after=s.ast(),actual=inspect(s,i+1);
      assert.ok(s.undo());assert.strictEqual(s.ast(),before);
      assert.deepEqual(inspect(s,i),i?commit.history.at(-1).snapshot:commit.initial);
      assert.ok(s.redo());assert.strictEqual(s.ast(),after);
      assert.deepEqual(inspect(s,i+1),actual);
      const incremental=s.serialize(),full=compileDocxArchive(after,readOoxmlArchive(bytes),'full');
      for(const compiled of [incremental,full]){
        const cold=open(name,compiled);
        try{assert.deepEqual(inspect(cold,i+1),actual)}finally{cold.close()}
      }
      commit.history.push({kind:command.kind,parts:receipt.changedParts,snapshot:actual,
        incremental:sha(incremental),full:sha(full)});
    }
    const saved=s.save(),cold=open(name,saved);
    try {assert.deepEqual(inspect(cold,commands.length),commit.history.at(-1).snapshot)}
    finally{cold.close()}
    assert.equal(s.state().dirty,false);
    commit.saved=sha(saved);
    output.history.push(commit);
  } finally {s.close()}
}

const paragraph=text=>'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>';
const append={kind:'word.insertParagraph',text:'Appended'};
test('WM-01 interleaved blocks, paragraph breaks, inherited and explicit header ownership',()=>{
  for(const family of ['strict','transitional']){
    const w=family==='strict'?strictW:looseW,r=family==='strict'?strictR:looseR;
    const bytes=variant(strict,'block-order-'+family,parts=>{
      if(family!=='strict')patch(parts,rels,strictR+'officeDocument',r+'officeDocument');
      const header=(type,id)=>'<w:headerReference w:type="'+type+'" r:id="'+id+'"/>';
      const first='<w:sectPr>'+header('default','rOne')+header('first','rFirst')+'<w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
      const last='<w:sectPr>'+header('first','rOverride')+'<w:pgSz w:w="14400" w:h="16560"/></w:sectPr>';
      const table='<w:tbl><w:tblGrid><w:gridCol w:w="800"/></w:tblGrid><w:tr><w:tc>'+paragraph('Cell')+'</w:tc></w:tr></w:tbl>';
      const control='<w:sdt><w:sdtPr><w:id w:val="500"/></w:sdtPr><w:sdtContent>'+paragraph('Control')+'</w:sdtContent></w:sdt>';
      const revision='<w:ins w:id="40" w:author="Reviewer">'+paragraph('Inserted')+'</w:ins>';
      const split='<w:p><w:pPr>'+first+'</w:pPr><w:r><w:t>Break</w:t></w:r></w:p>';
      parts[main]=Buffer.from('<w:document xmlns:w="'+w+'" xmlns:r="'+r.slice(0,-1)+'"><w:body>'+
        paragraph('Intro')+table+control+revision+split+paragraph('Closing')+last+
        '<v:trace xmlns:v="urn:source-extension"/></w:body></w:document>');
      const refs=[];
      for(const [id,title] of [['rOne','Inherited'],['rFirst','Removed first'],['rOverride','Own first']]){
        const path='stories/'+id+'.xml';
        refs.push(tag(id,r+'header',path));
        override(parts,path,mime+'header+xml');
        parts[path]=Buffer.from('<w:hdr xmlns:w="'+w+'">'+paragraph(title)+'</w:hdr>');
      }
      parts['_rels/brief.xml.rels']=Buffer.from(relationships(refs.join('')));
    });
    verifyCycle(strict,'WM-01-'+family,bytes,[append,{kind:'word.deleteSectionBreak',sectionId:'word:section:0'}],(s,step)=>{
      const {word,container}=s.ast(),merged=step===2;
      const blocks=word.blocks.map(b=>b.type==='table'?b.rows[0].cells[0].blocks[0].text:b.text);
      assert.deepEqual(blocks,['Intro','Cell','Control','Inserted','Break','Closing',...(step?['Appended']:[])]);
      assert.equal(word.blocks[2].parentContentControlId,word.contentControls[0].contentControlId);
      assert.equal(word.blocks[3].reviewContainers[0].id,'40');
      const sections=word.sections.map(sec=>[sec.startBlockIndex,sec.endBlockIndex,sec.pageLayout.width,
        sec.headers.map(h=>[h.type,h.partPath,h.editableText,h.inherited])]);
      const final=[merged?0:5,blocks.length,720,[['default','stories/rOne.xml','Inherited',!merged],
        ['first','stories/rOverride.xml','Own first',false]]];
      assert.deepEqual(sections,merged?[final]:[[0,5,612,[['default','stories/rOne.xml','Inherited',false],
        ['first','stories/rFirst.xml','Removed first',false]]],final]);
      const raw=s.readPart(main),xml=inspectMain(raw);
      assert.deepEqual(xml.children,['p','tbl','sdt','ins','p','p',...(step?['p']:[]),'sectPr']);
      assert.equal(xml.breaks,merged?0:1);
      assert.ok(raw.toString().includes('urn:source-extension'));
      const links=container.relationshipSets.find(r=>r.sourcePart===main).relationships;
      for(const head of xml.sectionHeaders){
        const link=links.find(l=>l.id===head.id);
        assert.equal(link.type,r+'header');
        assert.equal(link.targetMode,'Internal');
        assert.ok(s.readPart(link.resolvedTarget).length);
      }
      assert.deepEqual(xml.sectionHeaders.map(h=>h.owner+':'+h.id).sort(),merged?
        ['body:rOne','body:rOverride']:['body:rOverride','pPr:rFirst','pPr:rOne']);
      return {blocks,sections,xml};
    });
  }
});

test('PT-10 retain mixed declarations and unrelated XML, resolve by URI when filenames and prefixes differ',()=>{
  const mixed=variant(strict,'mixed-main-family',parts=>{
    patch(parts,rels,strictR+'officeDocument',looseR+'officeDocument');
    patch(parts,main,'<w:body>','<t:body xmlns:t="'+looseW+'">');
    patch(parts,main,'</w:body>','</t:body>');
    patch(parts,main,'<w:document ','<w:document w:conformance="transitional" ');
  });
  verifyCycle(strict,'PT-10-mixed',mixed,[append],(s,step)=>{
    const {word}=s.ast();
    assert.equal(word.documentFamily,'strict');
    const codes=word.partDiagnostics.map(d=>d.code);
    assert.deepEqual(codes,['conformance-mismatch','officeDocument-family-mismatch','word-family-mismatch']);
    assert.deepEqual(s.read({scope:'package',id:main}).word.part.diagnostics,word.partDiagnostics);
    assert.equal(word.blocks.at(-1).text===append.text,!!step);
    return {family:word.documentFamily,codes};
  });
  const decoy=variant(strict,'wrong-name-and-prefix',parts=>{
    parts[document]=Buffer.from('<d:other xmlns:d="urn:vendor"/>');
    patch(parts,rels,'<Relationship Id=',tag('rOther','urn:foreign/officeDocument',document)+'<Relationship Id=');
    patch(parts,main,/xmlns:w=|\bw:/gu,s=>s==='xmlns:w='?'xmlns:lit=':'lit:');
    patch(parts,main,/<lit:sectPr\b[\s\S]*?<\/lit:sectPr>/u,'');
  });
  verifyCycle(strict,'PT-10-prefix',decoy,[append],(s,step)=>{
    const {mainPart,word}=s.ast();
    assert.equal(mainPart.path,main);
    assert.equal(word.documentFamily,'strict');
    assert.equal(word.sections.length,1);
    assert.equal(word.sections[0].endBlockIndex,word.blocks.length);
    assert.equal(word.blocks.at(-1).text===append.text,!!step);
    assert.match(s.readPart(document).toString(),/urn:vendor/u);
    assert.ok(!inspectMain(s.readPart(main)).children.includes('sectPr'));
    return {family:word.documentFamily,documentPart:word.documentPart,blocks:word.blocks.length};
  });
  const bytes=read(ledger);
  verifyCycle(ledger,'PT-10-relative-path',bytes,[append],(s,step)=>{
    const {word}=s.ast();
    assert.equal(word.documentPart,'manuscript/pages/field-ledger.xml');
    assert.equal(word.styleSheet.partPath,'manuscript/assets/ledger-styles.xml');
    assert.equal(word.blocks.at(-1).text===append.text,!!step);
    return {main:word.documentPart,style:word.styleSheet.partPath,blocks:word.blocks.length};
  });
});

const docLinks='word/_rels/document.xml.rels',library='word/glossary/document.xml',libraryLinks='word/glossary/_rels/document.xml.rels';
const mainStyles='word/styles.xml',localStyles='word/glossary/local/styles.xml';
const mainNumbers='word/numbering.xml',localNumbers='word/glossary/lists/numbering.xml';
const mainImage='word/media/marker.png',localImage='word/glossary/media/marker.png';
const mainPicture='docx-72-berth-route.png',localPicture='docx-87-fallback-certificate.png';
const vendor='http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects';

function definitionFixture(label,mutate=()=>{}){
  return variant(glossary,label,parts=>{
    const linked=(id,kind,body,extra='')=>'<w:style w:type="'+kind+'" w:styleId="'+id+'"'+extra+'><w:name w:val="'+id+'"/>'+body+'</w:style>';
    const localStyle=(color,size)=>'<w:styles xmlns:w="'+looseW+'"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="'+size+
      '"/></w:rPr></w:rPrDefault></w:docDefaults>'+
      linked('Base','paragraph','<w:rPr><w:color w:val="'+color+'"/></w:rPr>',' w:default="1"')+
      linked('Label','paragraph','<w:basedOn w:val="Base"/><w:link w:val="LabelChar"/>')+
      linked('LabelChar','character','<w:link w:val="Label"/>')+
      linked('LoopA','paragraph','<w:basedOn w:val="LoopB"/>')+
      linked('LoopB','paragraph','<w:basedOn w:val="LoopA"/>')+'</w:styles>';
    const numbers=start=>'<w:numbering xmlns:w="'+looseW+'" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="'+looseR.slice(0,-1)+'">'+
      '<w:numPicBullet w:numPicBulletId="3"><w:pict><v:shape style="width:12pt;height:8pt"><v:imagedata r:id="rPin"/></v:shape></w:pict></w:numPicBullet>'+
      '<w:abstractNum w:abstractNumId="11"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'+
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="*"/><w:lvlPicBulletId w:val="3"/></w:lvl></w:abstractNum>'+
      '<w:num w:numId="9"><w:abstractNumId w:val="11"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="'+start+'"/>'+
      '<w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="decimal"/><w:lvlText w:val="[%1]"/></w:lvl></w:lvlOverride></w:num></w:numbering>';
    const list=(i,label)=>'<w:p><w:pPr><w:pStyle w:val="Label"/><w:numPr><w:ilvl w:val="'+i+'"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>'+label+'</w:t></w:r></w:p>';
    parts[document]=Buffer.from('<w:document xmlns:w="'+looseW+'"><w:body>'+list(0,'Main')+list(1,'Mark')+'<w:sectPr/></w:body></w:document>');
    patch(parts,library,/<w:docPartBody>[\s\S]*?<\/w:docPartBody>/u,'<w:docPartBody>'+list(0,'Library')+list(1,'Local mark')+'</w:docPartBody>');
    parts[mainStyles]=Buffer.from(localStyle('114477',22));
    parts[localStyles]=Buffer.from(localStyle('772244',32));
    parts[mainNumbers]=Buffer.from(numbers(8));
    parts[localNumbers]=Buffer.from(numbers(21));
    parts[libraryLinks]=Buffer.from(relationships(tag('rId3',looseR+'styles','local/styles.xml')+tag('rId2',looseR+'numbering','lists/numbering.xml')));
    parts['word/_rels/numbering.xml.rels']=Buffer.from(relationships(tag('rPin',looseR+'image','media/marker.png')));
    parts['word/glossary/lists/_rels/numbering.xml.rels']=Buffer.from(relationships(tag('rPin',looseR+'image','../media/marker.png')));
    override(parts,localStyles,mime+'styles+xml');
    override(parts,localNumbers,mime+'numbering+xml');
    for(const [path,name] of [[mainImage,mainPicture],[localImage,localPicture]]){
      parts[path]=read(name);
      output.sources[name]=sha(parts[path]);
      override(parts,path,'image/png');
    }
    mutate(parts);
  });
}

test('PT-11 PT-12 identical style, list and relationship IDs stay local to body or glossary',()=>{
  const bytes=definitionFixture('scoped-definitions');
  const vendorPath='word/stylesWithEffects.xml',vendorHash=sha(unzipSync(bytes)[vendorPath]);
  verifyCycle(glossary,'PT-11-12-owners',bytes,[append,{kind:'word.updateStyle',styleId:'Label',runFormat:{color:'#228855'}}],(s,step)=>{
    const {word}=s.ast(),defs=word.glossaryDefinitions;
    assert.deepEqual(word.styleCompanions,[{id:'rId4',type:vendor,owner:document,partPath:vendorPath,
      contentType:'application/vnd.ms-word.stylesWithEffects+xml',external:false}]);
    assert.equal(defs.partPath,library);
    assert.equal(defs.styleCompanions,undefined);
    const output=[];
    for(const local of [false,true]){
      const {numbering,styleSheet}=local?defs:word;
      const [first,second]=local?word.glossary[0].blocks:word.blocks;
      const picture=local?localImage:mainImage,expected=local?21:8;
      assert.equal(styleSheet.partPath,local?localStyles:mainStyles);
      assert.equal(numbering.partPath,local?localNumbers:mainNumbers);
      assert.equal(first.text,local?'Library':'Main');
      assert.equal(first.styleId,'Label');
      const color=local?'#772244':step===2?'#228855':'#114477';
      assert.equal(first.runs[0].color,color);
      assert.equal(first.runs[0].fontSize,local?16:11);
      const style=id=>styleSheet.styles.find(q=>q.id===id);
      assert.equal(style('Base').default,true);
      assert.equal(style('Label').basedOn,'Base');
      assert.equal(style('Label').linkedStyle.id,'LabelChar');
      assert.equal(style('LabelChar').linkedStyle.id,'Label');
      assert.ok(style('LoopA').inheritanceCycle&&style('LoopB').inheritanceCycle);
      const [instance]=numbering.instances,[abstract]=numbering.abstracts;
      assert.equal(first.numberingId,instance.id);
      assert.equal(instance.id,'9');
      assert.equal(instance.abstractId,abstract.id);
      assert.equal(abstract.id,'11');
      assert.equal(abstract.levels[0].levelText,'%1.');
      assert.equal(instance.overrides[0].level.levelText,'[%1]');
      assert.equal(instance.overrides[0].startOverride,expected);
      assert.equal(first.listMarker.text,'['+expected+']');
      assert.equal(numbering.pictures[0].resourceId,picture);
      assert.equal(instance.levels[1].picture.resourceId,picture);
      assert.equal(second.listMarker.resourceId,picture);
      const asset=sha(s.readPreviewResource(picture).bytes);
      assert.equal(asset,sha(read(local?localPicture:mainPicture)));
      output.push({owner:local?library:document,styles:styleSheet.partPath,numbering:numbering.partPath,
        label:first.listMarker.text,asset,resourceId:picture,style:first.styleId,color,fontSize:first.runs[0].fontSize,
        cycles:styleSheet.inheritanceCycles,linked:style('Label').linkedStyle.id});
    }
    return output;
  });
  const s=open(glossary,bytes);
  s.apply({kind:'word.updateStyle',styleId:'Label',runFormat:{color:'#228855'}});
  const parts=unzipSync(s.save());
  assert.notEqual(sha(parts[vendorPath]),vendorHash);
  assert.match(text(parts,vendorPath),/w:styleId="Label"[^>]*>[\s\S]*?<w:color w:val="228855"/u);
  output.companion={path:vendorPath,before:vendorHash,after:sha(parts[vendorPath])};
  for(const name of [library,localStyles,localNumbers,localImage])assert.equal(sha(parts[name]),sha(unzipSync(bytes)[name]));
  s.close();
});

test('PT-11 PT-12 refuse role collisions and foreign definition roots without falling back to conventional names',()=>{
  for(const role of ['styles','numbering']){
    const path=role==='styles'?mainStyles:mainNumbers;
    const key=role==='styles'?'styleSheet':'numbering';
    for(const [label,mutate,code] of [
      ['external',p=>patch(p,docLinks,'Target="'+role+'.xml"','Target="'+role+'.xml" TargetMode="External"'),'external-definition'],
      ['duplicate',p=>patch(p,docLinks,'</Relationships>',tag('dup',looseR+role,role+'.xml')+'</Relationships>'),'ambiguous-definition'],
      ['wrong-mime',p=>patch(p,types,mime+role+'+xml','application/xml'),'definition-content-type'],
      ['foreign-root',p=>patch(p,path,looseW,'urn:vendor-role'),'definition-root'],
      ['foreign-suffix',p=>patch(p,docLinks,looseR+role,'urn:vendor/'+role),undefined],
    ]){
      const bytes=definitionFixture(role+'-'+label,mutate),s=open(glossary,bytes);
      const check=doc=>{
        const {word}=doc.ast();
        assert.equal(word[key],undefined);
        assert.equal(word.glossaryDefinitions[key].partPath,role==='styles'?localStyles:localNumbers);
        assert.equal(word.glossary[0].blocks[0].listMarker.text,'[21]');
        const diagnostic=doc.read({scope:'package',id:document}).word.part.diagnostics?.find(d=>d.role===role);
        assert.equal(diagnostic?.code,code);
        assert.equal(sha(doc.readPart(path)),sha(unzipSync(bytes)[path]));
        return diagnostic;
      };
      const diagnostic=check(s);
      const old=s.ast();
      const edit=role==='styles'
        ?{kind:'word.createStyle',styleId:'Unbound',name:'Unbound',styleType:'paragraph'}
        :{kind:'word.editList',action:'set',scope:'selected',listType:'number',
          startParagraphId:old.word.blocks[0].id,endParagraphId:old.word.blocks[1].id};
      assert.throws(()=>s.apply(edit),{code:'docx-unbound-definition',role});
      assert.strictEqual(s.ast(),old);
      assert.deepEqual(check(s),diagnostic);
      s.apply(append);
      assert.ok(s.undo());assert.strictEqual(s.ast(),old);assert.ok(s.redo());
      const saved=s.save(),cold=open(glossary,saved);
      assert.deepEqual(check(cold),diagnostic);
      output.history.push({label:role+'-'+label,diagnostic,excluded:path,refused:edit.kind,saved:sha(saved)});
      cold.close();s.close();
    }
  }
  for(const [label,change] of [
    ['external-picture',p=>patch(p,'word/_rels/numbering.xml.rels','Target="media/marker.png"','Target="media/marker.png" TargetMode="External"')],
    ['unrelated-picture',p=>patch(p,'word/_rels/numbering.xml.rels',looseR+'image','urn:other/image')],
    ['wrong-picture-type',p=>patch(p,types,'PartName="/'+mainImage+'" ContentType="image/png"','PartName="/'+mainImage+'" ContentType="application/octet-stream"')],
  ]){
    const bytes=definitionFixture(label,change);
    verifyCycle(glossary,label,bytes,[append],s=>{
      const {word}=s.ast();
      assert.equal(word.numbering.pictures.length,0);
      assert.equal(word.blocks[1].listMarker.resourceId,undefined);
      assert.equal(word.glossary[0].blocks[1].listMarker.resourceId,localImage);
      const [issue]=s.read({scope:'package',id:mainNumbers}).word.part.diagnostics;
      assert.equal(issue.code,'numbering-picture-target');
      assert.equal(issue.id,'rPin');
      return issue;
    });
  }
});
