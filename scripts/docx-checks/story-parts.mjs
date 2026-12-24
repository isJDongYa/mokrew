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
import {test,after} from 'node:test';
import { readFileSync, writeFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {SaxesParser} from 'saxes';

const checkFiles = documentCheck('docx', 'story-parts');
// PT-01, PT-02, PT-04, PT-07. Verify ownership independently of flat entity IDs.
const { createDocxDocumentSession: open,inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const source=checkFiles.fixtures;
const output=checkFiles.output;

const report={build:buildId(),samples:{},inventory:[],cases:[],diagnosed:[],saved:[]};
const hash=data=>createHash('sha256').update(data).digest('hex');
function read(name){
  const b=readFileSync(join(source,name));
  report.samples[name]=hash(b);
  return b;
}
after(()=>{
  for(const [name,digest] of Object.entries(report.samples))assert.equal(hash(readFileSync(join(source,name))),digest);
  assert.equal(buildId(),report.build);
  writeFileSync(join(output,'story-parts.json'),JSON.stringify(report,null,2)+'\n');
});
const brief='brief.xml',links='_rels/brief.xml.rels',types='[Content_Types].xml';
const base='docx-67-intake-transitional.docx';
const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const strictR='http://purl.oclc.org/ooxml/officeDocument/relationships/';
const mime='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const attrs=' xmlns:w="'+w+'" xmlns:r="'+r.slice(0,-1)+'"';
const relationship=(id,role,target,mode='')=>'<Relationship Id="'+id+'" Type="'+r+role+'" Target="'+target+'"'+mode+'/>';
const relationships=items=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+items+'</Relationships>';
const p=text=>'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>';
function patch(parts,key,old,replacement){
  const raw=strFromU8(parts[key]),next=raw.replace(old,replacement);
  assert.notEqual(raw,next,key);
  parts[key]=strToU8(next);
}
function add(parts,path,type,xml){
  patch(parts,types,'</Types>','<Override PartName="/'+path+'" ContentType="'+type+'"/></Types>');
  parts[path]=strToU8(xml);
}
function variant(action){
  const parts=unzipSync(read(base));
  action(parts);
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
}
function persist(s,label,command={kind:'word.insertParagraph',text:'Local review'}){
  const original=s.serialize(),before=s.ast();
  const receipt=s.apply(command),after=s.ast();
  assert.equal(receipt.changed,true);
  assert.ok(s.undo()&&s.ast()===before);
  assert.ok(Buffer.from(s.serialize()).equals(original));
  assert.ok(s.redo()&&s.ast()===after);
  const bytes=s.save();
  s.close();
  const file=label+'.docx';
  writeFileSync(join(output,file),bytes);
  const cold=open(file,readFileSync(join(output,file)));
  report.saved.push({file,sha256:hash(bytes),command:command.kind,changed:receipt.changedParts});
  return cold;
}
const chunk=s=>s.ast().word.blocks.find(b=>b.type==='alt-chunk');
const refusal=(s,command,expression)=>{
  const before=s.ast(),bytes=s.serialize();
  assert.throws(()=>s.apply(command),expression);
  assert.equal(s.ast(),before);
  assert.ok(Buffer.from(s.serialize()).equals(bytes));
};
test('PT-01 two actual imports include one damaged part, unrelated edits leave sources byte-identical',()=>{
  for(const [name,path,type,damaged] of [
    ['docx-39-west-reach-calibration-release.docx','word/afchunk/release-note.html','text/html',false],
    ['docx-48-damaged-import.docx','word/import/a48-damaged-receipt.xml','application/xml',true]]){
    const s=open(name,read(name));
    const original=s.readPart(path);
    const check=doc=>{
      const c=chunk(doc);
      assert.equal(c.contentType,type);
      assert.equal(c.materializable,!damaged);
      assert.equal(c.partPath,path);
      assert.deepEqual(doc.readPart(path),original);
      if(damaged){
        assert.equal(c.recovery.state,'source-retained');
        assert.match(c.recovery.detail,/unclosed tag/u);
        assert.ok(doc.ast().word.partDiagnostics.some(d=>d.code==='damaged-import'&&d.target===path));
        refusal(doc,{kind:'word.materializeAltChunk',altChunkId:c.id},/cannot be materialized/u);
      }else assert.ok(c.blocks.length);
    };
    check(s);
    const result=persist(s,damaged?'retained':'html');
    check(result);
    report.cases.push({name,path,type,source:hash(original),recovery:chunk(result).recovery});
    result.close();
  }
});
const importPath='imports/source.xml',importLinks='imports/_rels/source.xml.rels';
function withImport(mutate){
  return variant(parts=>{
    patch(parts,brief,'<w:body>','<w:body><w:altChunk r:id="rImport"/>');
    patch(parts,links,'</Relationships>',relationship('rImport','aFChunk',importPath)+'</Relationships>');
    add(parts,importPath,'application/xml','<w:document'+attrs+'><w:body><w:p><w:hyperlink r:id="rDesk"><w:r><w:t>Local target</w:t></w:r></w:hyperlink></w:p></w:body></w:document>');
    parts[importLinks]=strToU8(relationships(relationship('rDesk','hyperlink','../media/calibration.png')));
    mutate?.(parts);
  });
}
test('PT-01 altChunk resolves a relative id from its own relationship part even when the main owner reuses that id',()=>{
  const s=open('internal.docx',withImport());
  const check=doc=>{
    assert.equal(chunk(doc).blocks[0].runs[0].href,'media/calibration.png');
    assert.equal(chunk(doc).materializable,false);
    assert.ok(doc.ast().word.blocks.some(b=>b.runs?.some(t=>t.href==='https://example.org/canal#service')));
  };
  check(s);
  refusal(s,{kind:'word.materializeAltChunk',altChunkId:chunk(s).id},/cannot be materialized/u);
  const saved=persist(s,'internal');
  check(saved);
  report.cases.push({name:'internal-link',owner:importPath,href:chunk(saved).blocks[0].runs[0].href});
  saved.close();
  for(const [label,mutate,code] of [
    ['external',parts=>patch(parts,links,'Target="'+importPath+'"','Target="https://example.org/skip.xml" TargetMode="External"'),'external-import'],
    ['wrong-type',parts=>patch(parts,links,r+'aFChunk','urn:vendor/aFChunk'),'invalid-import-relationship'],
    ['missing-id',parts=>patch(parts,brief,'r:id="rImport"','r:id="notThere"'),'missing-import-relationship'],
    ['missing-target',parts=>patch(parts,links,'Target="'+importPath+'"','Target="gone.xml"'),'missing-import'],
    ['broken-link',parts=>patch(parts,importLinks,'Id="rDesk"','Id="gone"'),'damaged-import'],
    ['wrong-root',parts=>{parts[importPath]=strToU8('<vendor/>')},'damaged-import'],
    ['unsupported',parts=>patch(parts,types,'PartName="/'+importPath+'" ContentType="application/xml"','PartName="/'+importPath+'" ContentType="application/octet-stream"'),'unsupported-import-type'],
  ]){
    const input=withImport(mutate);
    const doc=open('invalid.docx',input);
    const issue=doc.ast().word.partDiagnostics?.find(d=>d.code===code);
    assert.equal(issue?.part,brief,label);
    assert.ok(!chunk(doc)?.materializable);
    if(label==='wrong-type')refusal(doc,{kind:'word.materializeAltChunk',altChunkId:'word:alt-chunk:rImport'},/relationship is invalid/u);
    assert.equal(hash(doc.save()),hash(input));
    report.diagnosed.push({label,issue});
    doc.close();
  }
});

const roles=['comments','footnotes','endnotes'];
function ownerSample(mutate){
  return variant(parts=>{
    const image=strFromU8(parts[brief]).match(/<w:drawing\b[\s\S]*?<\/w:drawing>/u)[0];
    const passage=prefix=>'<w:p><w:commentRangeStart w:id="7"/><w:r><w:t>'+prefix+'</w:t></w:r>'+
      '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>'+
      '<w:r><w:footnoteReference w:id="7"/></w:r><w:r><w:endnoteReference w:id="7" w:customMarkFollows="1"/><w:t>†</w:t></w:r></w:p>';
    const ownerLinks=prefix=>roles.map(role=>relationship('r'+role,role,prefix+role+'.xml')).join('');
    patch(parts,brief,'<w:body>','<w:body>'+passage('Main'));
    patch(parts,links,'</Relationships>',ownerLinks('local/')+relationship('rGlossary','glossaryDocument','library/glossary.xml')+
      relationship('rSettings','settings','local/settings.xml')+'</Relationships>');
    add(parts,'local/settings.xml',mime+'settings+xml','<w:settings'+attrs+'><w:footnotePr><w:numFmt w:val="lowerRoman"/>'+
      '<w:numStart w:val="4"/><w:numRestart w:val="eachSect"/></w:footnotePr></w:settings>');
    add(parts,'library/glossary.xml',mime+'document.glossary+xml','<w:glossaryDocument'+attrs+'><w:docParts><w:docPart>'+
      '<w:docPartPr><w:name w:val="Module"/></w:docPartPr><w:docPartBody>'+passage('Library')+
      '</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>');
    parts['library/_rels/glossary.xml.rels']=strToU8(relationships(ownerLinks('bits/')));
    for(const [dir,label] of [['local/','Main'],['library/bits/','Library']]){
      add(parts,dir+'comments.xml',mime+'comments+xml','<w:comments'+attrs+'><w:comment w:id="7" w:author="'+label+'">'+
        p(label+' note')+'</w:comment></w:comments>');
      for(const note of ['footnote','endnote']){
        const item=(id,kind,xml)=>'<w:'+note+' w:id="'+id+'"'+(kind?' w:type="'+kind+'"':'')+'><w:p><w:r>'+xml+
          '</w:r></w:p></w:'+note+'>';
        add(parts,dir+note+'s.xml',mime+note+'s+xml','<w:'+note+'s'+attrs+'>'+
          item('-1','separator','<w:separator/>')+item('0','continuationSeparator','<w:continuationSeparator/>')+
          item('1','continuationNotice','<w:t>continued</w:t>')+
          item('7','','<w:'+note+'Ref/><w:t>'+label+' '+note+'</w:t>'+(note==='endnote'?image:''))+'</w:'+note+'s>');
      }
      parts[dir+'stamp.png']=parts['media/calibration.png'];
      parts[dir+'_rels/endnotes.xml.rels']=strToU8(relationships(relationship('rCal','image','stamp.png')));
    }
    mutate?.(parts);
  });
}
test('PT-02/04/07 same ids in document and building-block library retain separate anchors, media and note stories',()=>{
  const s=open('owners.docx',ownerSample());
  const check=doc=>{
    const word=doc.ast().word,owners=[];
    assert.deepEqual(word.noteNumbering.footnote,{format:'lowerRoman',start:4,restart:'eachSect'});
    assert.deepEqual(word.partDiagnostics??[],[]);
    for(const [dir,label,scope,anchor] of [
      ['local/','Main',word,word.blocks[0]],
      ['library/bits/','Library',word.glossaryDefinitions,word.glossary[0].blocks[0]],
    ]){
      assert.equal(scope.comments.length,1);
      const c=scope.comments[0];
      assert.deepEqual([c.id,c.author,c.text,c.startParagraphId,c.startOffset,c.endParagraphId,c.endOffset,c.referenceParagraphId,c.referenceOffset],
        ['7',label,label+' note',anchor.id,0,anchor.id,label.length,anchor.id,label.length]);
      const mark=anchor.runs.find(r=>r.noteReference?.noteType==='endnote').noteReference;
      assert.deepEqual([mark.noteId,mark.customMark],['7','†']);
      for(const kind of ['footnote','endnote']){
        assert.equal(scope[kind+'s'].length,1);
        const item=scope[kind+'s'][0];
        assert.deepEqual([item.id,item.text,item.paragraphId],['7',label+' '+kind,anchor.id]);
        assert.deepEqual(scope.noteSpecialStories.filter(n=>n.noteType===kind).map(n=>[n.id,n.kind]),
          [['-1','separator'],['0','continuation-separator'],['1','continuation-notice']]);
      }
      const image=scope.endnotes[0].blocks[0].runs.find(r=>r.image).image;
      assert.equal(image.resourceId,dir+'stamp.png');
      assert.equal(hash(doc.readPreviewResource(image.resourceId).bytes),hash(doc.readPart('media/calibration.png')));
      owners.push({label,id:c.id,paragraph:anchor.id,range:[c.startOffset,c.endOffset],reference:c.referenceOffset,
        footnote:scope.footnotes[0].text,endnote:scope.endnotes[0].text,media:image.resourceId,mark:mark.customMark,
        special:scope.noteSpecialStories.map(n=>[n.noteType,n.id,n.kind])});
    }
    assert.notEqual(owners[0].paragraph,owners[1].paragraph);
    return owners;
  };
  const initial=check(s);
  const r=persist(s,'owners');
  const after=check(r);
  assert.deepEqual(after.map(({paragraph,...v})=>v),initial.map(({paragraph,...v})=>v));
  report.cases.push({name:'owners',initial,after,settings:r.ast().word.noteNumbering});
  r.close();
});
test('PT-02/04/07 reject ambiguous and out-of-scope parts without borrowing the other collection',()=>{
  for(const [tag,change,code,affected] of [
    ['duplicate-main',parts=>patch(parts,links,'</Relationships>',relationship('rDuplicate','comments','library/bits/comments.xml')+'</Relationships>'),'ambiguous-story','comments'],
    ['duplicate-library',parts=>patch(parts,'library/_rels/glossary.xml.rels','</Relationships>',relationship('rDuplicate','comments','../local/comments.xml')+'</Relationships>'),'ambiguous-story','comments'],
    ['duplicate-id',parts=>patch(parts,'local/comments.xml','</w:comments>','<w:comment w:id="7" w:author="Other">'+p('Ambiguous')+'</w:comment></w:comments>'),'ambiguous-story-id','comments'],
    ['missing-note',parts=>patch(parts,'local/endnotes.xml','w:id="7"','w:id="9"'),'missing-note','endnotes'],
    ['wrong-root',parts=>patch(parts,'local/footnotes.xml',/w:footnotes/gu,'w:ignored'),'story-root','footnotes'],
    ['external',parts=>patch(parts,links,'Target="local/endnotes.xml"','TargetMode="External" Target="https://example.org/skip.xml"'),'external-story','endnotes'],
    ['mismatched-type',parts=>patch(parts,types,mime+'comments+xml',mime+'settings+xml'),'story-content-type','comments'],
    ['unbound-marker',parts=>patch(parts,brief,'<w:commentReference w:id="7"/>',''),'missing-comment-reference','comments'],
    ['orphan-entity',parts=>patch(parts,brief,/w:comment(RangeStart|RangeEnd|Reference) w:id="7"/gu,'w:comment$1 w:id="8"'),'missing-comment','comments'],
  ]){
    const bytes=ownerSample(change),s=open(tag+'.docx',bytes);
    const {word}=s.ast(),library=tag==='duplicate-library';
    const issue=word.partDiagnostics?.find(d=>d.code===code);
    assert.equal(issue?.part,library?'library/glossary.xml':brief,tag);
    const affectedScope=library?word.glossaryDefinitions:word,otherScope=library?word:word.glossaryDefinitions;
    assert.equal(otherScope[affected].length,1);
    assert.equal(otherScope[affected][0].id,'7');
    if(!['unbound-marker','orphan-entity'].includes(tag))assert.ok(!affectedScope[affected].some(o=>o.id==='7'));
    assert.equal(hash(s.save()),hash(bytes));
    report.diagnosed.push({label:tag,issue});
    s.close();
  }
});
test('PT-07 converting a linked footnote to an endnote retains its hyperlink and leaves no obsolete body reference',()=>{
  const name='docx-52-caption-note-register.docx';
  const s=open(name,read(name));
  const prior=s.ast().word.footnotes.find(n=>n.id==='7');
  assert.equal(prior.text,'Quality assurance excerpt. Field review source');
  const r=persist(s,'converted',{kind:'word.convertFootnoteToEndnote',noteId:'7'});
  const {word,container}=r.ast(),next=word.endnotes.find(n=>n.id==='8');
  assert.equal(next.text,prior.text);
  assert.equal(next.paragraphId,prior.paragraphId);
  assert.equal(next.blocks[0].runs.find(t=>t.text==='Field review source').href,'https://example.org/inspection-note');
  assert.deepEqual(word.footnotes.map(n=>n.id),['8']);
  assert.deepEqual(word.endnotes.map(n=>n.id),['7','8']);
  assert.doesNotMatch(r.readPart('word/document.xml').toString(),/<w:footnoteReference w:id="7"/u);
  assert.match(r.readPart('word/document.xml').toString(),/<w:endnoteReference w:id="8"/u);
  assert.deepEqual(container.missingTargets,[]);
  assert.ok(!word.partDiagnostics?.some(d=>d.code==='missing-note'));
  report.cases.push({name,from:'footnote:7',to:'endnote:8',paragraph:next.paragraphId,link:'https://example.org/inspection-note'});
  r.close();
});

test('PT inventory count, relationship target and entity ids independently verified for every fixture',()=>{
  // Keep exact owners for the original inventory. Additional fixtures still undergo
  // every relationship, entity and anchor check below without changing this baseline.
  const expectedOwners={
    aFChunk: [
      'docx-39-west-reach-calibration-release.docx',
      'docx-48-damaged-import.docx',
    ],
    comments: [
      'docx-05-tracked-changes-comments.docx',
      'docx-25-relief-valve-review.docx',
      'docx-26-tide-gate-revision-batches.docx',
      'docx-27-spillway-relay-comment-threads.docx',
      'docx-30-actuator-release-print-layout.docx',
      'docx-54-inspection-register.docx',
      'docx-61-annotated-share.docx',
      'docx-63-rivergate-print-dispatch.docx',
      'docx-85-tidal-archive-certificate.docx',
      'docx-90-spillway-separate-stories.docx',
      'docx-91-reviewer-presence-register.docx',
    ],
    endnotes: [
      'docx-52-caption-note-register.docx',
      'docx-90-spillway-separate-stories.docx',
    ],
    footnotes: [
      'comparison-footnote-numbering-scopes.docx',
      'comparison-layout-defaults-and-note-numbering.docx',
      'docx-01-operations-handbook.docx',
      'docx-07-fields-drawing-math.docx',
      'docx-12-footnotes-across-pages.docx',
      'docx-29-gate-signal-handoff-accessible-order.docx',
      'docx-29-independent-id-order-variant.docx',
      'docx-40-field-register.docx',
      'docx-52-caption-note-register.docx',
      'docx-90-spillway-separate-stories.docx',
    ],
  };
  const baseline=new Set(Object.values(expectedOwners).flat());
  const counts={aFChunk:0,comments:0,endnotes:0,footnotes:0};
  for(const name of readdirSync(source).filter(n=>/\.do[tc][xm]$/iu.test(n)&&!n.startsWith('~$')).sort()){
    const bytes=read(name);
    if(inspectDocxContainer(bytes).kind!=='ooxml'||['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'].includes(name))continue;
    const s=open(name,bytes);
    const {container,word}=s.ast();
    inspectPageStories(s,name);
    for(const set of container.relationshipSets)for(const link of set.relationships){
      const role=Object.keys(counts).find(role=>link.type===r+role||link.type===strictR+role);
      if(!role)continue;
      counts[role]++;
      assert.equal(link.targetMode,'Internal');
      const path=link.resolvedTarget;
      const entry={name,owner:set.sourcePart,role,path,relationship:link.id,source:hash(s.readPart(path))};
      assert.equal(entry.owner,word.documentPart);
      if(role==='aFChunk'){
        const c=chunk(s);
        assert.equal(c.partPath,path);
        assert.equal(c.relationshipId,link.id);
        entry.type=c.contentType;
      }else{
        const ids=[],reserved=[];
        let depth=0;
        const parser=new SaxesParser({xmlns:true});
        parser.on('opentag',node=>{
          if(!depth)assert.equal(node.local,role);
          if(depth===1&&node.local===role.slice(0,-1)){
            const value=key=>Object.values(node.attributes).find(attr=>attr.local===key)?.value;
            const special=['separator','continuationSeparator','continuationNotice'].includes(value('type'));
            (special?reserved:ids).push(value('id'));
          }
          depth++;
        });
        parser.on('closetag',()=>depth--);
        parser.write(s.readPart(path).toString()).close();
        assert.deepEqual(word[role].map(v=>v.id),ids,name);
        if(role!=='comments')assert.deepEqual(word.noteSpecialStories.filter(n=>n.noteType===role.slice(0,-1)).map(n=>n.id),reserved,name);
        entry.ids=ids;entry.reserved=reserved;
        entry.anchors=word[role].map(v=>v.referenceParagraphId??v.paragraphId??null);
      }
      report.inventory.push(entry);
    }
    s.close();
  }
  for(const [role,owners] of Object.entries(expectedOwners)){
    const actual=report.inventory.filter(v=>v.role===role&&baseline.has(v.name)).map(v=>v.name).sort();
    assert.deepEqual(actual,owners,role);
  }
  report.additional=report.inventory.filter(v=>!baseline.has(v.name)).map(({name,role})=>({name,role}));
  report.counts=counts;
});

test('PT-01 materialize AST-projected HTML tables, Word XML and links, never command-supplied replacement blocks',()=>{
  const name='docx-39-west-reach-calibration-release.docx';
  const html=open(name,read(name));
  const htmlChunk=chunk(html);
  const saved=persist(html,'materialized-html',{kind:'word.materializeAltChunk',altChunkId:htmlChunk.id});
  assert.equal(chunk(saved),undefined);
  const heading=saved.ast().word.blocks.find(b=>b.text==='Release desk supplemental note');
  assert.equal(heading.styleId,'Heading2');
  const text=saved.ast().word.blocks.find(b=>b.text==='Check by 06:30 and archive the seal.');
  assert.equal(text.runs.find(r=>r.text==='Check by 06:30').bold,true);
  assert.equal(text.runs.find(r=>r.text==='archive the seal').italic,true);
  const table=saved.ast().word.blocks.find(b=>b.type==='table'&&b.rows[0].cells[0].blocks[0].text==='Desk');
  assert.equal(table.rows[0].cells[1].blocks[0].text,'West 2');
  assert.ok(!saved.ast().container.parts.some(p=>p.path===htmlChunk.partPath));
  assert.deepEqual(saved.ast().container.missingTargets,[]);
  saved.close();
  const href='https://example.org/import-info';
  const xml=open('external.docx',withImport(parts=>patch(parts,importLinks,
    'Target="../media/calibration.png"','Target="'+href+'" TargetMode="External"')));
  assert.equal(chunk(xml).blocks[0].runs[0].href,href);
  const r=persist(xml,'materialized-xml',{kind:'word.materializeAltChunk',altChunkId:chunk(xml).id,
    partPath:'unused.xml',materialized:[{type:'paragraph',runs:[{text:'payload'}]}]});
  assert.equal(chunk(r),undefined);
  assert.equal(r.ast().word.blocks[0].text,'Local target');
  assert.equal(r.ast().word.blocks[0].runs[0].href,href);
  assert.ok(!r.ast().word.blocks.some(b=>b.text==='payload'));
  assert.ok(!r.ast().container.parts.some(p=>[importPath,importLinks].includes(p.path)));
  assert.deepEqual(r.ast().container.missingTargets,[]);
  report.cases.push({name:'materialized',heading:heading.styleId,bold:true,italic:true,
    row:table.rows[0].cells.map(c=>c.blocks[0].text),href:r.ast().word.blocks[0].runs[0].href,targetsMissing:0});
  r.close();
});

function inspectPageStories(session,name){
  const {container,word}=session.ast();
  const records=report.pageStories??=[];
  const links=new Map();
  for(const set of container.relationshipSets) for(const ref of set.relationships){
    const role=['header','footer'].find(k=>ref.type===r+k||ref.type===strictR+k);
    if(!role)continue;
    assert.equal(set.sourcePart,word.documentPart,name);
    assert.equal(ref.targetMode,'Internal');
    const bytes=session.readPart(ref.resolvedTarget);
    const parser=new SaxesParser({xmlns:true});
    let root;
    parser.on('opentag',node=>{root??=node});
    parser.write(bytes.toString()).close();
    assert.equal(root.local,role==='header'?'hdr':'ftr');
    assert.equal(root.uri,ref.type===r+role?w:'http://purl.oclc.org/ooxml/wordprocessingml/main');
    const item={name,role,id:ref.id,path:ref.resolvedTarget,root:root.local,digest:hash(bytes),sections:[]};
    records.push(item);links.set(ref.id,item);
  }
  if(!links.size)return;
  const parser=new SaxesParser({xmlns:true}),stack=[],sections=[];
  let current;
  parser.on('opentag',node=>{
    const tag=node.local;
    const parent=stack.at(-1);
    if(tag==='sectPr' && ['body','pPr'].includes(parent) && !stack.includes('sectPrChange')){
      current=[];sections.push(current);
    }
    if(current && parent==='sectPr' && ['headerReference','footerReference'].includes(tag)){
      const attrs=Object.values(node.attributes);
      const role=tag.replace('Reference',''),type=attrs.find(a=>a.local==='type').value;
      const id=attrs.find(a=>a.local==='id').value,link=links.get(id);
      assert.equal(link?.role,role,name+' '+id);
      current.push({type,role,id});
    }
    stack.push(tag);
  });
  parser.on('closetag',()=>{if(stack.pop()==='sectPr')current=undefined});
  parser.write(session.readPart(word.documentPart).toString()).close();
  assert.ok(sections.length<=word.sections.length);
  const effective=new Map();
  for(const [index,section] of word.sections.entries()){
    const direct=sections[index]??[];
    for(const ref of direct)effective.set(ref.role+':'+ref.type,ref);
    for(const role of ['header','footer'])for(const type of ['default','first','even']){
      const ref=effective.get(role+':'+type),slot=section[role+'s'].filter(story=>story.type===type);
      assert.equal(slot.length,ref?1:0,[name,index,role,type].join(' '));
      if(!ref)continue;
      const owner=links.get(ref.id);
      assert.equal(slot[0].partPath,owner.path);
      assert.equal(slot[0].inherited,!direct.includes(ref));
      owner.sections.push({index,type,inherited:slot[0].inherited});
    }
  }
}

const storyLink='https://example.org/section/desk';
function pageStoryCopy(role,strict,alter=()=>{}){
  return variant(parts=>{
    const first='<w:'+role+'Reference w:type="default" r:id="rStory"/>';
    const section=(refs)=>'<w:sectPr>'+refs+'</w:sectPr>';
    const body=refs=>'<w:p><w:pPr>'+section(refs)+'</w:pPr><w:r><w:t>Log</w:t></w:r></w:p>';
    const image=strFromU8(parts[brief]).match(/<w:drawing\b[\s\S]*?<\/w:drawing>/u)[0];
    const root=role==='header'?'hdr':'ftr';
    const path='extra/record.xml';
    patch(parts,brief,/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body(first)+body(first)+p('Third')+section('')+'</w:body>');
    patch(parts,links,'</Relationships>',relationship('rStory',role,path)+'</Relationships>');
    add(parts,path,mime+role+'+xml','<w:'+root+attrs+'>'+p('Shared '+role)+
      '<w:p><w:hyperlink r:id="rDesk"><w:r><w:t>Notice</w:t></w:r></w:hyperlink></w:p>'+
      '<w:p><w:r>'+image+'</w:r></w:p></w:'+root+'>');
    parts['extra/_rels/record.xml.rels']=strToU8(relationships(relationship('rCal','image','../media/calibration.png')+
      relationship('rDesk','hyperlink',storyLink,' TargetMode="External"')));
    if(strict){
      for(const [key,part] of Object.entries(parts))if(key.endsWith('.xml')||key.endsWith('.rels'))
        parts[key]=strToU8(strFromU8(part).replaceAll(w,'http://purl.oclc.org/ooxml/wordprocessingml/main')
          .replaceAll(r.slice(0,-1),strictR.slice(0,-1)).replaceAll('w:conformance="transitional"','w:conformance="strict"')
          .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/','http://purl.oclc.org/ooxml/drawingml/'));
    }
    alter(parts,first,path);
  });
}
for(const role of ['header','footer']){
  const source='extra/record.xml';
  const cmd={kind:'word.editPageStory',action:'independent',sectionId:'word:section:1',story:role,type:'default'};
  const get=s=>s.ast().word.sections.map(section=>section[role+'s'][0]);
  for(const strict of [false,true])test('PT-06 PT-09 '+role+' shared direct reference fork retains story-relative resources '+strict,()=>{
    const label=role+(strict?'-strict':'-transitional'),bytes=pageStoryCopy(role,strict);
    let s=open(label+'.docx',bytes);
    const slots=get(s);
    assert.deepEqual(slots.map(v=>[v.partPath,v.inherited]),[[source,false],[source,false],[source,true]]);
    const check=s=>{
      const [first,second,last]=get(s);
      assert.equal(first.partPath,source);
      assert.notEqual(second.partPath,source);assert.equal(last.partPath,second.partPath);
      assert.deepEqual([first.inherited,second.inherited,last.inherited],[false,false,true]);
      const rels=s.ast().container.relationshipSets;
      for(const slot of [first,second,last]){
        const refs=rels.find(v=>v.sourcePart===slot.partPath).relationships;
        assert.equal(refs.find(v=>v.id==='rCal').resolvedTarget,'media/calibration.png');
        assert.equal(refs.find(v=>v.id==='rDesk').target,storyLink);
        assert.ok(slot.blocks.some(p=>p.runs?.some(run=>run.href===storyLink)));
      }
      for(const file of [source,'extra/_rels/record.xml.rels','media/calibration.png'])
        assert.equal(hash(s.readPart(file)),hash(unzipSync(bytes)[file]));
    };
    s=persist(s,label+'-fork',cmd);check(s);
    s=persist(s,label+'-local',{...cmd,action:'setText',paragraph:0,slot:0,text:'Local '+role});check(s);
    assert.deepEqual(get(s).map(v=>v.textParagraphs[0][0]),['Shared '+role,'Local '+role,'Local '+role]);
    s=persist(s,label+'-relink',{...cmd,action:'link'});
    assert.deepEqual(get(s).map(v=>[v.partPath,v.inherited]),[[source,false],[source,true],[source,true]]);
    s.close();
  });
  test('PT-06 PT-09 '+role+' refuses broken bindings instead of inheriting another section',()=>{
    const orphan=pageStoryCopy(role,false,parts=>{delete parts[source]});
    assert.throws(()=>open('orphan.docx',orphan),/Invalid DOCX relationship source/u);
    for(const [code,alter] of [
      ['story-root',(parts,_,path)=>patch(parts,path,role==='header'?/w:hdr/gu:/w:ftr/gu,'w:other')],
      ['story-content-type',parts=>patch(parts,types,mime+role+'+xml',mime+'settings+xml')],
      ['story-relationship',parts=>patch(parts,links,r+role,strictR+role)],
      ['external-story',parts=>patch(parts,links,'Target="'+source+'"','TargetMode="External" Target="'+source+'"')],
      ['missing-story',parts=>{delete parts[source];delete parts['extra/_rels/record.xml.rels']}],
      ['ambiguous-story-variant',(parts,ref)=>patch(parts,brief,ref,ref+ref)],
      ['story-variant',(parts,ref)=>patch(parts,brief,ref,ref.replace('default','unknown'))],
      ['story-relationship',(parts,ref)=>patch(parts,brief,ref+'</w:sectPr></w:pPr><w:r><w:t>Log</w:t></w:r></w:p><w:p><w:r><w:t>Third',ref.replace('rStory','lost')+'</w:sectPr></w:pPr><w:r><w:t>Log</w:t></w:r></w:p><w:p><w:r><w:t>Third')],
    ]){
      const bytes=pageStoryCopy(role,false,alter);
      const s=open('bad-'+role+'.docx',bytes);
      const issue=s.ast().word.partDiagnostics?.find(d=>d.role===role&&d.code===code);
      assert.ok(issue,code);
      const index=Number(issue.sectionId.split(':').at(-1));
      assert.equal(get(s)[index],undefined);
      if(index===1)assert.equal(get(s)[2],undefined);
      if(issue.variant==='default')refusal(s,{...cmd,sectionId:issue.sectionId},/invalid section reference/iu);
      assert.equal(hash(s.save()),hash(bytes));s.close();
      report.diagnosed.push(issue);
    }
  });
}

function privateStory(role,strict) {
  return pageStoryCopy(role,strict,(parts,_,owner)=>{
    patch(parts,owner,'xmlns:w=', 'xmlns:vendor="urn:docx-test:note" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '+
      'mc:Ignorable="vendor" mc:PreserveElements="vendor:note" xmlns:w=');
    patch(parts,owner,'<w:r><w:t>Shared ','<w:r><w:rPr><vendor:note r:id="rCal">Retained</vendor:note></w:rPr><w:t>Shared ');
  });
}

for (const role of ['header','footer']) for (const strict of [false,true]) {
  const label=role+(strict?'-strict':'-transitional');
  const sectionId='word:section:1';
  const fork={kind:'word.editPageStory',story:role,sectionId,type:'default',action:'independent'};
  const range={...fork,action:'editRange',paragraph:0,startOffset:1,endOffset:3};
  const split={...range,format:{bold:true}};
  const loss={code:'docx-text-extension-loss'};
  const slots=doc=>doc.ast().word.sections.map(s=>s[role+'s'][0]);
  const checkNote=(doc,path,source)=>{
    const xml=strFromU8(doc.readPart(path));
    assert.equal(xml.split('<vendor:note ').length,2);
    const id=xml.match(/<vendor:note r:id="([^"]+)">Retained<\/vendor:note>/u)?.[1];
    const desk=xml.match(/<w:hyperlink r:id="([^"]+)"/u)?.[1];
    const rel=doc.ast().container.relationshipSets.find(s=>s.sourcePart===path);
    const target=rel.relationships.find(r=>r.id===id).resolvedTarget;
    assert.equal(hash(doc.readPart(target)),hash(source));
    assert.equal(rel.relationships.find(r=>r.id===desk).target,storyLink);
  };
  test(label+' retains an independent story extension from creation through undo, save and replay',t=>{
    const bytes=privateStory(role,strict), image=unzipSync(bytes)['media/calibration.png'];
    const doc=open(label+'.docx',bytes);
    t.after(()=>doc.close());
    const before=doc.ast(),state=doc.state(),[original]=before.sourceTextMarkup;
    assert.equal(original.part,'extra/record.xml');
    for (const method of ['plan','apply']) {
      assert.throws(()=>doc[method]({kind:'document.batch',commands:[fork,split]}),
        e=>e.commandIndex===1&&e.cause?.code===loss.code);
      assert.equal(doc.ast(),before);
      assert.deepEqual(doc.state(),state);
      assert.deepEqual(doc.serialize(),bytes);
    }
    doc.apply(fork);
    const independent=doc.ast(),second=slots(doc)[1].partPath;
    assert.notEqual(second,original.part);
    assert.equal(independent.sourceTextMarkup[0],original);
    assert.equal(independent.sourceTextMarkup[1].part,second);
    const protect=()=>{
      const ast=doc.ast(),history=doc.state();
      assert.throws(()=>doc.plan(split),loss);
      assert.throws(()=>doc.apply(split),loss);
      assert.throws(()=>doc.apply({...split,sectionId:'word:section:0'}),loss);
      assert.equal(doc.ast(),ast);
      assert.deepEqual(doc.state(),history);
    };
    protect();
    assert.ok(doc.undo());
    assert.equal(doc.ast(),before);
    assert.equal(before.sourceTextMarkup.length,1);
    assert.ok(doc.redo());
    assert.equal(doc.ast(),independent);
    protect();
    doc.apply({...range,text:'AB'});
    assert.equal(doc.ast().sourceTextMarkup,independent.sourceTextMarkup);
    doc.apply({...fork,sectionId:'word:section:2'});
    const third=slots(doc)[2].partPath;
    assert.equal(new Set([original.part,second,third]).size,3);
    assert.equal(doc.ast().sourceTextMarkup[1],independent.sourceTextMarkup[1]);
    assert.throws(()=>doc.apply({...split,sectionId:'word:section:2'}),loss);
    protect();
    for (const mode of ['incremental','full']) {
      const outputBytes=mode==='incremental'?doc.save():compileDocxArchive(doc.ast(),doc.entries(),mode);
      writeFileSync(join(output,label+'-extension-'+mode+'.docx'),outputBytes);
      protect();
      const cold=open(label+'.docx',outputBytes);
      try {
        assert.deepEqual(slots(cold).map(s=>s.blocks[0].text),['Shared '+role,'SABred '+role,'SABred '+role]);
        for (const path of [original.part,second,third]) checkNote(cold,path,image);
        assert.throws(()=>cold.apply(split),loss);
      } finally { cold.close(); }
    }
  });
  test(label+' retains imported story extensions and their own media when copying sections',t=>{
    const donor=privateStory(role,strict),digest=hash(donor);
    const local=pageStoryCopy(role,strict);
    const doc=open('local.docx',local),before=doc.ast();
    t.after(()=>doc.close());
    let result;
    doc.composePages({additional:[{name:'external.docx',bytes:donor}],publish:bytes=>{result=bytes;}});
    assert.equal(doc.ast(),before);
    assert.deepEqual(doc.serialize(),local);
    assert.equal(hash(donor),digest);
    const combined=open('combined.docx',result);
    t.after(()=>combined.close());
    const owners=slots(combined);
    assert.equal(owners.length,6);
    assert.notEqual(owners[0].partPath,owners[3].partPath);
    assert.deepEqual(owners.slice(3).map(s=>s.partPath),Array(3).fill(owners[3].partPath));
    checkNote(combined,owners[3].partPath,unzipSync(donor)['media/calibration.png']);
    assert.throws(()=>combined.apply({...split,sectionId:'word:section:3'}),loss);
    combined.apply({...range,text:'AB'});
    assert.equal(slots(combined)[3].blocks[0].text,'Shared '+role);
    writeFileSync(join(output,label+'-extension-merged.docx'),combined.save());
  });
}


// A donor paragraph can inherit from a disappearing body, or sit under an
// unrelated local binding. Verify the encoded expanded names independently.
const word14='http://schemas.microsoft.com/office/word/2010/wordml';
const compat='http://schemas.openxmlformats.org/markup-compatibility/2006';
const occupied='xmlns:w14="urn:unrelated" xmlns:mc="urn:reserved" xmlns:compat="'+compat+'" compat:Ignorable="w14 mc"';
const alias='xmlns:pid="'+word14+'" xmlns:ext="'+compat+'" ext:Ignorable="pid"';
const cases={
  plain:{},
  bare:{bare:true},
  subprefix:{root:'xmlns:mc="'+compat+'" xmlns:w14="urn:unrelated" mc:Ignorable="w14"',
    attributes:'xmlns:mc="urn:reserved" w14:marker="owner" mc:value="original"'},
  reserved:{root:occupied,attributes:'w14:marker="owner" mc:value="original"'},
  local:{body:alias,attributes:'pid:paraId="10000001"'},
  renamed:{root:alias},
  shadowed:{root:alias,table:occupied+' xmlns:pid="urn:shadowed"',attributes:'w14:marker="owner" mc:value="original"'},
};
function sectionInput(strict,text,{root='',body='',table,attributes='',bare}){
  return pageStoryCopy('header',strict,parts=>{
    let content='<w:p '+attributes+'><w:r><w:t>'+text+'</w:t></w:r></w:p>';
    if(table) content='<w:tbl '+table+'><w:tr><w:tc>'+content+'</w:tc></w:tr></w:tbl>';
    if(bare){
      const main=strFromU8(parts[brief]).match(/xmlns:w="([^"]+)"/u)[1];
      parts[brief]=strToU8('<document xmlns="'+main+'"><body>'+content.replaceAll('w:','')+'<sectPr/></body></document>');
      return;
    }
    patch(parts,brief,'<w:document ','<w:document '+root+' ');
    patch(parts,brief,/<w:body>[\s\S]*?<\/w:body>/u,'<w:body '+body+'>'+content+'<w:sectPr/></w:body>');
  });
}
function paragraphNames(bytes){
  const xml=strFromU8(unzipSync(bytes)[brief]);
  const rows=[],parser=new SaxesParser({xmlns:true}),ignored=[];
  parser.on('opentag',node=>{
    const attrs=Object.values(node.attributes);
    const local=attrs.find(a=>a.uri===compat&&a.local==='Ignorable');
    const namespaces=new Set(ignored.at(-1));
    for(const name of local?.value.split(/\s+/u)??[]) namespaces.add(parser.resolve(name));
    ignored.push(namespaces);
    if(node.local!=='p')return;
    const id=attrs.find(a=>a.local==='paraId');
    if(id){
      assert.equal(id.uri,word14);
      assert.ok(namespaces.has(word14));
      assert.match(id.value,/^[0-7][0-9A-F]{7}$/u);
    }
    const retained=attrs.filter(a=>['marker','value'].includes(a.local)).map(a=>[a.uri,a.local,a.value]);
    rows.push({id:id?.value,prefix:id?.prefix,retained});
  });
  parser.on('closetag',()=>ignored.pop());
  parser.write(xml).close();
  return rows;
}
for (const strict of [false,true]) for (const method of ['append','insert']) {
  for (const [target,source] of [['plain','plain'],['reserved','plain'],['plain','reserved'],
    ['reserved','reserved'],['plain','renamed'],['plain','local'],['plain','shadowed'],
    ['bare','plain'],['bare','bare'],['plain','bare'],['plain','subprefix']]) {
    const label=[strict?'strict':'transitional',method,target,source].join('-');
    test('section paragraph identity '+label,t=>{
      const local=sectionInput(strict,'Destination',cases[target]);
      const donor=sectionInput(strict,'Source',cases[source]);
      const original=hash(donor);
      const doc=open('local.docx',local),start=doc.ast();
      t.after(()=>doc.close());
      assert.deepEqual(doc.save(),local);
      let bytes;
      if(method==='append'){
        doc.composePages({additional:[{name:'external.docx',bytes:donor}],publish:b=>{bytes=b;}});
        assert.equal(doc.ast(),start);
        assert.deepEqual(doc.serialize(),local);
      }else{
        doc.apply({kind:'word.insertDocumentContent',base64:donor.toString('base64')});
        const after=doc.ast();
        assert.ok(doc.undo());assert.equal(doc.ast(),start);
        assert.deepEqual(doc.serialize(),local);
        assert.ok(doc.redo());assert.equal(doc.ast(),after);
        bytes=doc.save();
      }
      assert.equal(hash(donor),original);
      const names=paragraphNames(bytes);
      assert.equal(names.length,2);
      assert.equal(names[0].id,undefined);
      const retained=[['urn:unrelated','marker','owner'],['urn:reserved','value','original']];
      assert.deepEqual(names[0].retained,target==='reserved'?retained:[]);
      assert.deepEqual(names[1].retained,['reserved','shadowed','subprefix'].includes(source)?retained:[]);
      assert.ok(names[1].id);
      assert.notEqual(names[1].id,'10000001');
      if(['local','renamed'].includes(source)) assert.equal(names[1].prefix,'pid');
      const cold=open(label+'.docx',bytes);
      t.after(()=>cold.close());
      const id='word:para:'+names[1].id;
      const imported=d=>source==='shadowed'?d.ast().word.blocks[1].rows[0].cells[0].blocks[0]:d.ast().word.blocks[1];
      assert.equal(imported(cold).id,id);
      assert.equal(imported(cold).text,'Source');
      cold.apply({kind:'word.editTextSelection',paragraphId:id,startOffset:1,endOffset:2,text:'X'});
      const full=compileDocxArchive(cold.ast(),cold.entries(),'full');
      assert.deepEqual(paragraphNames(full),names);
      const saved=cold.save();
      writeFileSync(join(output,label+'.docx'),saved);
      assert.deepEqual(paragraphNames(saved),names);
      const again=open('second.docx',saved);
      try{
        assert.equal(imported(again).id,id);
        assert.equal(imported(again).text,'SXurce');
        assert.equal(again.ast().word.blocks[0].text,'Destination');
      }finally{again.close();}
    });
  }
}

for(const strict of [false,true]) for(const scheme of ['plain','reserved','bare']){
  test('only a new native paragraph stamps a namespace '+scheme+' '+strict,t=>{
    const local=sectionInput(strict,'Name',cases[scheme]);
    const doc=open('single.docx',local);
    t.after(()=>doc.close());
    const id=doc.ast().word.blocks[0].id;
    doc.apply({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:1,text:'L'});
    const first=doc.save();
    assert.ok(!strFromU8(unzipSync(first)[brief]).includes(word14));
    const [start]=paragraphNames(first);
    assert.deepEqual(start,paragraphNames(local)[0]);
    doc.apply({kind:'word.insertParagraph',afterParagraphId:id,text:'Extra'});
    const next=doc.ast().word.blocks[1].id,second=doc.save();
    const [owner,added]=paragraphNames(second);
    assert.deepEqual(owner,start);
    assert.equal('word:para:'+added.id,next);
    const cold=open('single.docx',second);
    try {
      assert.deepEqual(cold.ast().word.blocks.map(b=>[b.id,b.text]),[[id,'Lame'],[next,'Extra']]);
    } finally { cold.close(); }
  });
}
