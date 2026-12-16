// PT-01, PT-02, PT-04, PT-07. Verify ownership independently of flat entity IDs.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {readFileSync,writeFileSync,readdirSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {SaxesParser} from 'saxes';
import {createDocxDocumentSession as open,inspectDocxContainer} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
const source=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const output=resolve(process.argv[3]??'dist/test-results/docx-story-parts');
mkdirSync(output,{recursive:true});
const report={build:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),samples:{},inventory:[],cases:[],diagnosed:[],saved:[]};
const hash=data=>createHash('sha256').update(data).digest('hex');
function read(name){
  const b=readFileSync(join(source,name));
  report.samples[name]=hash(b);
  return b;
}
after(()=>{
  for(const [name,digest] of Object.entries(report.samples))assert.equal(hash(readFileSync(join(source,name))),digest);
  assert.equal(readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),report.build);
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
  assert.equal(s.state().legacyFallbackCount,0);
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
  const counts={aFChunk:0,comments:0,endnotes:0,footnotes:0};
  for(const name of readdirSync(source).filter(n=>/\.do[tc][xm]$/iu.test(n)&&!n.startsWith('~$')).sort()){
    const bytes=read(name);
    if(inspectDocxContainer(bytes).kind!=='ooxml'||['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'].includes(name))continue;
    const s=open(name,bytes);
    const {container,word}=s.ast();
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
  assert.deepEqual(counts,{aFChunk:2,comments:11,endnotes:2,footnotes:10});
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
