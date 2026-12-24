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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const file=join(fixtures,'regressions/xsd-comment-extensions/pptx-vendor-design-revision-owners.pptx');
const original=readFileSync(file);
const pages=doc=>doc.ast().presentation.slides;
const slide=(doc,id='256')=>pages(doc).find(page=>page.id===id);
const shape=(doc,id='256',shapeId='7')=>slide(doc,id).elements.find(e=>e.id===shapeId);
const change=(doc,kind,props={})=> {
  const command={kind:'presentation.'+kind,slideId:'256',...props};
  const before=doc.ast();
  assert.equal(doc.preflight(command).changed,true);
  assert.strictEqual(doc.ast(),before);
  const result=doc.apply(command);
  assert.ok(result.changed);
  const after=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
  return result;
};
const summary=doc=>pages(doc).map(page=>({id:page.id,part:page.partPath,layout:page.layout?.partPath,
  tags:page.designTags,shapes:page.elements.filter(shape=>shape.designMetadata).map(item=>({id:item.id,metadata:item.designMetadata}))}));
const markup=bytes=>Buffer.from(bytes).toString();
const extras='<p516:extLst><p:ext uri="urn:preserve:design"><u:version xmlns:u="urn:test-design" n="12"/></p:ext></p516:extLst>';
const tag='name="templateRole" val="reviewCover"';
const report={sample:'P196',source:sha(original),steps:[]};
mkdirSync(out,{recursive:true});

function save(doc,label,check) {
  const log={label,summary:summary(doc),writes:[]};
  for(const archiveMode of ['full','incremental']){
    const file=label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path),entries=readOoxmlArchive(bytes),reopened=open(path,bytes);
    try{
      assert.deepEqual(summary(reopened),summary(doc));
      const parts=['ppt/presentation.xml',...pages(reopened).map(page=>page.partPath)];
      const schema=validateOoxmlSchema(entries,parts.map(path=>({path,contentType:'application/xml'})),'transitional');
      assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues.slice(0,2)));
      assert.equal(schema.checkedParts,parts.length);
      for(const page of pages(reopened)) {
        const xml=markup(entries.get(page.partPath));
        assert.equal(xml.match(/<u:version\b/gu)?.length??0,label==='delete'?0:page.elements.filter(item=>item.designMetadata).length);
        for(const shape of page.elements.filter(item=>item.designMetadata)){
          const view=reopened.preview({view:'pptx-agent-ast',selector:{scope:'shape',slideId:page.id,shapeId:shape.id}}).pptx;
          assert.deepEqual(view.slide.designTags,page.designTags);
          assert.deepEqual(view.shape.designMetadata.tags.items,shape.designMetadata.tags);
          assert.equal(view.shape.designMetadata.classification,'hdr');
        }
      }
      check(reopened,entries);
      log.writes.push({file,sha256:sha(bytes),parts:Object.fromEntries(parts.map(p=>[p,sha(entries.get(p))]))});
    }finally{reopened.close()}
  }
  report.steps.push(log);
}

test('P196 shape metadata, slide-level tags and unrecognized extensions remain with their owners',()=>{
  const source=readOoxmlArchive(original);
  const first='ppt/slides/slide1.xml';
  const initial=markup(source.get(first)).replace('</p516:designPr>',extras+'</p516:designPr>');
  assert.ok(initial.includes(extras));
  source.set(first,Buffer.from(initial));
  const roster=markup(source.get('ppt/presentation.xml'));
  const owner=roster.match(/<p:sldId [^>]*id="256"[^>]*>(.*?)<\/p:sldId>/su)[1];
  assert.ok(owner.includes(tag));
  source.set('ppt/presentation.xml',Buffer.from(roster.replace(/(<p:sldId [^>]*id="257"[^>]*)\/>/u,
    '$1>'+owner.replace('reviewCover','technicalAppendix')+'</p:sldId>')));
  const path=join(out,'design-input.pptx');
  writeFileSync(path,writeOoxmlArchive(source));
  const doc=open(path,readFileSync(path));
  try{
    const previous=shape(doc).designMetadata;
    assert.deepEqual(previous,{designElement:true,editable:true,classification:'hdr',tags:[{name:'documentRole',value:'calibrationHeading'}]});
    assert.equal(slide(doc).designTags[0].value,'reviewCover');
    assert.equal(slide(doc,'257').designTags[0].value,'technicalAppendix');
    const prior=doc.ast();
    for(const props of [{classification:'date'},{designElement:'false'},{tagName:'new',tagValue:'no'},{shapeId:'2',editable:true}])
      assert.throws(()=>doc.apply({kind:'presentation.setSlideMetadata',slideId:'256',shapeId:'7',...props}));
    assert.strictEqual(doc.ast(),prior);
    change(doc,'setShapeText',{shapeId:'7',paragraphs:[{runs:[{text:'Updated locally'}]}]});
    save(doc,'text',(reopened,entries)=>{
      assert.deepEqual(shape(reopened).designMetadata,previous);
      assert.match(markup(entries.get(first)),/Updated locally/u);
      assert.ok(markup(entries.get(first)).includes(extras));
      for(const [part,raw] of source)if(part!==first)assert.equal(sha(entries.get(part)),sha(raw),part);
    });
    change(doc,'duplicateSlide',{position:1});
    const copy=pages(doc)[1].id;
    assert.equal(slide(doc,copy).layout.partPath,slide(doc).layout.partPath);
    assert.deepEqual(slide(doc,copy).designTags,slide(doc).designTags);
    change(doc,'setSlideMetadata',{slideId:copy,shapeId:'7',designElement:false,editable:false,tagName:'documentRole',tagValue:'<South> & Q4'});
    change(doc,'moveSlide',{slideId:copy,position:0});
    const verify=other=>{
      assert.deepEqual(pages(other).map(page=>page.id),[copy,'256','257']);
      assert.deepEqual(pages(other).map(page=>page.designTags[0].value),['reviewCover','reviewCover','technicalAppendix']);
      assert.deepEqual(shape(other).designMetadata,previous);
      assert.deepEqual(shape(other,copy).designMetadata,{designElement:false,editable:false,classification:'hdr',
        tags:[{name:'documentRole',value:'<South> & Q4'}]});
      assert.equal(shape(other,copy,'2').designMetadata,undefined);
    };
    save(doc,'slide',verify);
    change(doc,'duplicateShape',{slideId:copy,shapeId:'7',dx:75000,dy:75000});
    const duplicated=slide(doc,copy).elements.find(item=>item.id!=='7'&&item.designMetadata);
    assert.ok(duplicated);
    save(doc,'shape',other=>{
      verify(other);
      assert.deepEqual(shape(other,copy,duplicated.id).designMetadata,shape(other,copy).designMetadata);
    });
    const locked=doc.ast();
    assert.throws(()=>change(doc,'deleteShape',{slideId:copy,shapeId:'7'}),/u:version/u);
    assert.strictEqual(doc.ast(),locked);
    const clean=open(file,original);
    try{
      change(clean,'duplicateShape',{shapeId:'7',dx:75000,dy:75000});
      const duplicate=slide(clean).elements.find(item=>item.id!=='7'&&item.designMetadata);
      assert.ok(duplicate);
      change(clean,'deleteShape',{shapeId:'7'});
      save(clean,'delete',other=>{
        assert.equal(shape(other),undefined);
        assert.deepEqual(shape(other,'256',duplicate.id).designMetadata,previous);
        assert.equal(shape(other,'256','2').designMetadata,undefined);
      });
    }finally{clean.close()}
    assert.deepEqual(readFileSync(file),original);
    writeFileSync(join(out,'standard-design-metadata.json'),JSON.stringify(report,null,2)+'\n');
  }finally{doc.close()}
});
