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
// VO-047. The document and header deliberately use the same relationship
// ID and different targets. No link is fetched or external application used.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {sha,main} from '../docx-edition-inputs.mjs';
const [root,dir]=process.argv.slice(2).map(p=>resolve(p));
mkdirSync(dir,{recursive:true});
const source=join(root,'__echoink_document_fixtures__','docx');
const names=['docx-82-vml-anchor-survey.docx','docx-01-operations-handbook.docx'];
const bytes=names.map(n=>readFileSync(join(source,n)));
const report={build:buildId(),sources:bytes.map(sha),rows:[]};
const header='word/hdr.xml',id='rObservation',rel='word/_rels/document.xml.rels';
const ns='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const link=(id,type,target)=>'<Relationship Id="'+id+'" Type="'+type+'" Target="'+target+'"/>';
const storyImage=unzipSync(bytes[1])['word/media/image1.png'];
const original='word/media/historical-sluice.png',alternate='word/media/other.png';
function make(role,test){
  const files=unzipSync(bytes[0]);
  let body=strFromU8(files[main]),links=strFromU8(files[rel]),types=strFromU8(files['[Content_Types].xml']);
  const embedded=body.match(/<v:imagedata[^>]*\/>/u)[0];
  const refs={original:'r:id="'+id+'"',omitted:'',legacy:'o:relid="'+id+'"',blank:'o:relid=""',
    alternate:'r:pict="'+id+'"',brokenPrimary:'o:relid="missing" r:pict="'+id+'"',
    foreignPicture:'xmlns:q="urn:other-picture" q:pict="'+id+'"',
    missing:'o:relid="missing"',both:'r:id="'+id+'" o:relid="missing"',foreign:'xmlns:q="urn:example" q:relid="'+id+'"'};
  const spec=refs[test]??refs.legacy;
  const attrs='o:title="Marker"'+(spec?' '+spec:'');
  let part=main;
  if(role==='header'){
    part=header;
    body=body.replace('<w:sectPr>','<w:sectPr><w:headerReference w:type="default" r:id="header"/>');
    links=links.replace('</Relationships>',link('header',ns+'/header','hdr.xml')+'</Relationships>');
    const opening=body.match(/<w:document[^>]*>/u)[0].replace('<w:document','<w:hdr');
    files[part]=strToU8(opening+'<w:p><w:r><w:pict><v:shape id="header-photo"><v:imagedata '+attrs+
      '/></v:shape></w:pict></w:r></w:p></w:hdr>');
    files[alternate]=storyImage;
    const type=test==='wrongType'?ns+'/hyperlink':ns+'/image';
    const item=test==='noLocal'?'':link(id,type,'media/other.png');
    files['word/_rels/hdr.xml.rels']=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+item+'</Relationships>');
    types=types.replace('</Types>','<Override PartName="/word/hdr.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>');
  }else{
    if(role==='background'){
      body=body.replace('<w:body>','<w:background><v:background><v:fill '+attrs+'/></v:background></w:background><w:body>');
      body=body.replace(embedded,'');
    }else body=body.replace(embedded,'<v:'+role+' '+attrs+'/>');
    if(test==='wrongURI')links=links.replace(ns+'/image','urn:foreign/image');
    if(test==='wrongType')links=links.replace(ns+'/image',ns+'/hyperlink');
    if(test==='wrongMIME')types=types.replace('image/png','application/octet-stream');
  }
  files[rel]=strToU8(links);files[main]=strToU8(body);files['[Content_Types].xml']=strToU8(types);
  return {part,pkg:Buffer.from(zipSync(files,{level:1,mtime:new Date(2001,0,1)})),files};
}
const bad={brokenPrimary:'missing-relationship',blank:'missing-relationship',noLocal:'missing-relationship',missing:'missing-relationship',
  wrongURI:'relationship-type',wrongType:'relationship-type',wrongMIME:'content-type'};
for(const role of ['imagedata','header','background','stroke','fill']){
  for(const test of ['original','legacy','both','omitted','foreign','blank','missing','wrongType',...['imagedata','header'].includes(role)?['alternate','brokenPrimary','foreignPicture']:[],...role==='header'?['noLocal']:['wrongURI','wrongMIME']]){
    const {part,pkg,files}=make(role,test);
    const record={id:'VO-047',role,test,part,sha:sha(pkg),outputs:[]};
    const valid=['original','legacy','both','alternate','brokenPrimary'].includes(test);
    function inspect(s,saved){
      const w=s.ast().word;
      const body=JSON.stringify(w.blocks);
      const story=JSON.stringify(w.sections[0].headers);
      const issues=(w.partDiagnostics??[]).filter(x=>x.code.startsWith('vml-image-'));
      if(role==='header'){
        assert.ok(body.includes(original));
        assert.ok(!story.includes(original));
        assert.equal(story.includes(alternate),valid);
      }
      if(role==='imagedata')assert.equal(body.includes(original),valid);
      if(role==='background')assert.equal(!!w.pageBackgroundImage,valid);
      assert.deepEqual(issues.map(x=>[x.part,x.code,x.role]),test in bad?[[part,'vml-image-'+bad[test],role==='header'?'imagedata':role]]:[]);
      const entries=unzipSync(saved);
      for(const path of [original,alternate,header])if(files[path])assert.equal(sha(entries[path]),sha(files[path]));
      const content=data=>parseOoxmlXml(strFromU8(data),'part.rels').children.find(c=>c.kind==='element')
        .children.filter(c=>c.kind==='element').map(c=>c.attributes.map(a=>[a.name.qualifiedName,a.value]).sort());
      for(const path of [rel,'word/_rels/hdr.xml.rels'])if(files[path])assert.deepEqual(content(entries[path]),content(files[path]));
      return {image:role==='header'?story.includes(alternate):role==='imagedata'?body.includes(original):
        role==='background'?!!w.pageBackgroundImage:undefined,issues};
    }
    const session=open('local-vml.docx',pkg);
    try{
      assert.ok(session.serialize().equals(pkg));
      record.read=inspect(session,pkg);
      const before=session.ast();
      assert.ok(session.apply({kind:'word.updateDrawing',drawingId:'square-marker',width:96}).changed);
      const after=session.ast();
      assert.ok(session.undo());assert.strictEqual(session.ast(),before);
      assert.ok(session.redo());assert.strictEqual(session.ast(),after);
      for(const mode of ['incremental','full']){
        const path=join(dir,'relation-'+mode+'.docx');
        writeFileSync(path,compileDocxArchive(after,readOoxmlArchive(pkg),mode));
        const saved=readFileSync(path),cold=open('cold.docx',saved);
        try{
          assert.deepEqual(inspect(cold,saved),record.read);
          assert.ok(strFromU8(unzipSync(saved)[main]).includes('width:96pt'));
          record.outputs.push({mode,sha:sha(saved)});
        }finally{cold.close()}
      }
      report.rows.push(record);
    }catch(e){console.error(role,test);throw e}finally{session.close()}
  }
}
assert.deepEqual(names.map(n=>sha(readFileSync(join(source,n)))),report.sources);
writeFileSync(join(dir,'relations.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.rows.length,'relationships');
