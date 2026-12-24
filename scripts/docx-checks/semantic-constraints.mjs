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
import { installed } from '../document-check.mjs';
// MC-10. Keep XML schema results separate from document-level diagnostics.
// The D133 package supplies the inventory and the officeDocument relationship.
import assert from 'node:assert/strict';
import {resolve,join} from 'node:path';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {readSource,sha,main} from '../docx-edition-inputs.mjs';
import {catalogs,saveReport} from '../docx-declarations.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const trans='http://schemas.openxmlformats.org/',types='[Content_Types].xml',comments='word/comments.xml';
const mType='application/vnd.openxmlformats-officedocument.wordprocessingml.';
const hosts=[{path:main,contentType:mType+'document.main+xml'},{path:comments,contentType:mType+'comments+xml'}];
const start='<w:commentRangeStart w:id="9"/>',end='<w:commentRangeEnd w:id="9"/>';
const reference='<w:r><w:commentReference w:id="9"/></w:r>';
const run='<w:r><w:t>sample</w:t></w:r>';
const defaults=['','<w:b/>','<w:b w:val="0"/>','<w:b w:val="1"/>']
  .map((value,i)=>'<w:r><w:rPr>'+value+'</w:rPr><w:t>v'+i+'</w:t></w:r>').join('');
const variations=[
  ['range',start+run+end+reference],
  ['point',run+reference],
  ['unpaired',start+run+reference],
  ['reversed',end+run+start+reference],
  ['orphan',start+run+end],
  ['wrong-target',start+run+end+reference],
  ['duplicate',start+start+run+end+reference],
  ['no-body',''],['two-bodies','']
];
function build(source,w,rel,variant,range){
  const inventory=unzipSync(source);
  const root=' xmlns:w="'+w+'"';
  const piece='<w:p>'+range+'</w:p><w:p>'+defaults+'</w:p><w:p><w:r><w:t>control</w:t></w:r></w:p>';
  const body=variant==='no-body'?'':'<w:body>'+piece+'</w:body>'+(variant==='two-bodies'?'<w:body/>':'');
  inventory[main]=strToU8('<w:document'+root+'>'+body+'</w:document>');
  inventory[comments]=strToU8('<w:comments'+root+'><w:comment w:id="'+(variant==='wrong-target'?'8':'9')+
    '" w:author="Test"><w:p>'+run+'</w:p></w:comment></w:comments>');
  inventory['_rels/.rels']=strToU8(strFromU8(inventory['_rels/.rels']).replace(trans+'officeDocument/2006/relationships',rel));
  inventory['word/_rels/document.xml.rels']=strToU8('<Relationships xmlns="'+trans+'package/2006/relationships">'+
    '<Relationship Id="rComment" Type="'+rel+'/comments" Target="comments.xml"/></Relationships>');
  inventory[types]=strToU8(strFromU8(inventory[types]).replace('</Types>',
    '<Override PartName="/'+comments+'" ContentType="'+hosts[1].contentType+'"/></Types>'));
  return zipSync(inventory,{mtime:new Date(2001,0,1)});
}
const out=resolve(process.argv[3]),source=readSource(resolve(process.argv[2])),rows=[];
assert.equal(sha(source),'a4bedf390d7d8d96b2ed07b3f135b74677868ea3631fd14c69a0b490265d3948');
mkdirSync(out,{recursive:true});
for(const {code,family,iso2026,read}of catalogs(process.argv[4])){
  const w=read('wml.xsd');
  for(const [variant,range]of variations){
    const bytes=Buffer.from(build(source,w.namespace,w.root.attr["xmlns:r"],variant,range));
    const name=code+'-'+variant+'.docx';
    writeFileSync(join(out,name),bytes);

function validate(data){
      const schema=validateOoxmlSchema(new Map(Object.entries(unzipSync(data))),hosts,family,undefined,{iso2026});
      assert.equal(schema.checkedParts,2);
      assert.equal(schema.skippedParts,0);
      assert.equal(schema.issueCount,Number(variant==='two-bodies'),name+' '+JSON.stringify(schema.issues));
      if(schema.issueCount)assert.equal(schema.issues[0].xpath,'/w:document/w:body[2]');
      return schema.issues;
    }
    const row={code,name,original:sha(source),input:sha(bytes),schema:validate(bytes)};
    if(variant==='no-body'||variant==='two-bodies'){
      assert.throws(()=>open(name,bytes),error=>{
        assert.equal(error.code,'docx-invalid-body');
        assert.match(error.message,variant==='no-body'?/body is missing/u:/multiple bodies/u);
        row.refused={code:error.code,message:error.message};
        return true;
      });
      rows.push(row);
      continue;
    }
    const [anchor,issue]={
      range:['range'],point:['point'],unpaired:['single-marker','unpaired-comment'],
      reversed:['range','reversed-comment-range'],orphan:['unresolved','missing-comment-reference'],
      'wrong-target':['unresolved','missing-comment'],duplicate:['range','duplicate-comment-marker']
    }[variant];
    function inspect(doc,changed){
      const a=doc.ast().word;
      assert.equal(a.documentFamily,family);
      assert.deepEqual(a.comments.map(c=>[c.id,c.anchorKind]),[[variant==='wrong-target'?'8':'9',anchor]]);
      assert.deepEqual((a.partDiagnostics??[]).map(d=>[d.part,d.code]),issue?[[main,issue]]:[],name);
      const diagnostic=doc.read({scope:'package',id:main}).word.part.diagnostics??[];
      assert.deepEqual(diagnostic.map(d=>d.code),issue?[issue]:[]);
      const values=a.blocks[1].runs.map(r=>[r.text,r.bold]);
      assert.deepEqual(values,[['v0',undefined],['v1',true],['v2',false],['v3',true]]);
      assert.equal(a.blocks[2].text,changed?'updated':'control');
      assert.equal(doc.state().format,'docx');
      row.anchor=anchor;
      row.diagnostic=diagnostic;
      row.bold=values;
    }
    const doc=open(name,bytes);
    const target=join(out,code+'-'+variant+'-edited.docx');
    try{
      inspect(doc,false);
      assert.deepEqual(doc.save(),bytes);
      doc.apply({kind:'word.setParagraph',paragraphId:doc.ast().word.blocks[2].id,runs:[{text:'updated'}]});
      inspect(doc,true);
      const saved=doc.save();
      assert.ok(doc.undo());
      assert.deepEqual(doc.save(),bytes);
      inspect(doc,false);
      assert.ok(doc.redo());
      assert.deepEqual(doc.save(),saved);
      writeFileSync(target,saved);
    }finally{doc.close();}
    const saved=readFileSync(target),before=unzipSync(bytes),after=unzipSync(saved);
    validate(saved);
    assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
    for(const file of Object.keys(before))if(file!==main)assert.deepEqual(after[file],before[file]);
    const xml=strFromU8(after[main]);
    assert.ok(xml.includes('<w:p>'+range+'</w:p><w:p>'+defaults+'</w:p>'),xml);
    const cold=open(name,saved);
    try{inspect(cold,true);assert.deepEqual(cold.save(),saved);}
    finally{cold.close();}
    rows.push({...row,output:sha(saved)});
  }
}
assert.equal(rows.length,36);
saveReport(out,'semantic-constraints',rows);
