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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import { reviewerFixtures } from './check-docx-reviewers-desktop.mjs';
import { sha, main } from './docx-edition-inputs.mjs';

export const [name]=reviewerFixtures;
const rels='word/_rels/document.xml.rels',people='word/review/panel-people.xml';
const privateText='HIDDEN-ACCESS-931',identity='S-1-5-21-91-91-91-1104';
const url='https://example.invalid/inspection/private-route';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const role='Operation reviewer',custom='Site 49';
export function inspectionInput(bytes,unsupported=false){
  assert.equal(sha(bytes),'e1800ae62d0047bec73712b6725f5031ab4b0e1247f4022a99ea100588b0017f');
  const parts=unzipSync(bytes);
  const row='<w:p w14:paraId="13910001"><w:r><w:rPr><w:vanish/></w:rPr><w:t>'+privateText+'</w:t></w:r>'+
    '<w:hyperlink xmlns:r="'+rel+'" r:id="rInspection"><w:r><w:t>Public label</w:t></w:r></w:hyperlink>'+
    '<w:fldSimple w:instr="INCLUDETEXT &quot;inspection-directory.txt&quot;"><w:r><w:t>Published cache</w:t></w:r></w:fldSimple></w:p>';
  parts[main]=strToU8(strFromU8(parts[main]).replace('<w:sectPr>',row+'<w:sectPr>'));
  parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
    '<Relationship Id="rInspection" Type="'+rel+'/hyperlink" Target="'+url+'" TargetMode="External"/>'+
    (unsupported?'<Relationship Id="rSource" Type="'+rel+'/oleObject" TargetMode="External" Target="assets/private.bin"/>':'')+
    '</Relationships>'));
  const d=open(name,Buffer.from(zipSync(parts,{mtime:new Date(2020,0,1)})),{clock:{now:()=>new Date('2026-01-01T00:00:00Z')}});
  try{
    d.apply({kind:'document.batch',commands:[
      {kind:'word.setCoreProperty',name:'creator',value:role},
      {kind:'word.setCustomProperty',name:'Inspection desk',valueType:'lpwstr',value:custom},
    ]});
    const input=d.save();
    const xml=strFromU8(unzipSync(input)[main]);
    assert.ok(xml.includes(privateText)&&xml.includes('rInspection')&&xml.includes('inspection-directory.txt'));
    return input;
  }finally{d.close()}
}

const xmlText=parts=>Object.entries(parts).filter(([k])=>/\.(?:xml|rels)$/iu.test(k)).map(([,v])=>strFromU8(v)).join('\n');
export async function verifyCopy(bytes,clean){
  const parts=unzipSync(bytes),xml=xmlText(parts),doc=open(name,bytes);
  try{
    const {word}=doc.ast(),scope=doc.inspectionScope();
    const text=word.blocks.map(b=>b.text??'').join('\n');
    for(const keep of ['Public label','Published cache','Reviewer Presence Register'])assert.ok(text.includes(keep));
    assert.doesNotMatch(xml,/Nora Lew|Inez Ramos|presenceInfo/u);
    assert.ok(!xml.includes(identity));
    assert.equal(word.revisions.length,clean?0:6);
    assert.equal(word.comments.length,clean?0:1);
    if(clean){
      assert.deepEqual(scope,{reviewers:0,reviewParts:0,anchors:0,hiddenRuns:0,variables:0,metadata:[],external:0,linkedFields:0});
      assert.equal(word.people,undefined);
      assert.doesNotMatch(xml,/commentRangeStart|commentRangeEnd|commentReference|w:author=|:ins |:del |rInspection|Reviewer [12]/u);
      for(const path of [people,'word/comments.xml','docProps/core.xml','docProps/custom.xml']){
        assert.ok(!parts[path]&&!xml.includes(path),path);
      }
    }else{
      assert.deepEqual(word.people.records.map(p=>p.author),['Reviewer 1','Reviewer 2']);
      assert.ok(word.revisions.every(r=>r.author==='Reviewer 1'));
      assert.equal(word.comments[0].author,'Reviewer 2');
      assert.ok(word.people.records.every(p=>!p.presence));
      assert.ok(parts[people]&&parts['word/comments.xml']);
      assert.equal(scope.external,1);
      assert.equal(scope.linkedFields,1);
      assert.equal(scope.hiddenRuns,1);
    }
    for(const value of [role,custom,privateText,url,'Private inspection queue','inspection-directory.txt'])assert.equal(xml.includes(value),!clean,value);
    const schema=await doc.validateSchema();
    assert.equal(schema.issueCount,0,JSON.stringify(schema.issues?.slice(0,1)));
    return {sha256:sha(bytes),parts:Object.keys(parts).sort(),scope,revisions:word.revisions.length,comments:word.comments.length};
  }finally{doc.close()}
}
