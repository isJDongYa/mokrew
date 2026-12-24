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
import assert from 'node:assert/strict';
import {select,xmlPart} from './docx-session-command.mjs';
import {originCopy,styles,main} from './docx-origin-fixture.mjs';

const inherited={leftIndent:23,rightIndent:5,hangingIndent:8,spaceBefore:3,spaceAfter:7,
  lineSpacing:18,lineRule:'exact',keepWithNext:true,keepLines:true,widowControl:true,bidi:true,
  numberingId:'798',numberingLevel:0,tabStops:[{position:72,alignment:'right',leader:'dot'}]};
const disabled={...inherited,keepWithNext:false,keepLines:false,widowControl:false,bidi:false,
  tabStops:[{position:108,alignment:'left',leader:'hyphen'}]};
const slots=r=>[r.asciiFont,r.highAnsiFont,r.eastAsiaFont,r.complexScriptFont,r.fontSize,r.complexScriptFontSize,r.bold,r.complexBold,r.fontHint,r.color];
const expected=['Arial','Georgia','PingFang SC','Times New Roman',12,17,true,false];
const summary=w=>w.blocks.slice(0,5).map(p=>[p.paragraphFormat.lineSpacing,p.paragraphFormat.spaceAfter,slots(p.runs[0])]);
function source(record,part,id,key){
  assert.deepEqual([record.partPath,record.owner,record.property],[part,id,key]);
}
for(const mode of ['paragraph','script'])select(mode,'D008',mode,(_s,w)=>{
  const paragraphId=w.blocks[2].id;
  const command=mode==='paragraph'?{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{spaceAfter:13}}
    :{kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:5,format:{color:null}};
  return {archive:true,command,invalid:[{...command,paragraphId:'word:para:FFFFFEED'}],
    async read({w,ui,query}){
      const input=await Promise.all(w.blocks.slice(0,5).map(p=>query('paragraph',{id:p.id,explainFormat:true})));
      assert.deepEqual(summary(w),summary(ui));
      for(const [i,p] of input.entries()){
        assert.equal(p.id,w.blocks[i].id);
        assert.deepEqual(slots(p.runs[0]),slots(w.blocks[i].runs[0]));
        if(!i){
          assert.equal(p.paragraphFormat.bidi,undefined);assert.equal(p.formatSources.keepLines,undefined);
          assert.equal(p.numberingId,undefined);assert.equal(p.paragraphFormat.tabStops,undefined);
          continue;
        }
        assert.equal(p.listMarker.text,i+'.');
        assert.deepEqual(p.format.paragraph.chain.map(s=>s.id),['UnitText','UnitBase']);
        const direct=i===2;
        const f=p.paragraphFormat;assert.deepEqual(f,direct&&f.spaceAfter===13?{...disabled,spaceAfter:13,spaceAfterAuto:false}:direct?disabled:inherited);
        assert.equal(p.formatSources.hangingIndent,'numbering');
        for(const k of ['bidi','keepLines','keepWithNext','widowControl'])assert.equal(p.formatSources[k],direct?'direct':'paragraphStyle');
        const props=p.format.owners.paragraph;
        source(props.lineSpacing,styles,'UnitBase','pPr/spacing/@line');
        const r=p.runs[0],origin=p.format.owners.runs[0];
        if(i===4){
          assert.deepEqual(slots(r),['Cambria','Calibri',...expected.slice(2),undefined,'#076681']);
          source(origin.eastAsiaFont,main,p.id,'rPr/rFonts/@eastAsiaTheme');
        }else{
          assert.deepEqual(slots(r),[...expected,['','default','cs','eastAsia'][i],'#076681']);
          source(origin.eastAsiaFont,styles,'UnitBase','rPr/rFonts/@eastAsia');
          source(origin.fontHint,main,p.id,'rPr/rFonts/@hint');
        }
        source(origin.complexScriptFontSize,styles,'UnitBase','rPr/szCs');
      }
      const p=input[2],owners=p.format.owners;
      const picture=(await query('drawings',{limit:20})).items.find(p=>p.objectKind==='image');
      assert.deepEqual([picture.partPath,picture.resourceId,picture.relationshipId],[main,'word/media/image1.png','rId10']);
      assert.equal((await query('resources',{id:picture.resourceId})).item.path,picture.resourceId);
      return {model:summary(w),owners,picture,space:p.paragraphFormat.spaceAfter,marker:p.listMarker.text};
    },
    verify(a,b){
      const before=a.value,after=b.value;
      source(before.owners.runs[0].color,main,paragraphId,'rPr/color');
      source(before.owners.paragraph.spaceAfter,styles,'UnitBase','pPr/spacing/@after');
      assert.equal(before.space,7);assert.equal(after.space,mode==='paragraph'?13:7);
      assert.deepEqual(before.picture,after.picture);
      if(mode==='paragraph'){
        source(after.owners.paragraph.spaceAfter,main,paragraphId,'pPr/spacing/@after');
        assert.deepEqual(before.owners.runs,after.owners.runs);
      }else{
        source(after.owners.runs[0].color,styles,'UnitBase','rPr/color');
        assert.deepEqual(before.model,after.model);assert.deepEqual(before.owners.paragraph,after.owners.paragraph);
      }
      return {before,after};
    },
    full(ast,state){assert.deepEqual(summary(ast.word),state.model)},
    inspect(bytes){
      const xml=xmlPart(bytes,main).split('w14:paraId="CAFEB002"')[1].split('</w:p>')[0];
      assert.match(xml,/w:hint="cs"/u);assert.match(xml,/w:val="clear"/u);
      assert.equal(xml.includes('<w:color'),mode==='paragraph');
      assert.equal(xml.includes('w:after="260"'),mode==='paragraph');
      assert.doesNotMatch(xml,/<w:(?:szCs|sz|rFonts w:ascii|numPr)\b/u);
      return {kept:true};
    }};
},originCopy);
select('identity','D012','identity',(_s,w)=>{
  const command={kind:'word.insertParagraph',text:'Check comment identity.'};
  return {archive:true,command,invalid:[{kind:'word.setParagraphFormat',paragraphId:'word:para:AABBCCDF',paragraphFormat:{leftIndent:5}}],
    async read({w,ui,query}){
      const comments=(await query('comments')).items;
      assert.ok(comments.length>0);
      for(const item of comments){
        const comment=w.comments.find(m=>m.id===item.id);
        assert.deepEqual([item.partPath,item.author,item.startParagraphId],['word/comments.xml',comment.author,comment.startParagraphId]);
        assert.deepEqual(item,(await query('comments',{id:item.id})).comment);
      }
      assert.equal(w.blocks.length,ui.blocks.length);
      return {comments,count:w.blocks.length};
    },
    verify(a,b){assert.deepEqual(a.value.comments,b.value.comments);assert.equal(b.value.count,a.value.count+1);return b.value},
    inspect(bytes){assert.match(xmlPart(bytes,'word/comments.xml'),/w:comment w:id=/u);return {kept:true}}
  };
});
