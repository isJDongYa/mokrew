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
import {clean,select,setup,xmlPart} from './docx-session-command.mjs';
import {boxText,insertBox,makeNumbered,margins} from './docx-box-contract-cases.mjs';

const key='box-actions';
const boxes=w=>w.blocks.flatMap(b=>b.runs??[]).flatMap(r=>r.image?.box?[r.image]:[]);
const view=p=>clean({id:p.drawingId,name:p.name,width:p.width,height:p.height,placement:p.placement,anchor:p.anchor,
  direction:p.box.direction,story:p.box.story,sequence:p.box.sequence,continuation:p.box.continuation,insets:p.box.insets,
  warp:p.box.wordArtPreset,paragraphs:p.box.paragraphs.map(b=>({text:b.text,list:b.numberingId,level:b.numberingLevel,
    marker:b.listMarker?.text}))});
const read=async({w,ui,query})=>{
  const visible=boxes(w).map(view);
  assert.deepEqual(boxes(ui).map(view),visible);
  const agent=[];
  for(const row of (await query('drawings',{limit:50})).items){
    const p=(await query('drawings',{id:row.id})).item;
    if(!p.box)continue;
    agent.push(view(p));
    if(p.box.editable)assert.ok(p.operations.includes('word.editTextBoxParagraph'));
    if(p.box.simple)assert.ok(p.operations.includes('word.setTextBoxText'));
  }
  assert.deepEqual(agent,visible);
  const areas=(await query('stories',{limit:100})).items;
  const body=(await query('body',{limit:60})).items.filter(p=>p.type==='paragraph'&&p.preview).map(p=>p.preview);
  const stories=[];
  for(const area of areas.filter(p=>p.kind==='text-box')) {
    const story=await query('stories',{id:area.id,limit:80});
    stories.push(story.items.map(p=>p.preview));
  }
  return {boxes:agent,body,stories};
};
const selectBox=(name,label,prepare,fixture)=>select(key,name,label,(s,w)=>({read,archive:true,...prepare(s,w)}),fixture);
const owner=(w,id='1')=>boxes(w).find(p=>p.drawingId===id);
const replace=(id,text)=>({kind:'word.setTextBoxText',drawingId:id,text});
const link=(to,from='71')=>({kind:'word.linkTextBoxes',drawingId:from,targetDrawingId:to});
const story=x=>x.paragraphs.map(p=>p.text);
const addArt={kind:'word.insertWordArt',text:'可读标题',preset:'textArchUp',color:'#166080'};
selectBox('D146','add-art',()=>({command:addArt,invalid:[{...addArt,preset:'other'},{...addArt,text:'a\nb'}],
  verify(a,b){
    assert.equal(b.value.boxes.length,1);assert.equal(b.value.boxes[0].warp,'textArchUp');
    assert.deepEqual(story(b.value.boxes[0]),['可读标题']);assert.deepEqual(b.value.body,a.value.body);
    return b.value.boxes;
  }}));
selectBox('D146','wave-art',s=>{
  setup(s,addArt);
  const command={...replace('1',addArt.text),preset:'textWave1'};
  return {command,invalid:[{...command,preset:'unknown'}],verify(a,b){
    const expected=clean(a.value);
    expected.boxes[0].warp='textWave1';assert.deepEqual(b.value,expected);
    assert.deepEqual(story(b.value.boxes[0]),['可读标题']);
    return b.value;
  }};
});
selectBox('D011','padded',()=>({command:insertBox,
  invalid:[{...insertBox,insets:{top:-2}},{...insertBox,insets:{top:60,bottom:45}},{...insertBox,insets:{x:3}}],
  verify(a,b){
    const [box]=b.value.boxes;assert.deepEqual(box.insets,margins);assert.deepEqual(story(box),boxText.split('\n'));
    assert.deepEqual(b.value.stories,[boxText.split('\n')]);assert.deepEqual(b.value.body,a.value.body);assert.ok(b.value.body.length);
    return b.value;
  },
  inspect(bytes){
    const xml=xmlPart(bytes,'word/document.xml');
    for(const [side,v] of Object.entries(margins))assert.ok(xml.includes(side[0]+'Ins="'+v*12700+'"'));
    return margins;
  }}));
selectBox('D011','numbered',()=>{
  const command={kind:'word.editTextBoxParagraph',drawingId:'1',paragraphIndex:1,startOffset:1,endOffset:4,text:'eta'};
  return {command,invalid:[{...command,paragraphIndex:3},{...command,startOffset:-1}],verify(a,b){
    const old=a.value.boxes[0],next=b.value.boxes[0];
    const target=clean(old);
    assert.deepEqual(old.paragraphs.map(p=>p.marker),['1.','2.','3.']);
    target.paragraphs[1].text='Betao';assert.deepEqual(next,target);
    assert.deepEqual(b.value.body,a.value.body);
    const outer=w=>w.blocks.filter(b=>b.type==='paragraph').map(b=>[b.id,b.text,b.listMarker?.text]);
    assert.deepEqual(outer(b.w),outer(a.w));return next;
  },inspect(bytes,input){
    const before=xmlPart(input,'word/document.xml'),after=xmlPart(bytes,'word/document.xml');
    const marks=xml=>xml.match(/<w:numPr>.*?<\/w:numPr>/gsu);
    assert.deepEqual(marks(before),marks(after));
    const frame=xml=>xml.match(/<wp:inline\b.*?<w:txbxContent>/su)?.[0];assert.ok(frame(before));
    assert.equal(frame(before),frame(after));return {numbering:marks(after).length,outer:'retained'};
  }};
},makeNumbered);
selectBox('D110','same-words',(s,w)=>{
  const line=w.blocks[0].text;assert.ok(line.includes('Spillway'));
  setup(s,{...insertBox,text:line});
  const command=replace('1',line.replace('Spillway','Intake'));
  return {command,invalid:[replace('72','different'),replace('71','overwrite rich text')],verify(a,b){
    assert.ok(a.value.body.includes(line));assert.deepEqual(b.value.body,a.value.body);
    const target=clean(a.value.boxes);target.find(p=>p.id==='1').paragraphs[0].text=command.text;
    assert.deepEqual(b.value.boxes,target);return {before:line,after:command.text,body:b.value.body};
  }};
});
selectBox('D011','turn',s=>{
  setup(s,{...insertBox,text:'甲乙丙丁\n一二三四\nABCD'});
  const command={kind:'word.setTextBoxDirection',drawingId:'1',direction:'eaVert'};
  return {command,invalid:[{...command,direction:'random'}],verify(a,b){
    const expected=clean(a.value);expected.boxes[0].direction='eaVert';
    assert.deepEqual(b.value,expected);return b.value.boxes;
  }};
});
for(const cut of [false,true])selectBox('D110',cut?'cut':'join',s=>{
  setup(s,{...insertBox,text:''});
  if(cut)setup(s,link('1'));
  const command=cut?{...link('72'),unlink:true}:link('1');
  return {command,invalid:[link('71'),link('71','72'),link('72','1'),link('73'),{...link('72','73'),unlink:true},{...link('73'),unlink:true}],
    verify(a,b){
      const box=id=>b.value.boxes.find(p=>p.id===id);
      assert.deepEqual(b.value.body,a.value.body);assert.deepEqual(story(box('71')),story(a.value.boxes[0]));
      assert.deepEqual([box('1').story,box('1').sequence,box('1').continuation],[7,cut?1:2,true]);
      if(cut){
        assert.equal(box('72').story,undefined);assert.equal(box('72').continuation,false);assert.deepEqual(story(box('72')),['']);
      } else assert.deepEqual([box('72').story,box('72').sequence],[7,1]);
      assert.equal(b.value.stories.flat().filter(t=>t==='Record the approval date.').length,1);
      return b.value;
    }};
});
