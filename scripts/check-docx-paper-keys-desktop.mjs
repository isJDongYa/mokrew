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
// D071 is opened from the isolated file tree. This exercise never uses the
// system clipboard or an OS input source. All edits originate on the paper.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const paperKeyStepFixtures=['docx-46-cedar-well-input-clipboard.docx'];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const pause='new Promise(r=>{requestAnimationFrame(()=>requestAnimationFrame(()=>r(true)));setTimeout(()=>r(true),120)})';
const ribbon='.document-ribbon:not([hidden])';
const id=n=>'word:para:0000460'+n;
const folded=runs=>runs.reduce((all,r)=>{
  const style={bold:!!r.bold,color:r.color??null};
  if(!r.text)return all;
  const previous=all.at(-1);
  if(previous&&previous.bold===style.bold&&previous.color===style.color)previous.text+=r.text;
  else all.push({text:r.text,...style});
  return all;
},[]);
const describe=p=>({id:p.id,text:p.text,style:p.styleId??null,format:p.paragraphFormat??null,runs:folded(p.runs)});

export async function checkPaperKeySteps(context) {
  const {evaluate,until,shot,passed,project,saveDocument,reopenSavedOffice,resize,mouseClick,savedChecklistSamples:out}=context;
  const {scenario,word,line,clickGlyph,typing,press,status,history,observe}=localDocxDriver(context);
  const file=paperKeyStepFixtures[0],path=join(project,file);
  const sample=hash(readFileSync(path));
  assert.equal(sample,'fd5a3a1e6307175c9753cc79e72442611f1dfae883a03bd88d56518e67af44e0');
  const build=readFileSync(join(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','tree-lock.sha256'),'utf8').trim();
  const report={build,sample,file,checkDirectTabDeletion:true,tests:{}};
  let current;
  const write=()=>{if(out)writeFileSync(join(out,'paper-keys.json'),JSON.stringify(report,null,2)+'\n')};
  const settle=()=>evaluate(pause);
  const key=(name,modifiers=0)=>press(name,name,{Enter:13,Backspace:8,ArrowLeft:37,ArrowRight:39,Tab:9}[name],modifiers);
  const point=()=>evaluate('('+function(){
    const s=getSelection();
    const offset=(node,index)=>{
      const owner=(node instanceof Element?node:node?.parentElement)?.closest('[data-paragraph]');
      if(!owner)return null;
      const r=new Range();
      r.selectNodeContents(owner);
      // Blink may put the caret at either end of the tab's text node.
      // Cloning an empty prefix of its wrapper still copies its length.
      const atom=(node instanceof Element?node:node.parentElement)?.closest('[data-word-inline-length]');
      if(atom&&owner.contains(atom)){
        if(atom.hasAttribute('data-word-tab')&&index>0)r.setEndAfter(atom);
        else r.setEndBefore(atom);
      }
      else r.setEnd(node,index);
      const length=n=>n.nodeType===Node.TEXT_NODE?n.length:n.nodeType===Node.ELEMENT_NODE&&n.hasAttribute('data-word-inline-length')
        ?Number(n.dataset.wordInlineLength):[...n.childNodes].reduce((v,e)=>v+length(e),0);
      return {id:owner.dataset.paragraph,offset:Number(owner.dataset.wordFragmentStart??0)+length(r.cloneContents())};
    };
    const p=document.querySelector('.document-body .office-page p[data-paragraph="word:para:00004604"]');
    return {anchor:offset(s.anchorNode,s.anchorOffset),focus:offset(s.focusNode,s.focusOffset),
      dom:{kind:s.focusNode?.nodeName,index:s.focusOffset,tab:!!s.focusNode?.parentElement?.closest('[data-word-tab]')},
      selected:s.toString(),
      soft:p.querySelectorAll('[data-word-soft-break]').length,tab:p.querySelectorAll('[data-word-tab]').length,
      marks:[...document.querySelectorAll('.word-format-mark')].map(m=>m.dataset.wordFormatMark).filter(k=>k==='tab'||k==='soft')};
  }+')()');
  async function snap(step) {
    await settle();
    const w=await word(),st=await status();
    const next={step,cursor:st.cursor,revision:st.revision,paragraphs:w.blocks.length,selection:await point(),
      blocks:w.blocks.slice(1,w.blocks.length===16?5:4).map(describe)};
    current.steps.push(next);
    write();
    return next;
  }
  const at=(s,n,offset)=>{
    const expected={id:typeof n==='number'?id(n):n,offset};
    assert.deepEqual(s.selection.focus,expected,s.step);
    assert.deepEqual(s.selection.anchor,expected,s.step);
  };
  const state=async(step,expected)=>{
    await until(async()=>(await status()).cursor===expected,step+' history '+expected);
    const next=await snap(step);
    assert.equal(next.cursor,expected,step);
    return next;
  };
  async function replay(labels,states,verify){
    for(const [step,index] of labels){
      await history(step);
      const next=await state(step+' '+index,states[index].cursor);
      assert.deepEqual(next.blocks,states[index].blocks,next.step);
      assert.equal(next.paragraphs,states[index].paragraphs,next.step);
      if(verify)verify(next,index);
    }
  }
  async function save(id,final){
    await saveDocument();
    const bytes=readFileSync(path);
    current.saved=hash(bytes);
    if(out)writeFileSync(join(out,id+'.docx'),bytes);
    await reopenSavedOffice(file,'.office-page');
    const after=await snap('reopen');
    assert.deepEqual(after.blocks,final.blocks,id+' native paragraphs and formats on reopen');
    assert.equal(after.paragraphs,final.paragraphs);
    await shot('docx-'+id+'-reopened');
    return strFromU8(unzipSync(bytes)['word/document.xml']);
  }
  async function begin(name){
    current=report.tests[name]={steps:[]};
    if(await evaluate('Boolean(document.querySelector(\'button.document-mode[aria-label="编辑"]\'))'))await mouseClick('button.document-mode[aria-label="编辑"]');
    await observe(ribbon);
    await settle();
    const initial=await snap('begin');
    assert.equal(initial.paragraphs,15);
    return initial;
  }
  async function split(){
    const name='UI-E019',before=await begin(name),depth=before.cursor;
    const original=before.blocks[1];
    const left='Break here: keep',right=' the bold witness';
    assert.equal(original.text,left+right);
    assert.equal(original.format.leftIndent,18);
    const plain={text:'Break here: ',bold:false,color:null};
    const ink=text=>({text,bold:true,color:'#963551'});
    assert.deepEqual(original.runs,[plain,ink('keep'+right)]);
    const verify=(s,separate,typed)=>{
      const a=s.blocks[1],b=s.blocks[2],suffix=(typed?'续':'')+right;
      assert.equal(s.paragraphs,separate?16:15,s.step);
      assert.equal(a.text,separate?left:left+suffix);
      assert.deepEqual(a.runs,[plain,ink('keep'+(separate?'':suffix))]);
      for(const block of separate?[a,b]:[a]){
        assert.equal(block.style,original.style);
        assert.deepEqual(block.format,original.format);
      }
      if(separate){
        assert.equal(b.text,suffix);
        assert.deepEqual(b.runs,[ink(suffix)]);
      }
    };
    await clickGlyph(line('00004603'),left.length);
    at(await snap('after keep'),3,left.length);
    await key('Enter');
    const divided=await state('Enter',depth+1);
    verify(divided,true,false);
    at(divided,divided.blocks[2].id,0);
    await typing('续');
    const typed=await state('insert 续',depth+2);
    verify(typed,true,true);
    at(typed,typed.blocks[2].id,1);
    await key('ArrowLeft');
    at(await snap('ArrowLeft'),typed.blocks[2].id,0);
    await shot('docx-UI-E019-split');
    await key('Backspace');
    const joined=await state('Backspace join',depth+3);
    verify(joined,false,true);
    at(joined,3,left.length);
    await replay([['撤销',2],['撤销',1],['撤销',0],['重做',1],['重做',2],['重做',3]],[before,divided,typed,joined]);
    const xml=await save(name,joined);
    assert.ok(xml.includes('963551'));
    assert.ok(xml.includes('续'));
    passed(name);
  }
  async function softBreak(){
    const name='UI-E020',before=await begin(name),depth=before.cursor;
    const prior=before.blocks.at(-1);
    assert.equal(prior.text,'Soft break witness');
    const index=5;
    const verify=(s,mid)=>{
      const block=s.blocks.at(-1);
      assert.equal(s.paragraphs,15,s.step);
      assert.equal(block.text,'Soft '+mid+'break witness',s.step);
      assert.deepEqual(block.format,prior.format);
      assert.equal(s.selection.soft,Number(mid.includes('\n')));
      assert.equal(s.selection.tab,Number(mid.includes('\t')));
    };
    await clickGlyph(line('00004604'),index);
    at(await snap('before break'),4,index);
    const states=[before];
    for(const [step,invoke,mid] of [['Shift+Enter',()=>key('Enter',8),'\n'],['Tab',()=>key('Tab'),'\n\t'],['insert 续',()=>typing('续'),'\n\t续']]){
      await invoke();
      const s=await state(step,depth+states.length);
      verify(s,mid);
      at(s,4,index+mid.length);
      states.push(s);
    }
    await mouseClick('[role=tab][aria-label="视图"]');
    await mouseClick(ribbon+' button[aria-label="显示格式标记"]');
    for(const k of ['soft','tab'])await observe('.word-format-mark[data-word-format-mark="'+k+'"]');
    const marked=await snap('show formatting marks');
    verify(marked,'\n\t续');
    assert.equal(marked.cursor,depth+3);
    assert.ok(marked.selection.marks.includes('soft')&&marked.selection.marks.includes('tab'));
    await shot('docx-UI-E020-marked');
    await clickGlyph(line('00004604'),index);
    at(await snap('before soft break'),4,index);
    // Also check the adjacent atomic boundary, independently of the
    // three Backspaces from the end of the inserted text below.
    for(const n of [1,2]){
      await key('ArrowRight');
      at(await snap('ArrowRight to tab '+n),4,index+n);
    }
    await key('Backspace');
    const viaArrow=await state('Backspace after tab via arrows',depth+4);
    verify(viaArrow,'\n续');
    at(viaArrow,4,index+1);
    await shot('docx-UI-E020-after-tab-delete');
    await replay([['撤销',3],['重做',4],['撤销',3]],[...states,viaArrow]);
    await clickGlyph(line('00004604'),index);
    at(await snap('before soft break again'),4,index);
    for(const [keyName,n] of [['ArrowRight',1],['ArrowRight',2],['ArrowLeft',1],['ArrowLeft',0],['ArrowRight',1],['ArrowRight',2],['ArrowRight',3]]){
      await key(keyName);
      const moved=await snap(keyName);
      assert.equal(moved.cursor,depth+3);
      at(moved,4,index+n);
    }
    for(const [step,mid] of [['remove text','\n\t'],['remove tab','\n'],['remove soft break','']]){
      await key('Backspace');
      const s=await state(step,depth+states.length);
      verify(s,mid);
      at(s,4,index+mid.length);
      states.push(s);
    }
    await replay([['撤销',5],['撤销',4],['撤销',3],['重做',4],['重做',5],['重做',6],['撤销',5],['撤销',4],['撤销',3]],states);
    const xml=await save(name,states[3]);
    const scope=xml.match(/<w:p\b[^>]*w14:paraId="00004604"[^>]*>[\s\S]*?<\/w:p>/u)?.[0];
    assert.equal(scope?.match(/<w:br\b/gu)?.length,1);
    assert.equal(scope?.match(/<w:tab\b/gu)?.length,1);
    assert.ok(scope.includes('续'));
    passed(name);
  }
  async function words(){
    const name='UI-E014',before=await begin(name),depth=before.cursor;
    const original=before.blocks[0].text;
    assert.equal(original,'Alpha bravo charlie delta');
    await clickGlyph(line('00004602'),0);
    at(await snap('before Alpha'),2,0);
    await key('ArrowRight',1);
    const start=await snap('Option+Right');
    const from=start.selection.focus.offset;
    assert.ok([5,6].includes(from));
    at(start,2,from);
    await key('ArrowRight',9);
    const range=await snap('Option+Shift+Right');
    const to=range.selection.focus.offset;
    assert.deepEqual(range.selection.anchor,start.selection.focus);
    assert.ok([11,12].includes(to));
    assert.equal(range.selection.selected,original.slice(from,to));
    assert.equal(range.selection.selected.trim(),'bravo');
    assert.equal(range.cursor,depth);
    current.boundary={from,to,value:range.selection.selected,leftSpace:from===5,rightSpace:to===12};
    await shot('docx-UI-E014-selected');
    await key('Backspace');
    const changed=await state('delete selected word',depth+1);
    assert.equal(changed.blocks[0].text,original.slice(0,from)+original.slice(to));
    assert.match(changed.blocks[0].text,/^Alpha *charlie delta$/u);
    at(changed,2,from);
    await replay([['撤销',0],['重做',1]],[before,changed],(s,n)=>{
      if(n===0){
        assert.equal(s.selection.selected,range.selection.selected);
        assert.deepEqual(s.selection.anchor,range.selection.anchor);
        assert.deepEqual(s.selection.focus,range.selection.focus);
      }
    });
    await save(name,changed);
    passed(name);
  }
  await resize(1610,990);
  await scenario(file);
  const cases={'UI-E019':split,'UI-E020':softBreak,'UI-E014':words};
  const requested=process.env.MOKREW_DOCX_KEY_CHECK??'all';
  assert.ok(requested==='all'||Object.hasOwn(cases,requested));
  for(const [name,test] of Object.entries(cases))if(requested==='all'||requested===name)await test();
  write();
}
