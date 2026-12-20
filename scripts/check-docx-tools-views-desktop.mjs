import assert from 'node:assert/strict';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';

export const mixed=['docx-04-multilingual-formatting.docx','docx-53-cedar-well-east-asian-typography.docx'];
const toggles=['导航窗格','属性窗格','显示格式标记','显示域底纹'];
const ribbon='.document-ribbon:not([hidden]) ';
const tool=name=>ribbon+'button[aria-label="'+name+'"]:enabled';
const tab=id=>ribbon+'[data-office-tab="'+id+'"]';
const field='.document-body .office-page [data-word-field-id]';
// Both source documents lack fields. Add one independent witness outside the edited paragraph.
const pageField=xml=>xml.replace('</w:p>','</w:p><w:p w14:paraId="D2000241"><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>');

export async function toolsView(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=mixed[key==='toolsEast'?1:0];
  probe(c,name).prepare(pageField);
  const {d,t,note,history,wait}=await session(c,key,name);
  await c.resize(1980,990);await d.idle();
  const id=(await t.read({scope:'body',limit:3})).items[2].id;
  const paragraph='.document-body .office-page p[data-paragraph="'+id+'"]';
  const read=async()=>{
    const {text,runs}=await t.read({scope:'paragraph',id});
    return {text,runs:runs.map(r=>[r.text,r.fontFamily,r.bold,r.italic,r.color])};
  };
  await d.clickGlyph(paragraph,2);await d.idle();
  const before=await read(),depth=(await d.status()).cursor,at=await d.cursor();
  note('original',{id,before,at});assert.equal(at.id,id);assert.equal(at.offset,2);
  const show=async(i,value)=>{
    if(i===0||i===1)return d.node(i===0?'.office-workspace > .office-nav':'.office-workspace > .office-properties',
      '!!n && !n.hidden==='+value);
    if(i===2)return d.node('.word-format-marks','!!n==='+value);
    return d.node(field,'!!n && getComputedStyle(n).backgroundImage.startsWith("linear-gradient")==='+value);
  };
  const verify=async(i,page,visible)=>{
    const label=page+'-'+i+'-'+visible;
    await c.until(()=>show(i,visible),label+' paper state');
    const pressed=await d.node(tool(toggles[i]),'n?.ariaPressed');
    const cursor=await d.cursor();
    const focus=await c.evaluate('document.activeElement?.className');
    note(label,{cursor,focus,pressed});assert.equal(pressed,String(visible));assert.deepEqual(cursor,at);
  };
  for(const [i,name] of toggles.entries()){
    await d.click(tab('tools'));await verify(i,'tools',false);
    await d.tool(name);await verify(i,'tools',true);await c.shot('on-'+i);
    if(i===2){await d.click(tab('home'));await verify(i,'home',true)}
    await d.click(tab('view'));await verify(i,'view',true);
    await d.tool(name);await verify(i,'view',false);
    if(i===2){
      await d.click(tab('home'));await verify(i,'home',false);
      await d.tool(name);await verify(i,'home',true);
      await d.click(tab('tools'));await verify(i,'tools',true);await d.tool(name);
    } else await d.click(tab('tools'));
    await verify(i,'tools',false);await c.shot('off-'+i);
    assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),before);
  }
  await d.typing('XY');await wait(depth+1);await d.idle();
  const after=await read();note('changed',{after});assert.equal(after.text,before.text.slice(0,2)+'XY'+before.text.slice(2));
  await history('撤销',depth);assert.deepEqual(await read(),before);
  await history('重做',depth+1);assert.deepEqual(await read(),after);
  await t.pages('live');await t.reopen();await t.pages('reopened');assert.deepEqual(await read(),after);
  await c.shot('reopened');c.passed('UI-T303',key);
}
