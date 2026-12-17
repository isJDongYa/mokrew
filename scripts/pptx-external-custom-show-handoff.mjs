// P054. One side of a handoff, opening the actual previous file. The same
// pinned observation is used for live edits, history and a cold file open.
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { changedParts, runHandoff, sha256 } from './pptx-external-agent-roundtrip.mjs';

const order=['256','257','258','259','260'];
const hidden=[false,false,true,false,false];
const routes=[['256','259','260'],['259','256','260'],['259','256','260'],['259','260','256']];
const original='Section A main';
const name='Short briefing';
const fixture='pptx-09-native-show-settings.pptx';

async function main() {
  const [input,root]=process.argv.slice(2,4).map(p=>resolve(p));
  const [direction,mode,step]=process.argv.slice(4);
  assert(['WM','MW'].includes(direction));
  assert(['inplace','saveAs'].includes(mode));
  const index=['A','B','C','verify'].indexOf(step);
  assert(index>=0);
  const heading=direction+' P054 '+(mode==='saveAs'?'Save':'Inplace');
  const edit=index!==3;
  const output=join(root,'agent.pptx');
  mkdirSync(root);
  const inspect=async(read,changed)=>{
    const level=index+Number(changed&&edit);
    const list=await read({scope:'slides',detail:true});
    assert.deepEqual(list.slides.items.map(v=>v.slideId),order);
    assert.deepEqual(list.slides.items.map(v=>v.hidden),hidden);
    assert.deepEqual(list.showProperties.selection,{kind:'range',start:2,end:4});
    assert.deepEqual(list.showOrder.items.map(v=>v.page),[2,4]);
    assert.deepEqual(list.customShows.items,[{id:'1',name,count:3}]);
    const id=list.customShows.items[0].id;
    const selection={scope:'slides',detail:true,customShowId:id,limit:2};
    const first=await read(selection);
    assert.deepEqual(first.customShow,list.customShows.items[0]);
    assert.equal(first.members.total,3);
    assert.equal(first.members.nextOffset,2);
    const second=await read({...selection,offset:first.members.nextOffset});
    assert.deepEqual(second.customShow,first.customShow);
    assert.equal(second.members.total,3);
    assert.equal(second.members.nextOffset,undefined);
    const members=first.members.items.concat(second.members.items);
    assert.deepEqual(members,routes[level].map((slideId,i)=>({
      position:i+1,slideId,page:order.indexOf(slideId)+1,hidden:false,nodeId:'pptx:slide:'+slideId,
    })));
    const slideId=order[1];
    const slide=await read({scope:'slide',slideId});
    const title=slide.shapes.items.find(v=>v.name==='title');
    assert.equal(title.shapeId,'2');
    const text=await read({scope:'text',slideId,shapeId:title.shapeId,detail:true});
    assert.equal(text.paragraphs.total,1);
    const value=text.paragraphs.items[0].text;
    assert.equal(value,level>=2?heading:original);
    return {order,show:name,route:members.map(v=>v.slideId),heading:value,id,members,
      active:list.showOrder.items.map(v=>v.page),slideId,shapeId:title.shapeId};
  };
  const command=state=>step==='B'?
    {kind:'presentation.setShapeTextCharacters',slideId:state.slideId,shapeId:state.shapeId,
      replacements:[{paragraphIndex:0,runIndex:0,expected:state.heading,text:heading}]}:
    {kind:'presentation.updateCustomShow',customShowId:state.id,slideIds:routes[index+1]};
  const packageCheck=(before,after)=>{
    const parts=changedParts(before,after);
    assert.deepEqual(parts,!edit?[]:[step==='B'?'ppt/slides/slide2.xml':'ppt/presentation.xml']);
    if (!edit) assert.deepEqual(before,after);
    return {direction,mode,step,parts};
  };
  await runHandoff(input,output,{inspect,packageCheck,command:edit?command:undefined,saveAs:edit&&mode==='saveAs'});
  const result=JSON.parse(readFileSync(output+'.json','utf8'));
  const simple=({order,show,route,heading})=>({order,show,route,heading});
  const state=result.states.at(-1);
  assert.deepEqual(result.states.map(s=>s.label),edit?['before','live','undo','redo','reopen']:['before','reopen']);
  if(edit)assert.deepEqual(simple(state),simple(result.states[1]));
  const folder=join(root,'reference','P054');
  mkdirSync(folder,{recursive:true});
  const report={code:'P054',tree:result.tree,source:sha256(readFileSync(input)),fixture,
    baseline:simple(result.states[0]),stages:[],verify:!edit,heading};
  if(edit){
    const stage={step,observed:simple(state),kind:command(state).kind,parts:result.parts,to:result.output,from:report.source};
    report.stages.push(stage);
    copyFileSync(output,join(folder,step+'.pptx'));
  }
  writeFileSync(join(folder,'report.json'),JSON.stringify(report,null,2)+'\n',{flag:'wx'});
}

if(process.argv[1] && pathToFileURL(resolve(process.argv[1])).href===import.meta.url)await main();
