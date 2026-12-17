// Run one isolated P094 stage. A/C move the second shape of the morph pair.
// B edits the duration in the External-first path. The next stage reads the saved copy.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync} from 'fflate';
import {changedParts,runHandoff,sha256} from './pptx-external-agent-roundtrip.mjs';

const [source,dir,step,mode,expectedInput]=process.argv.slice(2);
// Verify the exact value written by the preceding editor. A 1.80 s entry in
// External on macOS produced 1799 ms. Keep that difference visible at the boundary.
const fromExternal=Number(expectedInput);
if(step==='C'||step==='verify')assert.ok(Number.isInteger(fromExternal)&&fromExternal>0);
assert.ok(['A','B','C','verify'].includes(step));
assert.ok(['inplace','saveAs'].includes(mode));
const location=resolve(dir,'P094');
mkdirSync(location,{recursive:true});
const output=join(location,step+'.pptx');
const slideId='258',shapeId='6';
const inspect=async(read,changed)=>{
  const current=(await read({scope:'shape',slideId,shapeId,detail:true})).shape;
  const previous=(await read({scope:'shape',slideId:'257',shapeId,detail:true})).shape;
  const timing=id=>read({scope:'timing',slideId:id,detail:true});
  const first=await timing('256'),peer=await timing('257'),third=await timing(slideId);
  const {transition,transitionPlayback:playback}=third;
  const {sound}=first.transition;
  assert.equal(sound.name,'harbor-cue.wav');
  assert.equal(first.transition.direction,'u');
  assert.equal(transition.type,'morph');
  assert.equal(transition.morphOption,'byWord');
  assert.equal(current.name,'body-0');
  assert.equal(current.name,previous.name);
  assert.equal(previous.bounds.x,933450);
  assert.equal(previous.bounds.y,2066925);
  if(step!=='verify'){
    assert.equal(current.bounds.x,{A:changed?1060450:933450,B:1148715,C:1060450}[step]);
    assert.equal(current.bounds.y,step==='C'&&changed?2130425:2066925);
    assert.equal(transition.durationMs,step==='C'?fromExternal:step==='B'&&changed?1800:1250);
  }else{
    const wm=fromExternal===1800;
    assert.equal(current.bounds.x,wm?1148715:1060450);
    assert.equal(current.bounds.y,wm?2282190:2130425);
    assert.equal(transition.durationMs,fromExternal);
  }
  assert.equal(playback.mode,'word');
  assert.ok(playback.matches.items.some(m=>m.from===shapeId&&m.to===shapeId));
  return {bounds:current.bounds,peer:previous.bounds,pair:current.name,transition,sound,
    details:{first:first.transition,second:peer.transition,fallback:third.transitionFallback,playback}};
};
const command=state=>step==='B'?{kind:'presentation.setSlideTransition',slideId,transition:{...state.transition,durationMs:1800}}
  :{kind:'presentation.setShapeTransform',slideId,shapeId,bounds:{...state.bounds,...(step==='A'?{x:1060450}:{y:2130425})}};
await runHandoff(resolve(source),output,{
  command:step==='verify'?undefined:command,saveAs:mode==='saveAs'&&step!=='verify',inspect,
  packageCheck(input,bytes,state){
    const parts=changedParts(input,bytes);
    assert.deepEqual(parts,step==='verify'?[]:['ppt/slides/slide3.xml']);
    const sound=unzipSync(bytes)[state.sound.resourceId];
    assert.ok(sound?.length);
    return {parts,audioSha256:sha256(sound)};
  },
});
const result=JSON.parse(readFileSync(output+'.json','utf8'));
const selected=({label,revision,details,...data})=>data;
const baseline=selected(result.states[0]),observed=selected(result.states.at(-1));
if(step!=='verify'){
  assert.deepEqual(observed,selected(result.states[1]));
  const expected=structuredClone(baseline);
  if(step==='B')expected.transition.durationMs=1800;
  else if(step==='A')expected.bounds.x=1060450;
  else expected.bounds.y=2130425;
  assert.deepEqual(observed,expected);
  const {tree,input,output:to,parts}=result;
  const reference={tree,source:input,baseline,stages:[{step,kind:command(baseline).kind,from:input,to,parts,observed}]};
  writeFileSync(join(location,'report.json'),JSON.stringify(reference,null,2)+'\n',{flag:'wx'});
}else{
  assert.deepEqual(observed,baseline);
  assert.equal(result.input,result.output);
  const reference={tree:result.tree,source:result.input,baseline,stages:[],verify:true};
  writeFileSync(join(location,'report.json'),JSON.stringify(reference,null,2)+'\n',{flag:'wx'});
}
