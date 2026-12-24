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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {docxConstraintOrigins,docxLayoutProfiles,docxLineRules,docxOrphanLines,paragraphPlacement,startDocxReflow,reflowKeys,exactLineExtent,exactLineGrid,fragmentRoom} from '../dist/tree/node_modules/@mokrew/docx-shared/dist/reflow.js';

test('DOCX bands move a feasible keep chain before relaxing the rule on an empty page',()=>{
  const size={height:40,before:0,after:4};
  const band={capacity:50,fullHeight:100,offset:20,used:10,tallest:0,reserved:5,noteHeight:10,collapsed:0};
  const next=n=>n===1?{height:40,before:5,after:0}:undefined;
  const plan=paragraphPlacement(size,band,false,next);
  assert.equal(plan.chain,76);
  assert.equal(plan.keep,true);
  assert.equal(plan.whole,false);
  assert.equal(plan.fits(25,10),true);
  assert.equal(plan.fits(25,11),false);
  const over=paragraphPlacement({...size,height:120},{...band,capacity:100,offset:0,used:0,reserved:0},true,next);
  assert.equal(over.keep,false);
  assert.equal(over.canAdvance,false);
  assert.equal(over.relaxed,166);
});

test('DOCX sparse reflow, changed note state and late font completions cannot replace a newer pass',()=>{
  const cache={};
  function run(font,overrides={}) {
    const pass=startDocxReflow(cache,{blocks:[]},{font});
    for (let n=1;n<=212;n++) {
      const input=JSON.stringify([n,n%2,overrides[n]??'source']);
      if(!pass.lookup('p/'+n,input,n,false))
        pass.store('p/'+n,{input,advances:[],used:1,trailing:0});
    }
    return ()=>JSON.parse(pass.finish());
  }
  assert.equal(run('A')().planned,212);
  const later=run('A',{2:'edit',211:'edit2'})();
  assert.deepEqual(later.affected,[{first:2,last:2},{first:211,last:211}]);
  assert.ok(later.restoredPages.some(r=>r.first===3&&r.last===210));
  const notes=run('A',{2:'edit',211:'edit2',112:'footnote'})();
  assert.deepEqual(notes.affected,[{first:112,last:112}]);
  const late=run('A');
  assert.equal(run('B')().reason,'environment');
  assert.equal(late().published,false);
  assert.equal(run('B')().restored,212);
});

test('exact pitch survives device rounding while oversized boxes and duplicate anchors remain distinct',()=>{
  const pitch=20*4/3;
  assert.equal(exactLineExtent(26.671875,pitch,1/64),pitch);
  assert.equal(exactLineExtent(53.34375,pitch,1/64),2*pitch);
  assert.equal(exactLineExtent(29,pitch,1/64),29);
  assert.deepEqual(reflowKeys(['a','b','c','b',undefined]),['anchor/a','slot/1','anchor/c','slot/3','slot/4']);
  const cache={};
  const layout=(end,width)=>{
    const pass=startDocxReflow(cache,{sections:[{id:'s',startBlockIndex:0,endBlockIndex:end,width}]},{});
    pass.measure('anchor/c','same',()=>1);
    return JSON.parse(pass.finish());
  };
  assert.equal(layout(100,120).measured,1);
  assert.equal(layout(102,120).reused,1);
  assert.equal(layout(102,121).reused,0);
});


test('exact pitch is converted back to the device grid for paragraph splits only',()=>{
  const pitch=20*96/72;
  const grid=exactLineGrid(4*26.671875,pitch,1/64);
  assert.equal(fragmentRoom(80,grid),3*26.671875);
  assert.equal(fragmentRoom(2*pitch-1e-9,grid),2*26.671875);
  assert.equal(fragmentRoom(80-.2,grid),2*26.671875);
  assert.equal(fragmentRoom(80,exactLineGrid(4*pitch+1,pitch,1/64)),80);
  assert.equal(fragmentRoom(-1,grid),-1);
  assert.equal(fragmentRoom(0,grid),0);
  assert.equal(fragmentRoom(80),80);
});


test('DOCX keeps document choices ahead of local layout defaults',()=>{
  const {standard,desktop}=docxLayoutProfiles;
  const extra={id:'proof',version:'1',orphanLines:1};
  assert.equal(docxLineRules({}, {},'120',standard).overflowWrap,undefined);
  assert.equal(docxLineRules({}, {},'120',desktop).overflowWrap,'anywhere');
  assert.equal(docxLineRules({wordWrap:false},{},'120',desktop).overflowWrap,undefined);
  assert.equal(docxLineRules({}, {lineWrapLikeWord6:false},'120',desktop).overflowWrap,undefined);
  assert.equal(docxOrphanLines({widowControl:true},extra),2);
  assert.equal(docxOrphanLines({},extra),1);
  assert.equal(docxOrphanLines({widowControl:false},desktop),1);
  assert.deepEqual(docxLineRules({},{},'汉字',standard),docxLineRules({},{},'汉字',extra));
  assert.deepEqual(docxLineRules({}, {},'120',standard),docxLineRules({}, {},'120',extra));
  const chain={block:{paragraphFormat:{keepWithNext:true}}};
  assert.deepEqual(docxConstraintOrigins([chain,chain,{block:{}},chain,{...chain,before:'page'},chain]),[0,0,0,3,4,4]);
});

test('DOCX discards older checkpoints and scopes style changes to resolved consumers',()=>{
  const cache={last:{environment:{},metrics:new Map(),flow:new Map()}};
  const frame=(size,mode,font)=>{
    const word={styleSheet:{styles:[{id:'heading',fontSize:size}]},blocks:[]};
    const pass=startDocxReflow(cache,word,{mode,font});
    pass.measure('head',JSON.stringify({fontSize:size}),()=>size);
    pass.measure('plain','direct-12',()=>12);
    return JSON.parse(pass.finish());
  };
  assert.equal(frame(12,'standard','a').reason,'schema');
  assert.deepEqual(frame(18,'standard','a').measuredKeys,['head']);
  assert.equal(frame(18,'desktop','a').measured,2);
  assert.deepEqual(frame(18,'desktop','b').invalidatedBy,['font']);
  assert.equal(frame(18,'desktop','a').measured,2);
});

test('DOCX print packaging survives a save of the pinned node only',async()=>{
  const {finishWordPrint}=await import('../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-print-snapshot.js');
  const signal=new AbortController().signal;
  const source={id:'doc',path:'/project/test.docx',revision:7,dirty:true,binding:'A',historyNode:'N'};
  const saved={...source,revision:8,dirty:false,savedNode:'N'};
  const send=async rev=>{if(rev===7)throw new Error('stale');return rev};
  assert.equal(await finishWordPrint(source,signal,async()=>saved,send),8);
  for(const change of [{binding:'B'},{historyNode:'edited'},{savedNode:'edited'},{dirty:true},{revision:9},{id:'other'},{path:'copy'}]){
    await assert.rejects(finishWordPrint(source,signal,async()=>({...saved,...change}),send),/stale/u);
  }
  const abort=new AbortController();
  await assert.rejects(finishWordPrint(source,abort.signal,async()=>{abort.abort();return saved},send),{name:'AbortError'});
});

test('DOCX serialized page checkpoints are detached and bound to the exact flow and environment',async()=>{
  const {docxCheckpointIdentity,saveDocxPageCheckpoint,resumeDocxPageCheckpoint}=
    await import('../dist/tree/node_modules/@mokrew/docx-shared/dist/reflow.js');
  const word={blocks:[{id:'body',text:'北门闸'}]};
  const id=docxCheckpointIdentity(word,5,{font:'A',dpi:144});
  const state={completed:3,section:0,sectionId:'sect',previousColumn:1,nextColumn:0,widths:[500,500],
    next:{block:0,id:'body',offset:1},notes:[{id:'footnote:4',remaining:2,paragraph:'note',offset:9,continued:true}],
    numbering:{nextLabel:42,owners:[['footnote:4',0]],labels:[['footnote:4','4']],assigned:['footnote:4'],pages:[['footnote:4',3]]},
    wrap:[{page:0,id:'picture',outline:[{x:40,y:20}]}]};
  const token=saveDocxPageCheckpoint(id,state);
  const first=resumeDocxPageCheckpoint(id,JSON.parse(JSON.stringify(token)));
  assert.deepEqual(first,state);
  state.notes[0].offset++;
  first.wrap[0].outline[0].x++;
  assert.equal(token.state.notes[0].offset,9);
  assert.equal(token.state.wrap[0].outline[0].x,40);
  const stale={code:'docx-checkpoint-stale'};
  for(const source of [docxCheckpointIdentity(word,6,{font:'A',dpi:144}),
    docxCheckpointIdentity(word,5,{font:'B',dpi:144}),
    docxCheckpointIdentity({...word,blocks:[{id:'body',text:'东门闸'}]},5,{font:'A',dpi:144})])
    assert.throws(()=>resumeDocxPageCheckpoint(source,token),stale);
  token.state.next.offset++;
  assert.throws(()=>resumeDocxPageCheckpoint(id,token),stale);
});

test('a moving Word float pins its later measured page without moving stable peers',async()=>{
  const {docxFloatFeedback}=await import('../dist/tree/node_modules/@mokrew/docx-shared/dist/reflow.js');
  const box=(page,y)=>({id:'picture',page,x:25,y,width:55,height:30});
  const peer={...box(1,30),id:'other'};
  const first=[box(0,250),peer],next=[box(1,30),peer];
  assert.equal(docxFloatFeedback([first],[box(0,250.125),peer]).action,'stable');
  assert.equal(docxFloatFeedback([first],next).action,'continue');
  const cycle=docxFloatFeedback([first,next],first);
  assert.equal(cycle.reason,'float-anchor-cycle');
  assert.equal(cycle.period,2);
  assert.deepEqual(cycle.pinned,next);
  assert.deepEqual([...cycle.changed],['picture']);
  const limit=docxFloatFeedback([first,next,[box(1,41),peer]],[box(1,48),peer]);
  assert.equal(limit.reason,'float-anchor-limit');
  assert.equal(limit.period,0);
  assert.deepEqual([...limit.changed],['picture']);
});

test('a later vertical section or drop cap disallows even an earlier hard-page prefix',async()=>{
  const {docxContinuationLimit,docxVerticalParagraph,initialDocxExtent}=await import('../dist/tree/node_modules/@mokrew/docx-shared/dist/reflow.js');
  const blocks=Array.from({length:120},(_,index)=>({type:'paragraph',paragraphFormat:{pageBreakBefore:index%5===0}}));
  const ordinary={sections:[{pageLayout:{}}],blocks};
  assert.equal(initialDocxExtent(ordinary),15);
  assert.equal(docxContinuationLimit(ordinary),undefined);
  assert.equal(docxVerticalParagraph('tbRl').mode,'vertical-rl');
  assert.equal(docxContinuationLimit({...ordinary,sections:[...ordinary.sections,{pageLayout:{textDirection:'tbRl'}}]}),'vertical');
  const last={type:'paragraph',paragraphFormat:{dropCap:{variant:'drop',lines:3}}};
  const mixed={...ordinary,blocks:[...blocks,last]};
  assert.equal(docxContinuationLimit(mixed),'drop-cap');
  assert.equal(initialDocxExtent(mixed),undefined);
});

test('DOCX continuous columns respect the destination widths and the tallest feasible height',async()=>{
  const {balanceDocxColumns}=await import('../dist/tree/node_modules/@mokrew/docx-shared/dist/reflow.js');
  const byWidth=[[20,30,20,40,20,50],[20,10,20,10,20,10]];
  const measured=byWidth.map(c=>c.map(height=>({height,before:2,after:5})));
  assert.deepEqual(balanceDocxColumns(measured,70),[{start:0,end:2,height:48},{start:2,end:6,height:54}]);
  assert.equal(balanceDocxColumns(measured,50),undefined);
  const full=Array.from({length:12},()=>({height:20,before:0,after:0}));
  assert.deepEqual(balanceDocxColumns([full,full,full],80).map(cell=>cell.end),[4,8,12]);
});
