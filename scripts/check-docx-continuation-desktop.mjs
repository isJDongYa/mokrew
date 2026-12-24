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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8} from 'fflate';
import {buildSync} from 'esbuild';
import {probe,embeddedPicture,tableFixtures} from './check-docx-page-geometry-desktop.mjs';
import {fixture,tablePageFlowFixtures} from './check-docx-table-page-flow-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const checkpointFiles=[tablePageFlowFixtures[0],tableFixtures[1]];
const note='word/annotations/field-notes.xml';

// Record only unpaginated renderer inputs from this open view. Destroy these
// on each close to prevent any earlier layout from leaking into the replay.
function capture() {
  const original=Element.prototype.append,fragments=new Map();
  const add=node=>{
    const id=node.dataset.paragraph||node.dataset.wordTable;
    if(id&&(!fragments.has(id)||node.textContent.length>=fragments.get(id).textContent.length))fragments.set(id,node.cloneNode(true));
  };
  Element.prototype.append=function(...args) {
    if(this.matches('.word-measure') && args[0]?.matches?.('.word-column')) {
      for(const node of args[0].children)add(node);
    }
    if(this.matches('.word-note-content,.word-note-separator'))for(const node of args)if(node instanceof HTMLElement)add(node);
    return original.apply(this,args);
  };
  window.takeInputs=()=>{
    Element.prototype.append=original;
    delete window.takeInputs;
    return fragments;
  };
}

function run(pageDevice,word,revision,tokens) {
  const source=window.takeInputs();
  const root=document.querySelector('.document-body');
  const surface=document.createElement('div');
  surface.className='document-body office-print-measure';
  surface.style.width='1640px';
  root.parentElement.append(surface);
  function execute(options={}) {
    const frames=new Map();
    const render=block=>{
      const node=source.get(block.id);
      if(!node)throw new Error('Unobserved projection '+block.id+' for '+block.type+' in '+JSON.stringify([...source.keys()]));
      for(const child of node.querySelectorAll('[data-word-floating-origin]')) {
        const id=child.dataset.wordFloatingOrigin;
        const picture=word.blocks.find(b=>b.drawingId===id);
        const frame=root.querySelector('[data-word-floating-anchor="'+CSS.escape(id)+'"],[data-word-picture="'+CSS.escape(id)+'"]');
        if(!picture || !frame)throw new Error('Missing anchored object '+id+' '+JSON.stringify(block).slice(0,500));
        frames.set(id,{picture,frame:frame.cloneNode(true)});
      }
      return node.cloneNode(true);
    };
    let saved;
    const transfer=options.uninterrupted?undefined:{revision,environment:'print-reference',receive:state=>saved=state,...options};
    const pages=pageDevice.wordPages(word,surface,render,false,frames,undefined,undefined,undefined,undefined,undefined,transfer);
    surface.replaceChildren(...pages);
    // Compare glyph boundaries as well as paragraph boxes. A widow can
    // move between adjacent lines without changing that paragraph's box.
    function lineStarts(p){
      if(!p.matches('p[data-paragraph]'))return;
      const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      const lines=[],box=p.getBoundingClientRect(),range=new Range();
      const split=new Intl.Segmenter('und',{granularity:'grapheme'});
      let prefix=Number(p.dataset.wordFragmentStart??0);
      for(let t;t=walker.nextNode();){
        for(const {index,segment}of split.segment(t.data)){
          range.setStart(t,index);
          range.setEnd(t,index+segment.length);
          const glyph=range.getBoundingClientRect();
          if(glyph.width<=0)continue;
          const y=Math.round((glyph.top+glyph.height*.5-box.top)*64)/64;
          const previous=lines.at(-1);
          if(!previous||Math.abs(y-previous.y)>glyph.height*.5){
            lines.push({start:prefix+index,x:Math.round((glyph.left-box.left)*64)/64,y});
          }
          lines.at(-1).end=prefix+index+segment.length;
        }
        prefix+=t.length;
      }
      return lines;
    }
    const summary=pages.map(page=>{
      const ref=page.getBoundingClientRect();
      return {section:page.dataset.wordSection,label:page.dataset.pageLabel,
        metrics:pageDevice.wordPageMetrics(page),lines:[...page.querySelectorAll('[data-word-line-number]')].map(n=>n.dataset.wordLineNumber),story:page.dataset.wordStoryType,gutter:page.dataset.gutterSide,
        parts:[...page.querySelectorAll('p[data-paragraph],tr[data-word-row],td,th,.word-note-entry,[data-word-floating-anchor]')].map(node=>{
          const r=node.getBoundingClientRect();
          return {tag:node.tagName,breaks:lineStarts(node),id:node.dataset.paragraph||node.dataset.wordRow||node.dataset.wordCell||
            node.dataset.wordNoteKey||node.dataset.wordFloatingAnchor,start:node.dataset.wordFragmentStart,row:node.dataset.wordRowFragment,
            repeat:node.hasAttribute('data-word-repeated-header'),continued:node.hasAttribute('data-word-footnote-continuation'),
            text:node.matches('p,.word-note-entry')?node.textContent:undefined,span:node.colSpan,
            box:[r.left-ref.left,r.top-ref.top,r.width,r.height].map(n=>Math.round(n*64)/64)};
        })};
    });
    surface.replaceChildren();
    return {saved,summary};
  }
  window.pageTest={
    execute,
    negative(which){
      const invalid=structuredClone(tokens[0]);
      invalid.state.numbering.nextLabel++;
      const change=[{revision:revision+1},{environment:'different-device'},{resume:invalid}][which];
      try{execute({resume:tokens[0],...change})}catch(error){return error.code??error.message}
      return 'accepted';
    },
    resume:i=>execute({resume:tokens[i]}).summary,
    dispose(){source.clear();surface.remove();delete window.pageTest},
  };
}

export async function checkPageCheckpoint(context) {
  const {project,tree,evaluate,shot,until,reopenSavedOffice,passed}=context;
  const name=checkpointFiles[0],copy=assertTestCopy(project,name),test=probe(context,name),d=localDocxDriver(context);
  const noteText=' Inspect the seal and alignment of the gate.';
  const longNote=noteText.repeat(76);
  const prose=' The next shift inspects the hatch and records the water level.'.repeat(62);
  test.prepare((xml,parts)=>{
    const result=fixture(xml,parts);
    parts[note]=strToU8(strFromU8(parts[note]).replace(' Inspect the grease seal before use.',longNote));
    const drawing=embeddedPicture(context,parts,'word/_rels/document.xml.rels')
      .replace('<wp:inline ','<wp:anchor simplePos="0" relativeHeight="50" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" ')
      .replace('<wp:extent','<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>700000</wp:posOffset></wp:positionH>'+
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>60000</wp:posOffset></wp:positionV><wp:extent')
      .replace('<wp:docPr','<wp:wrapSquare wrapText="bothSides"/><wp:docPr').replace('</wp:inline>','</wp:anchor>');
    const tail='<w:p w14:paraId="AEB20009"><w:pPr><w:spacing w:lineRule="exact" w:line="360"/></w:pPr><w:r>'+drawing+'</w:r><w:r><w:t>'+prose.slice(0,187)+'</w:t></w:r></w:p>'+
      '<w:p w14:paraId="AEB20010"><w:pPr><w:spacing w:lineRule="exact" w:line="360"/></w:pPr><w:r><w:t>'+prose+'</w:t></w:r></w:p>';
    return result.replace('<w:gridCol w:w="1800"/>','<w:gridCol w:w="900"/><w:gridCol w:w="900"/>')
      .replaceAll('<w:tcW w:w="1800" w:type="dxa"/>','$&<w:gridSpan w:val="2"/>')
      .replace('>Merged<','>Merged'+' 01234567 簇'.repeat(28)+'<')
      .replace('<w:sectPr>',tail+'<w:sectPr>')
      .replace('w:w="8640" w:h="6720"','w:w="16080" w:h="6720"')
      .replace('</w:sectPr>','<w:lnNumType w:countBy="2" w:start="12" w:restart="continuous"/><w:pgNumType w:start="38"/><w:cols w:num="2" w:space="240"/></w:sectPr>');
  });
  const result={name,source:copy.hash,input:copy.check(),build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()};
  const device=join(tree,'node_modules/@mokrew/growth.document.docx/dist/ui/word/render');
  const script=buildSync({stdin:{contents:`export {wordPages} from './word-pages.js';
    export {wordPageMetrics} from './word-page-metrics.js';`,resolveDir:device},
    platform:'browser',format:'iife',globalName:'pageDevice',write:false,target:'es2024',bundle:true}).outputFiles[0].text;
  const start=()=>evaluate('('+capture.toString()+')()');
  const compute=async(tokens)=>{
    const word=await d.word(),{revision}=await d.status();
    await evaluate('(()=>{'+script+'\nreturn ('+run.toString()+')(pageDevice,'+JSON.stringify(word)+','+revision+','+JSON.stringify(tokens)+')})()');
    try {
      const full=await evaluate('window.pageTest.execute({uninterrupted:true}).summary');
      assert.deepEqual(await evaluate('window.pageTest.execute().summary'),full);
      const jobs=[],resumed=[],negative=[];
      for(let i=1;i<full.length;i++){
        console.log('compute page',i,tokens?'resumed':'first');
        if(!tokens)jobs.push(await evaluate('window.pageTest.execute({after:'+i+',pause:true})'));
        else resumed.push(await evaluate('window.pageTest.resume('+(i-1)+')'));
      }
      if(tokens)for(let i=0;i<3;i++)negative.push(await evaluate('window.pageTest.negative('+i+')'));
      assert.equal((await d.status()).revision,revision);
      for(const [i,job]of jobs.entries())assert.deepEqual(job.summary,full.slice(0,i+1));
      return tokens?{full,resumed,negative,revision}:{full,tokens:jobs.map(j=>j.saved),
        prefixes:jobs.map(j=>j.summary),counts:jobs.map(j=>j.summary.length),revision};
    } finally {await evaluate('window.pageTest.dispose()')}
  };
  await test.open();
  const id=(await d.word()).blocks.find(b=>b.text==='Finish').id;
  const change=async(label,text)=>{
    await until(async()=>(await test.read({scope:'paragraph',id})).text===text,'committed '+label);
    const pages=await test.pages('checkpoint-'+label);
    assert.equal(pages.flatMap(p=>p.items).filter(i=>i.text===text).length,1);
    return pages;
  };
  await test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:6,endOffset:6,text:'ed'});
  await change('edit','Finished');
  await d.history('撤销');await change('undo','Finish');
  await d.history('重做');await change('redo','Finished');
  await test.reopen();
  await change('saved','Finished');
  await start();
  await reopenSavedOffice(name,'.document-body .office-page');
  const pages=await change('cold','Finished');
  result.saved=copy.check();
  await shot('checkpoint-open');
  const first=await compute();
  test.report('checkpoint-before',first);
  console.log('checkpoint state',first.full.length,first.counts,first.tokens.map(t=>[t?.state.next,t?.state.previousColumn,t?.state.notes,t?.state.table?.row]));
  assert.equal(first.full.length,pages.length);
  assert.ok(first.tokens.length>=3&&first.tokens.every(Boolean));
  assert.deepEqual(first.counts,first.tokens.map((_,i)=>i+1));
  assert.deepEqual(first.full.map(p=>p.metrics),pages.map(p=>p.metrics));
  const saved=JSON.parse(JSON.stringify(first.tokens));
  await start();
  await reopenSavedOffice(name,'.document-body .office-page');
  await change('reopened','Finished');
  await shot('checkpoint-reopened');
  const cold=await compute(saved);
  test.report('checkpoint-after',cold);
  assert.deepEqual(cold.full,first.full);
  assert.deepEqual(cold.negative,Array(3).fill('docx-checkpoint-stale'));
  const compare=(a,b)=>{
    if(a===b)return;
    if(!a||!b||typeof a!=='object'||typeof b!=='object')return {path:[],expected:a,observed:b};
    for(const key of new Set([...Object.keys(a),...Object.keys(b)])){
      const diff=compare(a[key],b[key]);
      if(diff){diff.path.unshift(key);return diff}
    }
  };
  result.comparisons=cold.resumed.map((actual,i)=>({after:i+1,pages:actual.length,firstDifference:compare(cold.full.slice(i+1),actual)??null}));
  test.report('checkpoint',result);
  console.log('resume observations',JSON.stringify(result.comparisons).slice(0,1560));
  assert.ok(result.comparisons.every(item=>item.firstDifference===null));
  assert.ok(saved.some(({state:s})=>s.table?.continued&&s.table.cells.some(c=>c.offset>0)));
  assert.ok(saved.some(({state:s})=>s.notes.some(note=>note.continued&&note.offset>0)));
  assert.ok(saved.some(({state:s})=>s.next.offset>0));
  assert.ok(saved.some(({state:s})=>s.previousColumn>0));
  assert.ok(saved.some(({state:s})=>s.wrap.some(item=>item.anchor.wrap==='square')));
  assert.ok(saved.some(({state:s})=>s.numbering.lines?.next>12));
  assert.ok(first.full.some(p=>p.parts.some(q=>q.breaks?.length>4)));
  assert.deepEqual((await test.pages('checkpoint-after-compare')).map(p=>p.metrics),cold.full.map(p=>p.metrics));
  passed('DOCX-07-PG-04','DOCX-07-CP-05');
}

export const flowFiles=[tablePageFlowFixtures[1]];

export async function checkVisibleBudget(ctx) {
  const {project,tree,evaluate,shot,until,mouseClick,openOffice,resize,passed}=ctx;
  const [name]=flowFiles,copy=assertTestCopy(project,name),test=probe(ctx,name),d=localDocxDriver(ctx);
  const text=Array.from({length:211},(_,i)=>'Gate '+String(i).padStart(3,'0')+'  水位记录');
  const body=text.map((line,i)=>'<w:p w14:paraId="AF'+String(i).padStart(6,'0')+'"><w:pPr>'+
    '<w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="420" w:lineRule="exact"/>'+
    '</w:pPr><w:r><w:t>'+line+'</w:t></w:r></w:p>').join('');
  const section='<w:sectPr><w:pgSz w:w="6600" w:h="5800"/><w:pgMar w:left="480" w:right="480" w:top="500" w:bottom="500" w:header="100" w:footer="100"/>'+
    '<w:pgNumType w:start="53"/></w:sectPr>';
  test.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+section+'</w:body>'));
  const result={name,source:copy.hash,input:copy.check(),build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()};
  const paper='.document-body .office-page[data-document-page]';
  await resize(1540,1000);
  await evaluate(`(()=>{
    const original=window.fetch,stages=window.stages=[],pending=window.pending=[];
    window.fetch=async(url,opts)=>{
      const response=await original.call(window,url,opts);
      if(url!=='/api/action'||typeof opts?.body!=='string')return response;
      const {action,args={}}=JSON.parse(opts.body);
      if(action!=='document.preview'||args.view!=='word-paper-positions'||!args.pages.length)return response;
      stages.push({revision:args.revision,serial:args.serial,complete:args.complete,environment:args.environment,
        pages:args.pages.map(p=>p.spans),count:args.pages.length});
      if(!args.complete)await new Promise(resolve=>pending.push(resolve));
      return response;
    };
  })()`);
  await openOffice(name,paper);
  const count=n=>until(()=>evaluate('window.stages.some(stage=>stage.count==='+n+')'),'published physical page '+n);
  const read=page=>test.read({scope:'page',page,limit:80});
  await count(3);
  result.first=await read(3);
  assert.equal(result.first.paginationComplete,false);
  assert.equal(result.first.pageCount,undefined);
  await evaluate(`(()=>{
    const requested=document.querySelector('.document-reading-controls:not([hidden]) .page-controls input[type=number]');
    requested.value='7';
    requested.dispatchEvent(new Event('change',{bubbles:true}));
  })()`);
  await count(7).catch(async error=>{
    console.log('Observed',await evaluate(`({
      stages:window.stages.map(({complete,count,environment})=>[complete,count,environment]),
      current:document.querySelector('.document-reading-controls .page-controls input')?.value,
      count:document.querySelectorAll('${paper}').length,
      cause:document.querySelector('${paper}')?.dataset.wordResumed,
      status:document.querySelector('.word-page-status')?.textContent,
    })`));
    throw error;
  });
  result.seventh=await read(7);
  assert.equal(result.seventh.paginationComplete,false);
  assert.equal(result.seventh.label,'59');
  result.visible=await evaluate(`({
    jump:document.querySelector('.document-reading-controls:not([hidden]) .page-controls input[type=number]').value,
    resumed:document.querySelector('${paper}').dataset.wordResumed
  })`);
  assert.deepEqual(result.visible,{jump:'7',resumed:'jump'});
  await shot('jump-on-partial-layout');
  await evaluate('while(window.pending.length) window.pending.shift()()');
  await until(()=>evaluate('window.stages.some(s=>s.complete)'),'resume after visible page');
  const complete=await test.pages('flow-complete');
  result.stages=await evaluate('window.stages');
  result.cursor=await d.status();
  test.report('budget',result);
  assert.ok(complete.length>7&&complete.at(-1).paginationComplete);
  assert.deepEqual(complete.flatMap(p=>p.items.map(i=>i.text)),text);
  assert.deepEqual(complete[2].items,result.first.items);
  assert.deepEqual(complete[6].items,result.seventh.items);
  assert.deepEqual(complete.map(p=>p.label),complete.map((_,i)=>String(53+i)));
  const projection=pages=>pages.map(p=>({label:p.label,items:p.items,metrics:p.metrics}));
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe('.document-body[data-word-paper-editor]');
  await shot('fresh-full-pass');
  assert.deepEqual(projection(await test.pages('flow-uninterrupted')),projection(complete));
  assert.equal(copy.check(),result.input);
  passed('DOCX-07-PG-05');
}
