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
// Pass only the single-line FLOW paragraph metrics and the authored page
// budget to the production paginator in a fresh Node process. Keep all
// observed page/line assignments out of that process's input.
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

export const flowFixtures=['arch07-flow-d0660ee7.docx'];
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const solver = `
  import assert from 'node:assert/strict';
  import {readFileSync,writeFileSync} from 'node:fs';
  import {pathToFileURL} from 'node:url';
  const [module,source,dest]=process.argv.slice(1);
  assert.equal(typeof document,'undefined');
  const {paragraphPlacement,exactLineExtent}=await import(pathToFileURL(module));
  const {capacity,metrics}=JSON.parse(readFileSync(source,'utf8'));
  const result=[];
  let used=0,page=1,last=0;
  for (const m of metrics) {
    const {id,before,after,length}=m;
    const h=exactLineExtent(m.height,m.pitch,1/64);
    const size={before,after,height:h+before+after};
    const decide=()=>paragraphPlacement(size,{capacity,fullHeight:capacity,offset:0,
      used,tallest:0,reserved:0,noteHeight:0,collapsed:Math.min(last,before)},false,()=>undefined);
    const current=decide();
    if (!current.whole) {
      assert.ok(current.canAdvance);
      page++;
      used=last=0;
      assert.ok(decide().whole);
    }
    result.push({id,page,start:0,end:length});
    used+=size.height-Math.min(last,before);
    last=after;
  }
  writeFileSync(dest,JSON.stringify(result)+'\\n');
`;

export async function checkDocxFlow(ctx) {
  const {openOffice,resize,hit,until,evaluate,host,workspace,activeDocument,tree,
    project,savedChecklistSamples:out,shot}=ctx;
  const [name]=flowFixtures;
  const bytes=readFileSync(join(project,name));
  const write=(file,data)=>writeFileSync(join(out,file),JSON.stringify(data)+'\n');
  const paper='.document-body .office-page[data-document-page]';
  const paragraphs=paper+' p[data-paragraph]';
  // The section's physical dimensions are independent of how many lines
  // happen to fit. Verify this specific fixture, including its flow flags.
  const xml=Buffer.from(unzipSync(bytes)['word/document.xml']).toString();
  const settings=xml.split('<w:sectPr').at(-1);
  const twips=(part,key)=>Number(settings.split('<w:'+part+' ')[1].split('/>')[0].split('w:'+key+'="')[1].split('"')[0]);
  const paperSize=[twips('pgSz','h'),twips('pgMar','top'),twips('pgMar','bottom')];
  assert.deepEqual(paperSize,[10000,1000,1000]);
  const capacity=(paperSize[0]-paperSize[1]-paperSize[2])/15;
  const flow=xml.split('</w:p>').filter(p=>p.includes('FLOW   '));
  assert.equal(flow.length,4000);
  for (const [i,p] of flow.entries()) {
    for (const rule of ['keepNext','keepLines','widowControl']) assert.ok(p.includes('<w:'+rule+' w:val="0"'));
    assert.equal(p.includes('<w:pageBreakBefore w:val="0"'),i>0);
    assert.ok(p.includes('w:line="400" w:lineRule="exact"'));
  }
  await resize(1560,980);
  await openOffice(name,paragraphs);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id,workspace:workspace.id});
  const check = async label=>{
    await hit('paper editing','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('document.querySelectorAll(".document-body[data-word-paper-editor] p[data-paragraph]").length>=4122'),'complete editable flow',60000);
    const measured=await evaluate(`(async()=>{
      await document.fonts.ready;
      await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)));
      const seen=[], metrics=[];
      const pages=[...document.querySelectorAll('${paper}')];
      let first;
      for (const [n,page] of pages.entries()) {
        for (const p of page.querySelectorAll('p[data-paragraph]')) {
          const text=p.textContent;
          if(!text.startsWith('FLOW   ')) continue;
          const css=getComputedStyle(p);
          const range=document.createRange();
          range.selectNodeContents(p);
          const rows=new Set([...range.getClientRects()].filter(b=>b.width>0).map(b=>b.y));
          if(rows.size!==1) throw new Error('Expected a single ordinary line');
          if(!p.style.lineHeight.endsWith('pt')||p.dataset.wordLineRule!=='exact') throw new Error('Expected exact line spacing');
          const id=p.dataset.paragraph;
          const start=Number(p.dataset.wordFragmentStart||0);
          first??=n;
          seen.push({id,page:n-first+1,start,end:start+text.length});
          metrics.push({id,before:parseFloat(css.marginTop),after:parseFloat(css.marginBottom),
            pitch:parseFloat(p.style.lineHeight)*4/3,height:p.getBoundingClientRect().height,length:text.length});
        }
      }
      return {first:first+1,seen,metrics};
    })()`);
    assert.equal(measured.seen.length,4000);
    assert.equal(new Set(measured.seen.map(m=>m.id)).size,4000);
    assert.equal(measured.first,13);
    for (const m of measured.metrics) {
      assert.equal(m.before+m.after,0);
      assert.ok(Math.abs(m.height-m.pitch)<1/64);
    }
    write(label+'.json',measured.seen);
    return measured;
  };
  const initial=await status();
  const root=()=>host.runtime.tree.startById('mokrew.document.docx').get(id).native.ast();
  const before=root();
  assert.equal(initial.mode,'read');
  const input=await check('device');
  const first=await status();
  assert.equal(first.mode,'edit');
  const module=join(tree,'node_modules/@mokrew/docx-shared/dist/reflow.js');
  const predict=(capacity,file)=>{
    write('input-'+file+'.json',{capacity,metrics:input.metrics});
    execFileSync(process.execPath,['--input-type=module','-e',solver,module,join(out,'input-'+file+'.json'),join(out,file+'.json')]);
    return JSON.parse(readFileSync(join(out,file+'.json'),'utf8'));
  };
  const table=predict(capacity,'headless');
  const diff=table.findIndex((line,i)=>JSON.stringify(line)!==JSON.stringify(input.seen[i]));
  assert.equal(diff,-1,'first different line '+diff);
  assert.equal(table.at(-1).page,200);
  const shorter=predict(capacity-input.metrics[0].pitch,'shorter');
  assert.equal(shorter.findIndex(t=>t.page!==table[0].page),19);
  assert.equal(table.findIndex(t=>t.page!==table[0].page),20);
  await hit('leave paper editing','button.document-mode[aria-label="只读"]');
  await until(async()=> (await status()).mode==='read','read mode');
  const read=await status();
  const live=await check('redisplayed');
  assert.deepEqual(live.seen,table);
  const final=await status();
  // Each explicit read/edit switch advances the v1 status revision.
  // Check that the three mode switches are the only revisions and that
  // no transition published a new content root or history node.
  const transitions=[initial,first,read,final].map(({revision,historyNode,dirty,mode,cursor,version})=>
    ({revision,historyNode,dirty,mode,cursor,version}));
  assert.deepEqual(transitions.map(t=>t.mode),['read','edit','read','edit']);
  transitions.forEach((state,i)=>{
    assert.equal(state.revision,initial.revision+i);
    assert.equal(state.historyNode,initial.historyNode);
    assert.equal(state.dirty,false);
    assert.equal(state.cursor,initial.cursor);
    assert.equal(state.version,initial.version);
  });
  assert.ok(before===root());
  assert.equal(sha(readFileSync(join(project,name))),sha(bytes));
  const result={name,build:sha(readFileSync(join(tree,'tree-lock.json'))),source:sha(bytes),solver:sha(readFileSync(module)),
    paperSize,capacity,from:input.first,count:table.length,pages:table.at(-1).page,shorter:shorter.at(-1).page,
    transitions,sameRoot:true,verified:true};
  write('report.json',result);
  await shot('device-reflow');
  console.log('DOCX measured flow',result);
}
