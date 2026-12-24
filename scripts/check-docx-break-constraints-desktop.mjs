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
// FL-09..FL-12, LY-07. Use the D026 copy to control body height independently
// of local font substitution. Compare pagination against the physical page DOM.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';
import {limitFixtures,probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const breakFixtures=limitFixtures;
export const breakCommandFixtures=['docx-04-multilingual-formatting.docx'];
const page='<w:pageBreakBefore/>';
const together='<w:keepLines/>';
const next='<w:keepNext/>';
const alone='<w:widowControl w:val="0"/>';
const widow='<w:widowControl/>';
const hard='<w:br w:type="page"/>';
const hint='<w:lastRenderedPageBreak/>';
const text=s=>'<w:t>'+s+'</w:t>';
const seq=lines=>lines.map(text).join('<w:br/>');
const sequence=(start,n)=>Array.from({length:n},(_,i)=>start+(i+1));
const pid=id=>'word:para:'+id;
const hash=v=>createHash('sha256').update(v).digest('hex');
const para=(id,content,pr='',height=480)=>'<w:p w14:paraId="'+id+'"><w:pPr>'+pr+'<w:snapToGrid w:val="0"/>'+
  '<w:spacing w:before="0" w:after="0" w:line="'+height+'" w:lineRule="exact"/></w:pPr><w:r>'+
  (typeof content==='string'?content:seq(content))+'</w:r></w:p>';
const table=(id,label,height)=>'<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>'+
  '<w:tblGrid><w:gridCol w:w="7200"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="'+height+'" w:hRule="exact"/></w:trPr>'+
  '<w:tc><w:tcPr><w:tcW w:w="7200" w:type="dxa"/></w:tcPr>'+para(id,[label],'',320)+'</w:tc></w:tr></w:tbl>';
// Usable area = 2400 twips = five 24 pt lines.
const layout='<w:sectPr><w:pgSz w:w="8640" w:h="3600"/>'+
    '<w:pgMar w:top="600" w:bottom="600" w:left="720" w:right="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>';
function readPaperFragments() {
  return Array.from(document.querySelectorAll('.document-body .office-page[data-document-page]'),sheet=>{
    const origin=sheet.getBoundingClientRect().top;
    return Array.from(sheet.querySelectorAll('p[data-paragraph]'),p=>{
      const box=p.getBoundingClientRect();
      return {id:p.dataset.paragraph,text:p.textContent,offset:Number(p.dataset.wordFragmentStart||0),
        top:box.top-origin,height:box.height,rowHeight:p.closest('tr')?.getBoundingClientRect().height,
        break:p.dataset.wordHardBreakBefore,ordinal:p.dataset.wordHardBreakOrdinal,
        editable:p.isContentEditable,continues:p.hasAttribute('data-word-continues')};
    });
  });
}
async function setup(context,content,name=breakFixtures[0]) {
  const api=probe(context,name);
  const {evaluate,until,host,activeDocument,project}=context;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const file=join(project,name);
  const digest=()=>hash(readFileSync(file));
  const source=digest();
  const parts=()=>unzipSync(readFileSync(file));
  const untouched=()=>Object.fromEntries(Object.entries(parts()).filter(([name])=>name!=='word/document.xml')
    .map(([name,bytes])=>[name,hash(bytes)]));
  const original=untouched();
  api.prepare(xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+content+layout+'</w:body>'));
  const input=digest();
  await api.open();
  const initial=(await status()).cursor;
  const view=async (name,step)=>{
    if (step!=null) await until(async()=>(await status()).cursor===initial+step,'history '+step);
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    const history=(await status()).cursor-initial;
    if(step!=null) assert.equal(history,step);
    await until(()=>evaluate('document.fonts.status==="loaded"'),'fonts ready');
    // A command can publish its revision before the paper finishes reflowing.
    // Wait for the new revision's first page before snapshotting the DOM count.
    await until(async()=>{
      try {
        const first=await api.read({scope:'page',page:1,limit:1});
        return first.metrics && first.pageCount===await evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length');
      } catch(error) {
        if(!/排版|页面|布局|分页/u.test(String(error))) throw error;
      }
    },'current layout '+name);
    const pages=await api.pages(name);
    const physical=await evaluate('('+readPaperFragments.toString()+')()');
    const reflow=await evaluate('JSON.parse(document.querySelector(".document-body .office-page[data-document-page]")?.dataset.wordReflow || "null")');
    const rows=physical.map(pg=>pg.map(p=>p.text));
    const reason=pages.map(pg=>pg.metrics.decisions.map(d=>d.reason));
    const logical=pages.map(pg=>pg.items.map(item=>item.text));
    const record={history,reflow,source,input,disk:digest(),physical,rows,logical,reason};
    api.report(name+'-fragments',record);
    // An explicit page break consumes one AST offset but has no paper glyph.
    // All other text and both UTF-16 bounds must agree with the mounted page.
    const actual=pages.map(pg=>pg.items.map(p=>[p.paragraphId,p.startOffset,p.endOffset,p.text]));
    const visible=physical.map(pg=>pg.map(p=>[p.id,p.offset,p.offset+p.text.length,p.text]));
    assert.deepEqual(actual,visible,name);
    assert.ok(physical.every(pg=>pg.length>0 && pg.every(p=>p.height>0 && p.top>=39.9 && p.top+p.height<=200.1)));
    console.log(name,rows.length,'pages',JSON.stringify(reason));
    return record;
  };
  const xml=()=>strFromU8(parts()['word/document.xml']);
  const shot=async (name,n)=>{
    await evaluate('document.querySelector(\'.document-body .office-page[data-document-page="'+n+'"]\').scrollIntoView({block:"center"})');
    await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
    await context.shot(name);
  };
  const compare=async(label,step,expected)=>{
    const restored=await view(label,step);
    const geometry=view=>view.physical.map(pg=>pg.map(({editable,...span})=>span));
    assert.deepEqual(geometry(restored),geometry(expected));
    assert.deepEqual(restored.reason,expected.reason);
    return restored;
  };
  const replay=async (name,before,after)=>{
    await api.history('撤销'); await compare(name+'-undo',0,before);
    await api.history('重做'); await compare(name+'-redo',1,after);
    const previous=await activeDocument();
    await api.reopen();
    assert.notEqual(await activeDocument(),previous);
    await compare(name+'-reopen',null,after);
    const control='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean(document.querySelector('+JSON.stringify(control)+'))')) await context.mouseClick(control);
    await until(()=>evaluate('Boolean(document.querySelector(".office-page p[data-word-paper-text]"))'),'editable after cold open');
    const cold=await compare(name+'-cold',null,after);
    assert.deepEqual(cold.physical,after.physical);
    assert.notEqual(input,digest());
    assert.deepEqual(untouched(),original);
  };
  return {...api,view,xml,replay,shot};
}
export async function checkKeepRules(context) {
  const pair=(prefix,label,rule)=>para(prefix+'0',[label+'Lead'],page,1920)+para(prefix+'1',[label+'1',label+'2'],rule);
  const run=(prefix,label,rowHeight)=>para(prefix+'0',[label+'Lead'],page)+para(prefix+'1',[label+'H1'],next+'<w:outlineLvl w:val="0"/>')+
    para(prefix+'2',[label+'H2'],next+'<w:outlineLvl w:val="1"/>')+para(prefix+'3',[label+'P'],next)+table(prefix+'4',label+'T',rowHeight);
  const contents=pair('C000000','W',widow)+pair('C000001','N',alone)+
    para('C0000020',['KLead'],page,1440)+para('C0000021',sequence('K',3),together+alone)+
    para('C0000030',['LLead'],page)+para('C0000031',sequence('L',13),together+widow)+
    run('C000004','A',480)+run('C000005','B',960)+run('C000006','C',1440)+
    para('C0000070',seq(sequence('X',8))+hard+seq(sequence('Y',3)),page+next+together+widow)+
    para('C0000071',['Z'])+para('C0000080',['Final'],page);
  const test=await setup(context,contents);
  const first=await test.view('rules',0);
  const common=[
    ['KLead'],['K1\nK2\nK3'],
    ['LLead','L1\nL2\nL3\nL4\n'],['L5\nL6\nL7\nL8\nL9\n'],['L10\nL11\nL12\nL13'],
    ['ALead','AH1','AH2','AP','AT'],['BLead'],['BH1','BH2','BP','BT'],
    ['CLead','CH1'],['CH2','CP','CT'],['X1\nX2\nX3\nX4\nX5\n'],['X6\nX7\nX8'],['Y1\nY2\nY3','Z'],['Final'],
  ];
  assert.deepEqual(first.rows,[['WLead'],['W1\nW2'],['NLead','N1\n'],['N2'],...common]);
  assert.deepEqual(first.reason.slice(4),[
    ['keep-lines'],[],['keep-lines-relaxed','paragraph-split'],['keep-lines-relaxed','paragraph-split'],[],
    [],['keep-next'],[],['keep-next-relaxed','keep-next'],[],
    ['keep-lines-relaxed','paragraph-split'],[],[],[],
  ]);
  const pages=first.physical;
  assert.deepEqual([pages[0][0].height,pages[1][0].top,pages[2][1].top,pages[3][0].top],[128,40,168,40]);
  assert.deepEqual([pages[9][1].top,pages[11][0].top,pages[12][1].top,pages[13][0].top],[72,40,72,40]);
  assert.deepEqual([9,11,13].map(i=>pages[i].at(-1).rowHeight),[32,64,96]);
  assert.deepEqual([14,15,16].map(i=>pages[i][0].offset),[0,15,24]);
  await test.shot('rules-on',2);
  await test.shot('rules-short',6);
  await test.shot('rules-oversize',8);
  await test.shot('rules-chain',13);
  await test.shot('rules-combined',16);
  const format=(id,paragraphFormat)=>({kind:'word.setParagraphFormat',paragraphId:pid(id),paragraphFormat});
  await test.edit({kind:'document.batch',commands:[
    format('C0000001',{widowControl:false}),format('C0000011',{widowControl:true}),
    format('C0000021',{keepLines:false}),format('C0000052',{keepWithNext:false}),
  ]});
  const edited=await test.view('rules-changed',1);
  const unlocked=[...common];
  unlocked.splice(0,2,['KLead','K1\nK2\n'],['K3']);
  unlocked.splice(6,2,['BLead','BH1','BH2'],['BP','BT']);
  assert.deepEqual(edited.rows,[['WLead','W1\n'],['W2'],['NLead'],['N1\nN2'],...unlocked]);
  assert.deepEqual(edited.reason.slice(0,4),[['paragraph-split'],[],[],[]]);
  assert.deepEqual(edited.reason[4],['paragraph-split']);
  assert.deepEqual(edited.physical.slice(12),first.physical.slice(12));
  await test.shot('rules-off',2);
  await test.shot('rules-split',5);
  await test.shot('rules-unlinked',11);
  await test.replay('rules',first,edited);
  const saved=test.xml();
  assert.match(saved,/<w:p w14:paraId="C0000001"><w:pPr><w:widowControl w:val="0"\/>/u);
  assert.match(saved,/<w:p w14:paraId="C0000011"><w:pPr><w:widowControl\/>/u);
  assert.equal(saved.match(/<w:keepLines\/>/gu)?.length,2);
  assert.equal(saved.match(/<w:keepNext\/>/gu)?.length,9);
  assert.match(saved,/<w:keepLines w:val="0"\/>/u);
  assert.match(saved,/<w:keepNext w:val="0"\/>/u);
  assert.equal(saved.match(/<w:br w:type="page"\/>/gu)?.length,1);
  await test.shot('rules-reopen',2);
  context.passed('FL-09','FL-10','FL-11','LY-07');
}
export async function checkPageMarkers(context) {
  const group=(n,label,pr,br,old)=>para('C00001'+n+'0',[label+'Lead'],page)+
    para('C00001'+n+'1',br+old+text(label+'Tail'),pr);
  const contents=group(0,'All',page,hard,hint)+group(1,'NoForced',page,'',hint)+
    group(2,'NoBefore','',hard,hint)+group(3,'NoOld',page,hard,'')+group(4,'OnlyOld','','',hint)+
    group(5,'OldFirst','',hint+hard,'')+group(6,'Both',page,hint+hard,'')+
    para('C0000170',text('DoubleStart')+hard+hint+hard+text('DoubleEnd'),page)+para('C0000180',['Final'],page);
  const test=await setup(context,contents);
  const first=await test.view('markers',0);
  const expected=[['AllLead'],[''],['AllTail'],['NoForcedLead'],['NoForcedTail'],['NoBeforeLead'],['NoBeforeTail'],
    ['NoOldLead'],[''],['NoOldTail'],['OnlyOldLead','OnlyOldTail'],['OldFirstLead'],['OldFirstTail'],
    ['BothLead'],[''],['BothTail'],['DoubleStart'],[''],['DoubleEnd'],['Final']];
  assert.deepEqual(first.rows,expected);
  const pages=first.physical;
  assert.deepEqual([1,2,4,6,8,9,12,14,15,16,17,18].map(i=>pages[i][0].offset),[0,1,0,1,0,1,1,0,1,0,12,13]);
  assert.deepEqual([2,6,9,12,15,17,18].map(i=>pages[i][0].ordinal),['0','0','0','0','0','0','1']);
  for(const i of [1,8,14,17]) {
    const p=pages[i][0];
    assert.ok(p.continues && p.editable && p.id===pages[i+1][0].id && p.height===32);
  }
  const drive=localDocxDriver(context);
  const target='.document-body p[data-paragraph="'+pid('C0000101')+'"]:not([data-word-fragment-start])';
  await context.mouseClick(target);
  const position=await drive.cursor();
  test.report('position',position);
  assert.deepEqual(position,{id:pid('C0000101'),offset:0,page:2,visible:true});
  await context.shot('markers-empty');
  await drive.typing('甲');
  const edited=await test.view('markers-changed',1);
  assert.deepEqual(edited.rows,[expected[0],['甲'],...expected.slice(2)]);
  assert.equal(edited.physical[2][0].offset,2);
  await context.shot('markers-typed');
  await test.replay('markers',first,edited);
  const saved=test.xml();
  assert.match(saved,/甲<\/w:t><\/w:r><w:r><w:br w:type="page"\/><w:lastRenderedPageBreak\/><w:t>AllTail<\/w:t>/u);
  assert.equal(saved.match(/<w:br w:type="page"\/>/gu)?.length,7);
  assert.equal(saved.match(/<w:lastRenderedPageBreak\/>/gu)?.length,7);
  await test.shot('markers-reopen',2);
  await test.shot('markers-pair',18);
  context.passed('FL-12');
}




export async function checkBreakCommands(context) {
  const contents=para('C0000200',['Top'])+para('C0000201',['Middle'])+
    table('C0000202','Grid',480)+para('C0000203',['After'])+
    para('C0000204',['ABC'],page)+para('C0000205',['S1','S2','S3'])+para('C0000206',['LR']);
  const test=await setup(context,contents,breakCommandFixtures[0]);
  const drive=localDocxDriver(context);
  const first=await test.view('commands',0);
  const before=await drive.word();
  const tableId=before.blocks.find(b=>b.type==='table').id;
  const anchor=id=>pid('C000020'+id);
  const pageBreak={kind:'word.insertPageBreak'};
  const hardBreak={kind:'word.insertHardBreak',paragraphId:anchor(4),breakType:'page'};
  assert.deepEqual(first.rows,[['Top','Middle','Grid','After'],['ABC','S1\nS2\nS3','LR']]);
  const rejections=[];
  for(const target of [
    {tableId,afterParagraphId:anchor(1)}, {tableId:'word:table:unknown'},
    {position:'before'}, {tableId,position:'inside'}, {afterParagraphId:anchor(2)},
  ]) {
    const prior=await drive.status();
    await assert.rejects(test.edit({...pageBreak,...target}),error=>{
      rejections.push({target,message:error.message});
      return /page break|body paragraph|anchor/iu.test(error.message);
    });
    const current=await drive.status();
    assert.equal(current.revision,prior.revision);
    assert.equal(current.cursor,prior.cursor);
  }
  test.report('rejections',rejections);
  const commands=[
    {...pageBreak,afterParagraphId:anchor(0),position:'before'},
    {...pageBreak,afterParagraphId:anchor(1),position:'before'},
    {...pageBreak,tableId,position:'after'},
    {...hardBreak,offset:1},{...hardBreak,offset:3},
    {kind:'word.splitParagraph',paragraphId:anchor(6),beforeRuns:[{text:'L'}],afterRuns:[{text:'R'}]},
  ];
  test.report('edits',commands);
  await test.edit({kind:'document.batch',commands});
  const changed=await test.view('commands-changed',1);
  const blockInfo=w=>w.blocks.map(b=>({type:b.type,id:b.id,text:b.text,
    breaks:b.runs?.filter(r=>r.break).map(r=>[r.break.kind,r.hardBreakOrdinal])}));
  const after=await drive.word();
  test.report('ast',{before:blockInfo(before),after:blockInfo(after)});
  assert.deepEqual(changed.rows,[[''],['','Top'],['','Middle','Grid'],['','After'],['A'],['B'],['C','S1\nS2\nS3','L'],['R']]);
  const pg=changed.physical;
  assert.ok(pg[0][0].editable && pg[0][0].continues && pg[0][0].id===pg[1][0].id);
  assert.deepEqual([0,1,2,3].map(i=>pg[i][0].offset),[0,1,1,1]);
  assert.deepEqual([4,5,6].map(i=>[pg[i][0].id,pg[i][0].offset]),
    [[anchor(4),0],[anchor(4),2],[anchor(4),4]]);
  assert.equal(after.blocks.length,before.blocks.length+4);
  assert.deepEqual(after.blocks.map(b=>b.type==='table'?'Grid':b.text),
    ['\n','Top','\n','Middle','Grid','\n','After','A\nB\nC','S1\nS2\nS3','L','R']);
  assert.equal(after.blocks[4].id,tableId);
  assert.equal(after.blocks[7].id,anchor(4));
  assert.deepEqual(blockInfo(after)[7].breaks,[['page',0],['page',1]]);
  assert.deepEqual(blockInfo(after)[8].breaks,[['line',undefined],['line',undefined]]);
  assert.notEqual(after.blocks[9].id,after.blocks[10].id);
  await test.shot('commands-start',2);
  await test.shot('commands-table',4);
  await test.shot('commands-inline',6);
  await test.replay('commands',first,changed);
  const saved=test.xml();
  assert.deepEqual(blockInfo(await drive.word()),blockInfo(after));
  assert.equal(saved.match(/<w:br w:type="page"\/>/gu)?.length,5);
  assert.match(saved,/<\/w:tbl><w:p\b[^>]*><w:r><w:br w:type="page"\/><\/w:r><\/w:p><w:p w14:paraId="C0000203"/u);
  await test.shot('commands-reopen',3);
  context.passed('WC-032','WC-034');
}
