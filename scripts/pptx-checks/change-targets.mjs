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
// MS-PPTX §5.3 and MS-ODRAWXML §5.27. References in a change log are
// historical. Editing the exhibit must neither edit nor transfer its history.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { buildId, documentSamples, installed } from '../document-check.mjs';
import { verifyParts } from './support/verify-parts.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { session as runtime } from './support/deck.mjs';
import { archiveModes, writeCopy } from './support/native-edits.mjs';

const { sample, fixtures, output: out } = documentSamples('pptx','change-targets');
const build = buildId();
after(() => verifyParts('change-target-parts',[fixtures,out],{ schemas:false }));
const { createPptxDocumentSession: open } = await runtime();
const {readOoxmlArchive,writeOoxmlArchive,readArchiveText,writeArchiveText} = await installed('document/dist/opc/opc/package.js');
const {updateOoxmlRelationships} = await installed('document/dist/opc/ooxml/relationships.js');
const {updateOoxmlContentTypes} = await installed('document/dist/opc/ooxml/contentTypes.js');
const original = 'regressions/xsd-comment-extensions/pptx-comment-change-moniker-owners.pptx';
const sourcePart = 'ppt/changesInfo/comment-owner-changes.xml';
const originalBytes = sample(original);
const archive = readOoxmlArchive(originalBytes);
const log = readArchiveText(archive,sourcePart);
const section = 'change-targets';
const inspect = (doc,query={})=>doc.inspectPackage({section,...query});
const records = doc=>inspect(doc).rows.map(entry=>entry.detail);
const info = (rows,kind)=>rows.find(item=>item.kind===kind);
const pc = 'http://schemas.microsoft.com/office/powerpoint/2013/main/command';
const ac = 'http://schemas.microsoft.com/office/drawing/2013/main/command';
const docMk = '<pc:docMk/>';
const side = 'ppt/changesInfo/test-references.xml';

function edited(doc,command) {
  const before = doc.ast(), prior = records(doc);
  const {operation,...fields}=command;
  const edit = {kind:'presentation.'+operation,...fields};
  assert.ok(doc.preflight(edit).changed);
  assert.equal(doc.ast(),before);
  const result = doc.apply(edit);
  assert.equal(result.changed,true);
  const after = doc.ast(), next = records(doc);
  assert.ok(doc.undo());
  assert.strictEqual(doc.ast(),before);
  assert.deepEqual(records(doc),prior);
  assert.ok(doc.redo());
  assert.strictEqual(doc.ast(),after);
  assert.deepEqual(records(doc),next);
  return next;
}

function supplier(name,xml,part=side) {
  const source = readOoxmlArchive(sample(name));
  writeArchiveText(source,part,xml);
  if (part===side) {
    updateOoxmlRelationships(source,'ppt/presentation.xml',{upsert:[{ id:'rChangesTest',
      type:'http://schemas.microsoft.com/office/2016/11/relationships/changesInfo',
      target:'changesInfo/test-references.xml',targetMode:'Internal' }]});
    updateOoxmlContentTypes(source,{overrides:{[part]:'application/vnd.ms-powerpoint.changesinfo+xml'}});
  }
  return writeOoxmlArchive(source);
}

function scenario(id,name,bytes,part,body) {
  const path = join(out,id+'-source.pptx');
  writeFileSync(path,bytes);
  const doc = open(path,readFileSync(path));
  try {
    const trace = {build,id,name,part,parent:sha(sample(name)),source:sha(bytes),history:sha(readOoxmlArchive(bytes).get(part)),
      initial:records(doc),writes:[]};
    assert.equal(inspect(doc).basis,'ast');
    assert.equal(doc.lastCompilation(),undefined);
    assert.deepEqual(inspect(doc,{limit:1,offset:1}).rows,[inspect(doc).rows[1]]);
    assert.throws(()=>inspect(doc,{limit:101}));
    assert.equal(inspect(doc,{query:'missing'}).total,trace.initial.filter(x=>x.status==='missing').length);
    const originalHistory = doc.ast().presentation.changesInfo;
    function save(label) {
      assert.equal(doc.ast().presentation.changesInfo,originalHistory);
      for (const archiveMode of archiveModes) {
        const file = id+'-'+label+'-'+archiveMode+'.pptx';
        const path = join(out,file);
        const saved = writeCopy(doc,path,archiveMode);
        assert.equal(sha(readOoxmlArchive(saved).get(part)),trace.history);
        const cold = open(path,saved);
        try {
          assert.deepEqual(cold.ast().presentation.changesInfo,originalHistory);
          assert.deepEqual(records(cold),records(doc));
          trace.writes.push({label,file,sha256:sha(saved),items:records(cold)});
        } finally { cold.close() }
      }
    }
    body(doc,save,trace);
    assert.deepEqual(readFileSync(path),bytes);
    writeFileSync(join(out,id+'.json'),JSON.stringify(trace)+'\n');
  } finally { doc.close() }
}

test('P194 owner migration, comment removal and historical targets',()=>{
  scenario('owners',original,originalBytes,sourcePart,(doc,save,trace)=>{
    const order = ['document','slide','comment','modernComment','reply','master','layout','author'];
    assert.deepEqual(trace.initial.map(x=>x.kind),order);
    assert.ok(trace.initial.every(x=>x.status==='matched'));
    const slideId = '256';
    const first = doc.ast().presentation.slides[0];
    edited(doc,{operation:'duplicateSlide',slideId});
    const copyId = doc.ast().presentation.slides.at(-1).id;
    const moved = edited(doc,{operation:'moveSlide',slideId:copyId,position:0});
    assert.deepEqual(moved,trace.initial.map(row=>row.page?{...row,page:2}:row));
    assert.ok(moved.filter(row=>row.page).every(row=>row.slideId===slideId));
    save('move');
    const afterComment = edited(doc,{operation:'deleteComment',slideId,commentId:'1',authorId:'0'});
    assert.equal(info(afterComment,'comment').status,'missing');
    assert.equal(info(afterComment,'modernComment').status,'matched');
    save('legacy');
    const afterThread = edited(doc,{operation:'deleteModernComment',slideId,commentId:first.modernComments[0].id});
    for (const kind of ['modernComment','reply']) assert.equal(info(afterThread,kind).status,'missing');
    save('thread');
    const removed = edited(doc,{operation:'deleteSlide',slideId});
    for (const kind of ['slide','comment','modernComment','reply']) assert.equal(info(removed,kind).status,'missing');
    assert.equal(info(removed,'layout').status,'matched');
    save('deleted');
  });
});

const missing = [
  ['author','<pc:cmAuthorMk ', 'id="0"','id="52"','missing'],
  ['comment','<pc:cmMk ', 'idx="1"','idx="89"','missing'],
  ['layout','<pc:sldLayoutMk ', '2104248530','2104248531','stale'],
  ['reply','<pc2:cmRplyMk ', 'AA185}','AA186}','missing'],
  ['master',null,'2104248529','2104248531','stale'],
  ['slide',null,'2104248528','2104248531','stale'],
  ['modernComment',null,'AA182}','AA181}','missing'],
];
for (const [kind,prefix,from,to,status] of missing) test('Stale or removed '+kind,()=>{
  const xml = prefix ? log.slice(0,log.indexOf(prefix))+log.slice(log.indexOf(prefix)).replace(from,to) : log.replaceAll(from,to);
  assert.notEqual(xml,log);
  scenario('bad-'+kind,original,supplier(original,xml,sourcePart),sourcePart,(doc,save,trace)=>{
    assert.equal(info(trace.initial,kind).status,status);
    if (kind==='master') assert.equal(info(trace.initial,'layout').status,'stale');
    if (kind==='modernComment') assert.equal(info(trace.initial,'reply').status,'missing');
    const next = edited(doc,{operation:'moveSlide',slideId:'256',position:1});
    assert.equal(info(next,kind).status,status);
    save('move');
  });
});

test('Owner sequences reject swapped, missing and mismatched parent identifiers',()=>{
  const rejected = [];
  for (const [tag,mutate] of [
    ['pc:docMkLst',s=>s.replace('docMk ','sldMk ')],
    ['pc:sldMkLst',s=>s.replace('docMk ','cmMk ')],
    ['pc:sldMasterMkLst',s=>s.replace('docMk ','sldMk ')],
    ['pc:sldLayoutMkLst',s=>s.replace('2147483648','2147483649')],
    ['pc:cmMkLst',s=>s.replace('256','257')],
    ['pc:cmAuthorMkLst',s=>s.replace('docMk ','cmMk ')],
    ['pc2:cmMkLst',s=>s.replace('256','257')],
    ['pc2:cmRplyMkLst',s=>s.replace('AA182}','AA180}')],
  ]) {
    const begin = log.indexOf('<'+tag+'>'), end = log.indexOf('</'+tag+'>',begin);
    assert.ok(begin>0&&end>begin);
    const xml = log.slice(0,begin)+mutate(log.slice(begin,end))+log.slice(end);
    assert.notEqual(xml,log);
    const bytes = supplier(original,xml,sourcePart);
    assert.throws(()=>open(original,bytes),error=>{
      rejected.push({tag,message:error.message,sha256:sha(bytes)});
      if (tag === 'pc2:cmMkLst') assert.match(error.message,/does not match its parent/u);
      if (tag === 'pc2:cmRplyMkLst') assert.match(error.message,/does not match its parent comment/u);
      return /moniker/u.test(error.message);
    });
  }
  writeFileSync(join(out,'invalid.json'),JSON.stringify(rejected)+'\n');
});

const sets = [
  ['shape','sp','sp','06-embedded-pictures-and-links','256','2','{43E915BD-D56F-4FFC-92E9-DCEE75F6A4EF}'],
  ['picture','pic','pic','06-embedded-pictures-and-links','256','5','{441E494A-67E7-4D6B-BBC8-FAAFC91131F7}'],
  ['group','grp','grpSp','02-shapes-groups-and-layering','258','8'],
  ['graphicFrame','graphicFrame','graphicFrame','07-tables-and-charts','256','5'],
  ['connector','cxn','cxnSp','85-nested-connected-drawing-groups','258','73'],
  ['ink','ink','ink','68-editable-ink-and-show-annotations','256','70'],
];
for (const [kind,outer,mark,stem,slideId,id,creationId] of sets) test('Drawing moniker '+kind,()=>{
  const file = 'pptx-'+stem+'.pptx';
  const slide = '<pc:sldMk sldId="'+slideId+'"/>';
  const pair = docMk+slide;
  const xml = '<pc:chgInfo xmlns:pc="'+pc+'" xmlns:ac="'+ac+'" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'+
    '<pc:docChgLst><pc:docChg chg="modSld"><pc:docMkLst>'+docMk+'</pc:docMkLst><pc:sldChg chg="modSp">'+
    '<pc:sldMkLst>'+pair+'</pc:sldMkLst><pc:'+outer+'Chg chg="mod"><ac:'+mark+'MkLst>'+pair+
    '<ac:'+mark+'Mk id="'+id+'"'+(creationId?' creationId="'+creationId+'"':'')+'/></ac:'+mark+'MkLst>'+
    '<ac:extLst><a:ext uri="urn:test1:future"><future xmlns="urn:test1:unknown">Tagged witness</future></a:ext></ac:extLst>'+
    '</pc:'+outer+'Chg></pc:sldChg></pc:docChg></pc:docChgLst></pc:chgInfo>';
  const bad = xml.replace('<ac:'+mark+'MkLst>'+pair, '<ac:'+mark+'MkLst>'+slide+docMk);
  assert.notEqual(bad,xml);
  assert.throws(()=>open(file,supplier(file,bad)),/moniker/);
  scenario('object-'+kind,file,supplier(file,xml),side,(doc,save,trace)=>{
    const owner = info(trace.initial,kind);
    assert.equal(owner.status,'matched');
    assert.ok(owner.hasExtensions);
    assert.equal(owner.objectPath,kind==='connector'?'79/78/73':id);
    const position = owner.page===1 ? 1:0;
    const next = edited(doc,{operation:'moveSlide',slideId,position});
    assert.deepEqual(info(next,kind),{...owner,page:position+1});
    save('move');
    if (kind==='shape'||kind==='picture') {
      const before = doc.ast();
      assert.throws(()=>doc.apply({kind:'presentation.groupShapes',slideId,shapeIds:['2','5']}),/noGrp/);
      assert.strictEqual(doc.ast(),before);
      edited(doc,{operation:'setShapeLocks',slideId,shapeId:'2',locks:{noGrp:false}});
      const grouped = edited(doc,{operation:'groupShapes',slideId,shapeIds:['2','5'],name:'Moniker test'});
      const reparented = info(grouped,kind);
      assert.equal(reparented.status,'matched');
      assert.ok(reparented.objectPath.endsWith('/'+id));
      save('group');
    }
  });
  const missing = xml.replace('Mk id="'+id+'"','Mk id="8188"');
  assert.notEqual(missing,xml);
  scenario('absent-'+kind,file,supplier(file,missing),side,(doc,save,trace)=>{
    assert.equal(info(trace.initial,kind).status,'missing');
    const next = edited(doc,{operation:'setSlideHidden',slideId,hidden:true});
    assert.equal(info(next,kind).status,'missing');
    save('hidden');
  });
  if (kind==='shape') for (const [status,wrong] of [
    ['stale',xml.replace('A4EF}','A4E0}')],['wrong-kind',xml.replace('Mk id="2"','Mk id="5"')],
  ]) {
    const doc = open(file,supplier(file,wrong));
    try { assert.equal(info(records(doc),kind).status,status) } finally { doc.close() }
  }
});

const legacy = doc=>inspect(doc,{section:'legacy-comment-targets'}).rows.map(row=>row.detail);
test('MX-042 MX-045 original sender, renamed sender, thread text and detached parent',()=>{
  const doc = open(original,originalBytes);
  const trace = {build,name:original,sha256:sha(originalBytes),writes:[],rejected:[]};
  const slideId = '256';
  function initial() {
    const report = legacy(doc);
    assert.equal(report.find(row=>row.authorId==='0').presence,true);
    assert.equal(report.find(row=>row.authorId==='1'&&row.kind==='author').presence,false);
    assert.deepEqual(info(report,'thread'),{kind:'thread',slideId,authorId:'1',index:'1',parentAuthorId:0,parentIndex:1,status:'matched',timeZoneBias:0});
    assert.ok(!JSON.stringify(report).includes('mira-quay'));
  }
  function save(label) {
    const model = doc.ast().presentation;
    for (const archiveMode of archiveModes) {
      const file = 'legacy-'+label+'-'+archiveMode+'.pptx';
      const path = join(out,file);
      const data = writeCopy(doc,path,archiveMode), cold = open(path,data);
      try {
        assert.deepEqual(legacy(cold),legacy(doc));
        const compare = deck=>deck.slides.flatMap(s=>s.comments.map(({id,authorId,text,authorName,authorUserId,authorProviderId,threading})=>
          ({id,authorId,text,authorName,authorUserId,authorProviderId,threading})));
        assert.deepEqual(compare(cold.ast().presentation),compare(model));
        const archive = readOoxmlArchive(data);
        const comment = readArchiveText(archive,'ppt/comments/legacy-checks.xml');
        assert.ok(comment.includes('timeZoneBias="0"'));
        assert.ok(comment.includes('<p15:parentCm authorId="0" idx="1"'));
        trace.writes.push({label,file,sha256:sha(data),items:legacy(cold)});
      } finally {cold.close()}
    }
  }
  try {
    initial();
    edited(doc,{operation:'updateCommentAuthor',authorId:'0',name:'Updated narrator',initials:'UN'});
    edited(doc,{operation:'updateComment',slideId,commentId:'1',authorId:'1',text:'Reply retained after editing.'});
    initial();
    save('preserved');
    edited(doc,{operation:'updateCommentAuthor',authorId:'0',name:'Updated narrator',initials:'UN',
      userId:'synthetic-local-id',providerId:'test-fixture'});
    assert.ok(!JSON.stringify(legacy(doc)).includes('synthetic-local-id'));
    save('presence');
    edited(doc,{operation:'deleteComment',slideId,commentId:'1',authorId:'0'});
    assert.equal(info(legacy(doc),'thread').status,'missing');
    save('orphan');
  } finally {doc.close()}
  for (const [label,part,from,to,kind,state] of [
    ['missing-author','ppt/comments/legacy-checks.xml','<p:cm authorId="0"','<p:cm authorId="70"','author','missing'],
    ['wrong-parent','ppt/comments/legacy-checks.xml','parentCm authorId="0"','parentCm authorId="70"','thread','missing'],
    ['self-parent','ppt/comments/legacy-checks.xml','parentCm authorId="0"','parentCm authorId="1"','thread','malformed'],
    ['bad-bias','ppt/comments/legacy-checks.xml','timeZoneBias="0"','timeZoneBias="2147483648"','thread','malformed'],
    ['missing-pair','ppt/comments/legacy-checks.xml','parentCm authorId="0"','parentCm','thread','malformed'],
  ]) {
    const current = readOoxmlArchive(originalBytes);
    const xml = readArchiveText(current,part);
    assert.ok(xml.includes(from));
    writeArchiveText(current,part,xml.replace(from,to));
    const bytes = writeOoxmlArchive(current);
    const damaged = open(original,bytes);
    try {
      const observed = legacy(damaged);
      assert.equal(info(observed,kind).status,state);
      trace.rejected.push({label,sha256:sha(bytes),items:observed});
    } finally { damaged.close() }
  }
  writeFileSync(join(out,'legacy.json'),JSON.stringify(trace)+'\n');
});

test('OX-080 OX-086 ordered drawing and text anchors move to the duplicate slide',()=>{
  const name = 'regressions/modern-comments/pptx-52-optional-body-multi-monikers.pptx';
  const bytes = sample(name);
  const part = 'ppt/comments/thread2.xml';
  const trace = {build,name,sha256:sha(bytes),rejected:[],writes:[]};
  const source = readOoxmlArchive(bytes);
  const xml = readArchiveText(source,part);
  for (const [tag,from,to] of [
    ['deMkLst','sldId="257"','sldId="256"'],['txMkLst','sldId="257"','sldId="256"'],
    ['deMkLst','<pc:docMk />',''],['txMkLst','<pc:docMk />',''],
    ['deMkLst','id="2"','id="700"'],['txMkLst','hash="838292189"','hash="1"'],
  ]) {
    const start = xml.indexOf('<ac:'+tag+'>');
    assert.ok(start>0);
    const next = xml.slice(0,start)+xml.slice(start).replace(from,to);
    assert.notEqual(next,xml);
    writeArchiveText(source,part,next);
    const damaged = writeOoxmlArchive(source);
    assert.throws(()=>open(name,damaged),error=>{
      trace.rejected.push({tag,from,message:error.message,sha256:sha(damaged)});
      return /anchor|moniker|slide/i.test(error.message);
    });
  }
  const doc = open(name,bytes);
  try {
    const slideId = '257', model = session=>session.ast().presentation.slides;
    function anchors(session,id) {
      const comments = model(session).find(page=>page.id===id).modernComments;
      const pairs = comments.filter(item=>item.anchor.kind==='multiple').map(item=>item.anchor.targets);
      assert.deepEqual(pairs.map(group=>group.map(item=>[item.kind,item.shapeId])),[
        [['drawing','2'],['drawing','5']],[['text','2'],['text','3'],['text',undefined]],
      ]);
      assert.ok(pairs.flat().every(item=>item.slideId===id));
      return pairs;
    }
    const original = anchors(doc,slideId);
    edited(doc,{operation:'duplicateSlide',slideId});
    const duplicate = model(doc).at(-1).id;
    edited(doc,{operation:'moveSlide',slideId:duplicate,position:0});
    const copy = anchors(doc,duplicate);
    assert.deepEqual(copy.flat(),original.flat().map(item=>({...item,slideId:duplicate})));
    for (const archiveMode of archiveModes) {
      const file = 'anchors-'+archiveMode+'.pptx', path=join(out,file);
      const data = writeCopy(doc,path,archiveMode),cold=open(path,data);
      try {
        assert.equal(model(cold)[0].id,duplicate);
        assert.deepEqual(anchors(cold,slideId),original);
        assert.deepEqual(anchors(cold,duplicate),copy);
        trace.writes.push({file,sha256:sha(data),slideId,duplicate,original,copy});
      } finally {cold.close()}
    }
  } finally {doc.close()}
  writeFileSync(join(out,'anchors.json'),JSON.stringify(trace)+'\n');
});

test('P194 slide-base lists keep their own branch, history and current document ownership', () => {
  const slide = '<pc:sldMk sldId="256" cId="2104248528"/>';
  const master = '<pc:sldMasterMk sldId="2147483648" cId="2104248529"/>';
  const layout = '<pc:sldLayoutMk sldId="2147483654" cId="2104248530"/>';
  const cases = [
    [docMk + slide, 'slide', 'matched'], [docMk + master, 'master', 'matched'],
    [docMk + master + layout, 'layout', 'matched'],
    [slide + docMk, 'invalid', 'invalid'], [docMk + layout, 'invalid', 'invalid'],
    [docMk + layout + master, 'invalid', 'invalid'],
    [docMk + slide.replace('256', '100'), 'invalid', 'invalid'],
    [docMk + slide.replace('256', '800'), 'slide', 'missing'],
    [docMk + slide.replace('2104248528', '2104248529'), 'slide', 'stale'],
    [docMk + master.replace('2104248529', '2104248528') + layout, 'layout', 'stale'],
    [docMk + master + layout.replace('2147483654', '2147483900'), 'layout', 'missing'],
    [docMk + master + layout.replace('2104248530', '2104248528'), 'layout', 'stale'],
    [docMk + slide.replace('pc:', 'p:'), 'invalid', 'invalid'],
    [docMk + slide.replace('cId=', 'cId="4294967296" orig='), 'invalid', 'invalid'],
    [docMk + slide.replace('/>', '><pc:docMk/></pc:sldMk>'), 'invalid', 'invalid'],
  ];
  const slots = cases.map(([children], i) => '<p:ext uri="urn:mokrew:slide-base:' + i + '">' +
    '<pc:sldBaseMkLst>' + children + '</pc:sldBaseMkLst></p:ext>').join('');
  const opaque = '<p:ext uri="urn:mokrew:vendor"><x:opaque xmlns:x="urn:foreign">' +
    '<pc:sldBaseMkLst>' + docMk + slide + '</pc:sldBaseMkLst></x:opaque></p:ext>';
  const xml = log.replace('</pc:docChg>', '<pc:extLst>' + slots + opaque + '</pc:extLst></pc:docChg>');
  scenario('slide-base', original, supplier(original, xml, sourcePart), sourcePart, (doc, save, trace) => {
    const refs = rows => rows.filter(item => item.kind === 'slideBase');
    const first = refs(trace.initial);
    assert.equal(new Set(first.map(item => item.host)).size, cases.length);
    assert.deepEqual(first.map(item => [item.ownerKind, item.status]), cases.map(([, kind, status]) => [kind, status]));
    assert.equal(first[0].page, 1);
    for (const item of first.slice(3)) assert.equal(item.part, undefined);
    for (const [i, kind] of ['slide', 'master', 'layout'].entries()) assert.equal(first[i].part, info(trace.initial, kind).part);
    const slideId = '256';
    edited(doc, { operation: 'duplicateSlide', slideId });
    const copyId = doc.ast().presentation.slides.at(-1).id;
    const different = refs(edited(doc, { operation: 'moveSlide', slideId: copyId, position: 0 }));
    assert.deepEqual(different, first.map((item, i) => i ? item : { ...item, page: 2 }));
    save('moved');
    const removed = refs(edited(doc, { operation: 'deleteSlide', slideId }));
    assert.equal(removed[0].status, 'missing');
    assert.equal(removed[0].page, undefined);
    assert.equal(removed[0].part, undefined);
    assert.deepEqual(removed.slice(1, 3), first.slice(1, 3));
    save('removed');
  });
});
