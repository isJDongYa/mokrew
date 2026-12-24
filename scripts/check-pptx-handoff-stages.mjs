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
// Mokrew-only A, B and C controls for checklist 04. These files never substitute
// for an external editor's output. Every stage starts from a closed disk copy.
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync, copyFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { installed, buildId, tree as build } from './document-check.mjs';
import { nativeHandoffFixtures as samples } from './pptx-handoff-fixtures.mjs';
import { test } from 'node:test';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import {registerShapeControls} from './pptx-handoff-shapes.mjs';
import {registerBasicControls} from './pptx-handoff-basic.mjs';
import {registerReferenceControls} from './pptx-handoff-references.mjs';
import {registerGridControls} from './pptx-handoff-grid.mjs';
import {registerTextControls} from './pptx-handoff-text.mjs';
import {registerPageControls} from './pptx-handoff-pages.mjs';
import {registerMediaControls,mediaReceiptParts,linkedPictureFixture} from './pptx-handoff-media.mjs';
import {registerSmartControls} from './pptx-handoff-smart.mjs';

const base = resolve(process.argv[2]), output = resolve(process.argv[3]);
const { createPptxDocumentSession:open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readPptxAgentView:project } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const tree = buildId();
const clean = x => JSON.parse(JSON.stringify(x));
const command = (kind,fields) => ({ kind:'presentation.'+kind, ...fields });
const findPage = (deck,n) => deck.slides.find(s => s.id === String(n));
const find = (deck,page,id) => findPage(deck,page).elements.find(e => e.id === String(id));
const address = (page,id) => ({slideId:String(page),shapeId:String(id)});
const at = (target,kind,fields) => command(kind,{ ...target, ...fields });
const ids = slides => slides.map(s => s.id);
const related = (deck,page,id) => find(deck,page,id).bounds;
const text = (deck,page,id,value) => at(address(page,id),'setShapeTextCharacters',{ replacements:[{
  paragraphIndex:0, runIndex:0, expected:find(deck,page,id).textBody.paragraphs[0].runs[0].text, text:value,
}] });
const move = (deck,page,id,dx) => {
  const {bounds} = find(deck,page,id);
  return at(address(page,id),'setShapeTransform',{bounds:{...bounds,x:bounds.x+dx}});
};
function scenario(code,fixture,define,setup) {
  test(code+' independent AST edits, history and cold saves',async t=>{
    const dir = join(output,code);
    mkdirSync(dir,{recursive:true});
    const source = join(base,fixture);
    const start = join(dir,'input.pptx');
    const derived=code==='P083Link'||Boolean(setup);
    const owner=readFileSync(source);
    let preparation;
    if(setup){
      const seed=open(source,owner);
      try{
        const operation=setup(seed.ast().presentation);
        seed.preflight(operation);
        assert.equal(seed.apply(operation).changed,true);
        const bytes=seed.serialize({archiveMode:'incremental'});
        writeFileSync(start,bytes);
        preparation={operation,changed:changedParts(owner,bytes)};
      }finally{seed.close()}
    }else if(derived)writeFileSync(start,linkedPictureFixture(owner));
    else copyFileSync(source,start);
    const initial = readFileSync(start);
    const running = new Set();
    t.after(() => { for (const doc of running) doc.close() });
    const session = (path, bytes) => {
      const doc = open(path, bytes);
      running.add(doc);
      return doc;
    };
    const close = doc => { running.delete(doc); doc.close() };
    const original = session(start,initial);
    const first = original.ast().presentation;
    const { actions,observe,extra } = define(first,original);
    const stages = [];
    function check(doc,n) {
      const ast = doc.ast();
      const read = selector => selector.scope==='layout'
        ? doc.preview({view:'pptx-agent-ast',selector}).pptx : project(ast,selector).pptx;
      const list = read({scope:'slides',limit:20});
      const added=code.startsWith('P062')&&n?3:Number(code==='P107'&&n>=2);
      assert.equal(list.slides.total,first.slides.length+added);
      const state = observe(ast.presentation,n,read);
      assert.strictEqual(doc.ast(), ast, 'observing a stage must retain the source AST');
      assert.equal(doc.state().format, 'pptx');
      return clean(state);
    }
    const baseline = check(original,0);
    let prior = baseline;
    let file = start;
    for (const [i,create] of actions.entries()) {
      const input = readFileSync(file);
      const doc = session(file,input);
      assert.deepEqual(check(doc,i),prior);
      const ast = doc.ast();
      const op = await create(ast.presentation,doc);
      const before = doc.state();
      doc.preflight(op);
      assert.deepEqual(doc.state(), before);
      assert.strictEqual(doc.ast(),ast);
      const edit = doc.apply(op);
      assert.equal(edit.changed,true);
      const edited = doc.ast();
      assert.notStrictEqual(edited, ast);
      assert.equal(doc.state().revision,before.revision + 1);
      const live = check(doc,i+1);
      assert.notDeepEqual(live,prior);
      assert.equal(doc.undo(),true);
      assert.strictEqual(doc.ast(),ast);
      assert.deepEqual(check(doc,i),prior);
      assert.equal(doc.redo(),true);
      assert.strictEqual(doc.ast(),edited);
      assert.deepEqual(check(doc,i+1),live);
      const next = join(dir,'ABC'[i]+'.pptx');
      writeFileSync(next,doc.serialize({archiveMode:'incremental'}));
      assert.deepEqual(readFileSync(file),input);
      assert.deepEqual(readFileSync(source),owner);
      const saved = readFileSync(next);
      const parts = changedParts(input,saved).sort();
      assert.ok(parts.length);
      assert.deepEqual(mediaReceiptParts(code,i,input,saved,parts),[...edit.changedParts].sort());
      const full = join(dir,'ABC'[i]+'-full.pptx');
      writeFileSync(full,doc.serialize({archiveMode:'full'}));
      const rebuilt = readFileSync(full);
      assert.deepEqual(changedParts(saved,rebuilt),[]);
      close(doc);
      const rebuiltDoc = session(full,rebuilt);
      assert.deepEqual(check(rebuiltDoc,i+1),live);
      close(rebuiltDoc);
      const reopened = session(next,saved);
      assert.equal(reopened.state().dirty,false);
      assert.deepEqual(check(reopened,i+1),live);
      assert.equal(reopened.undo(),false);
      close(reopened);
      extra?.({input,saved,parts,i,op,live});
      stages.push({step:'ABC'[i],kind:op.kind,from:sha256(input),to:sha256(saved),full:sha256(rebuilt),parts,observed:live});
      prior = live;
      file = next;
    }
    const record = {code,fixture,tree,source:sha256(initial),baseline,stages,...(derived?{original:sha256(owner),preparation}:{})};
    writeFileSync(join(dir,'report.json'),JSON.stringify(record,null,2)+'\n');
  });
}

if(['pages','design','import','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerPageControls({scenario,command,at,address,text,base,open,output});
if(['media','linked','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerMediaControls({scenario,command,at,address,text});
if(['smart','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerSmartControls({scenario,at,address});

scenario('P054',samples.P054,deck=>{
  const title = find(deck,257,2).text;
  const show = deck.customShows[0];
  const steps = [['256','259','260'],['259','256','260'],['259','256','260'],['259','260','256']];
  const update = slideIds => command('updateCustomShow',{customShowId:show.id,slideIds});
  return {
    actions:[()=>update(steps[1]),d=>text(d,257,2,'Separate section review'),()=>update(steps[3])],
    observe(d,n,read) {
      const s = d.customShows[0];
      assert.equal(s.id,show.id);
      assert.equal(s.name,show.name);
      assert.deepEqual(s.slideIds,steps[n]);
      assert.deepEqual(ids(d.slides),ids(deck.slides));
      assert.ok(!s.slideIds.includes('257'));
      const heading = read({scope:'text',...address(257,2)}).paragraphs.items[0].text;
      assert.equal(heading,n>=2?'Separate section review':title);
      return {order:ids(d.slides),show:s.name,route:s.slideIds,heading};
    },
  };
});

scenario('P061',samples.P061,deck=>{
  const section = deck.sections[1];
  const name = ['Calibration','Gauge review','Gauge review','Gauge handover'];
  const rename = name => command('updateSection',{sectionId:section.id,name});
  return {
    actions:[()=>rename(name[1]),()=>command('moveSlide',{slideId:'259',position:2}),()=>rename(name[3])],
    observe(d,n) {
      assert.deepEqual(ids(d.sections),ids(deck.sections));
      assert.equal(d.sections[1].name,name[n]);
      assert.deepEqual(d.sections[1].slideIds,n>=2?['259','258']:['258','259']);
      for (const i of [0,2]) assert.deepEqual(d.sections[i],deck.sections[i]);
      assert.deepEqual(d.customShows,deck.customShows);
      assert.deepEqual(d.sections.flatMap(s=>s.slideIds),ids(d.slides));
      return {sections:d.sections,shows:d.customShows};
    },
  };
});

scenario('P063',samples.P063,deck=>{
  const masterPartPath = deck.masters[1].partPath;
  const layout = index => 'ppt/slideLayouts/slideLayout'+index+'.xml';
  const use = n => command('setSlideLayout',{slideId:'256',layoutPartPath:layout(n)});
  return {
    actions:[()=>use(1),()=>command('setSlideMasterFonts',{masterPartPath,fonts:{majorLatin:'Georgia'}}),()=>use(2)],
    observe(d,n,read) {
      const slide = read({scope:'template',page:1});
      assert.equal(slide.layoutPartPath,layout([6,1,1,2][n]));
      assert.equal(d.masters[1].partPath,masterPartPath);
      assert.equal(d.masters[1].theme.fonts.majorLatin,n>=2?'Georgia':'Calibri');
      assert.deepEqual(d.masters[0].theme.fonts,deck.masters[0].theme.fonts);
      assert.deepEqual(d.slides.slice(1).map(s=>s.layout.partPath),deck.slides.slice(1).map(s=>s.layout.partPath));
      return {layout:slide.layoutPartPath,masterFonts:d.masters.map(m=>m.theme.fonts)};
    },
  };
});

scenario('P047',samples.P047,deck=>{
  const rotate = value => at(address(258,8),'setShapeTransform',{transformProperty:'rotation',value});
  const group = d => find(d,258,8);
  return {
    actions:[()=>rotate(27),()=>at(address(258,5),'reorderShape',{position:1}),()=>rotate(43)],
    observe(d,n) {
      const node = group(d);
      assert.equal(node.rotation,[0,27,27,43][n]);
      assert.deepEqual(ids(node.children),n>=2?['6','5']:['5','6']);
      assert.deepEqual(node.bounds,group(deck).bounds);
      assert.deepEqual(node.childBounds,group(deck).childBounds);
      for (const old of group(deck).children) {
        const child = node.children.find(o => o.id===old.id);
        assert.equal(child.text,old.text);
        assert.deepEqual(child.bounds,old.bounds);
      }
      return {rotation:node.rotation,bounds:node.bounds,children:node.children.map(o=>[o.id,o.text,o.bounds])};
    },
  };
});

scenario('P094',samples.P094,deck=>{
  const origin = related(deck,258,6);
  const adjust = () => command('setSlideTransition',{slideId:'258',transition:{...findPage(deck,258).transition,durationMs:1800}});
  return {
    actions:[d=>move(d,258,6,127000),adjust,d=>move(d,258,6,63500)],
    observe(d,n,read) {
      const current = read({scope:'shape',...address(258,6)}).shape;
      assert.equal(current.bounds.x,origin.x+[0,127000,127000,190500][n]);
      const tr = findPage(d,258).transition;
      assert.equal(tr.type,'morph');
      assert.equal(tr.morphOption,'byWord');
      assert.equal(tr.durationMs,n>=2?1800:1250);
      assert.deepEqual(findPage(d,256).transition,findPage(deck,256).transition);
      assert.deepEqual(findPage(d,257).transition,findPage(deck,257).transition);
      assert.equal(find(d,258,6).name,find(d,257,6).name);
      return {bounds:current.bounds,peer:related(d,257,6),pair:find(d,258,6).name,transition:tr,sound:findPage(d,256).transition.sound};
    },
  };
});

scenario('P084',samples.P084,deck=>{
  const edge = width => at(address(256,5),'setShapeStyle',{line:{color:'#954621',width}});
  return {
    actions:[()=>edge(3),d=>move(d,256,6,127000),()=>edge(4)],
    observe(d,n) {
      const object = find(d,256,6), pic = find(d,256,5);
      assert.equal(d.conformance,deck.conformance);
      assert.equal(object.clickAction.target,'https://example.com/');
      assert.equal(object.clickAction.relationshipType,'http://purl.oclc.org/ooxml/officeDocument/relationships/hyperlink');
      assert.equal(object.bounds.x,related(deck,256,6).x+(n>=2?127000:0));
      assert.equal(pic.resourceId,find(deck,256,5).resourceId);
      if (n) {
        assert.equal(pic.line.color,'#954621');
        assert.equal(pic.line.width,n===3?4:3);
      }
      return {border:pic.line,link:object.clickAction,bounds:object.bounds,conformance:d.conformance};
    },
  };
});

for (const code of ['P099','P144']) {
  scenario(code,samples[code],deck=>{
    const thread = d => findPage(d,257).modernComments[0];
    const origin = thread(deck);
    const reply = index => command('replyModernComment',{slideId:'257',commentId:origin.id,
      authorName:'Erin Lock',authorInitials:'EL',authorProviderId:'fictional-local',authorUserId:'erin-lock',
      createdAt:'2026-03-18T10:3'+index+':00.000Z',text:'Follow up '+index});
    return {
      actions:[()=>reply(1),d=>move(d,257,2,127000),()=>reply(2)],
      observe(d,n,read) {
        const current = thread(d);
        const added = n===0?0:n===3?2:1;
        assert.equal(current.id,origin.id);
        assert.equal(current.text,origin.text);
        assert.deepEqual(current.anchor,origin.anchor);
        assert.equal(current.replies.length,origin.replies.length+added);
        assert.equal(related(d,257,2).x,related(deck,257,2).x+(n>=2?127000:0));
        const viewed = read({scope:'comments',slideId:'257',detail:true}).comments.items.find(c=>c.commentId===origin.id);
        assert.equal(viewed.replies.total,current.replies.length);
        assert.deepEqual(findPage(d,257).notes,findPage(deck,257).notes);
        if (added) {
          assert.equal(current.replies.at(-1).text,'Follow up '+added);
          assert.equal(current.replies.at(-1).authorName,'Erin Lock');
        }
        return {id:current.id,anchor:current.anchor,position:current.position,bounds:related(d,257,2),
          replies:current.replies.map(r=>[r.authorName,r.createdAt,r.text])};
      },
    };
  });
}

test('Two staged modern comment parts share an author and release paths independently',()=>{
  const fixture = 'pptx-09-native-show-settings.pptx';
  const dir = join(output,'modern-bindings');
  mkdirSync(dir,{recursive:true});
  const file = join(dir,'input.pptx');
  copyFileSync(join(base,fixture),file);
  const doc = open(file,readFileSync(file));
  let bytes = readFileSync(file);
  const records = [];
  function step(operation,expected) {
    const initial = doc.ast();
    doc.preflight(operation);
    assert.strictEqual(doc.ast(),initial);
    const edit = doc.apply(operation);
    assert.deepEqual([...edit.changedParts].sort(),[...expected].sort());
    const current = doc.ast();
    assert.ok(doc.undo());
    assert.strictEqual(doc.ast(),initial);
    assert.ok(doc.redo());
    assert.strictEqual(doc.ast(),current);
    const next = join(dir,'modern-'+records.length+'.pptx');
    writeFileSync(next,doc.serialize({archiveMode:'incremental'}));
    const after = readFileSync(next);
    assert.deepEqual(changedParts(bytes,after),[...expected].sort());
    assert.deepEqual(changedParts(after,doc.serialize({archiveMode:'full'})),[]);
    const reloaded = open(next,after);
    const reopened = reloaded.ast().presentation;
    const pairs = d => d.slides.flatMap(s=>s.modernComments.map(c=>[s.id,c.id,c.authorId,c.text]));
    assert.deepEqual(pairs(reopened),pairs(current.presentation));
    assert.deepEqual(ids(reopened.modernCommentAuthors),ids(current.presentation.modernCommentAuthors));
    assert.strictEqual(doc.ast(),current);
    assert.equal(doc.state().dirty,true);
    records.push({kind:operation.kind,slide:operation.slideId,paths:expected,sha:sha256(after),
      authors:ids(reopened.modernCommentAuthors),comments:pairs(reopened)});
    reloaded.close();
    bytes = after;
  }
  const add = slideId => command('addModernComment',{slideId,text:'Selected title '+slideId,
    anchor:{kind:'text',shapeId:'2',start:0,length:3},createdAt:'2026-03-18T11:00:00.000Z',
    authorName:'Erin Lock',authorInitials:'EL',authorProviderId:'fictional-local',authorUserId:'erin-lock'});
  const remove = slideId => command('deleteModernComment',{slideId,
    commentId:findPage(doc.ast().presentation,slideId).modernComments[0].id});
  const bindings = (page,slot) => ['[Content_Types].xml','ppt/comments/modernComments'+slot+'.xml',
    'ppt/slides/slide'+page+'.xml','ppt/slides/_rels/slide'+page+'.xml.rels'];
  const author = ['ppt/authors/authors.xml','ppt/_rels/presentation.xml.rels'];
  step(add('256'),[...bindings(1,1),...author]);
  step(add('257'),bindings(2,2));
  step(remove('256'),bindings(1,1));
  step(add('258'),bindings(3,1));
  step(remove('257'),bindings(2,2));
  step(remove('258'),[...bindings(3,1),...author]);
  assert.equal(doc.ast().presentation.modernCommentAuthors.length,0);
  assert.equal(doc.ast().presentation.slides.flatMap(s=>s.modernComments).length,0);
  doc.close();
  writeFileSync(join(dir,'report.json'),JSON.stringify({tree,fixture,records},null,2)+'\n');
});

function media(deck) {
  const {posterResourceId,mediaCaptions,mediaBookmarks,resourceId,playback} = find(deck,256,90);
  const audio = find(deck,256,91);
  return {picture:posterResourceId,video:resourceId,captions:mediaCaptions,bookmarks:mediaBookmarks,
    playback,audio:audio.resourceId,audioBookmarks:audio.mediaBookmarks};
}

scenario('P101',samples.P101,deck=>{
  const original = related(deck,256,90);
  const resize = i => ({...original,width:original.width+160000*i,height:original.height+90000*i});
  const frame = i => at(address(256,90),'setShapeTransform',{bounds:resize(i)});
  return {
    actions:[()=>frame(1),()=>at(address(256,91),'setMediaPlayback',{playback:{autoplay:true}}),()=>frame(2)],
    observe(d,n,read) {
      const video = read({scope:'shape',...address(256,90)}).shape;
      assert.deepEqual(video.bounds,resize([0,1,1,2][n]));
      assert.deepEqual(media(d),media(deck));
      assert.equal(media(d).captions[0].language,'zh-CN');
      assert.ok(media(d).picture && media(d).audio && media(d).video);
      const playback = find(d,256,91).playback;
      assert.equal(Boolean(playback.autoplay),n>=2);
      assert.equal(playback.volume,35);
      assert.deepEqual(related(d,256,91),related(deck,256,91));
      assert.deepEqual(d.slides.map(s=>s.transition),deck.slides.map(s=>s.transition));
      return {bounds:video.bounds,audioPlayback:playback,...media(d)};
    },
  };
});

scenario('P123',samples.P123,deck=>{
  const duration = [3500,5100,5100,6400];
  const base = findPage(deck,256).transition;
  const advance = index => command('setSlideTransition',{slideId:'256',transition:{...base,advanceAfterMs:duration[index]}});
  const title = 'Harbor source and recorded caption timing';
  return {
    actions:[()=>advance(1),d=>text(d,256,2,title),()=>advance(3)],
    observe(d,n,read) {
      const heading = read({scope:'text',...address(256,2)}).paragraphs.items[0].text;
      assert.equal(heading,n>=2?title:find(deck,256,2).text);
      const transition = findPage(d,256).transition;
      assert.deepEqual(transition,{...base,advanceAfterMs:duration[n]});
      const voice = find(d,256,91).playback;
      assert.deepEqual(voice,find(deck,256,91).playback);
      assert.equal(voice.narration,true);
      assert.equal(voice.startDelayMs,330);
      assert.equal(voice.autoplay,true);
      assert.deepEqual(media(d),media(deck));
      assert.deepEqual(d.slides.slice(1).map(s=>s.transition),deck.slides.slice(1).map(s=>s.transition));
      return {heading,transition,voice,...media(d)};
    },
  };
});

const diagram = (d,page) => find(d,page,31).diagram;
const diagramText = (d,page,old,value) => at(address(page,31),'setDiagramNodeText',{
  nodeId:diagram(d,page).nodes.find(v=>v.text===old).id,text:value,
});
function inspectDiagram(data) {
  const keys = new Set(ids(data.nodes));
  assert.equal(keys.size,data.nodes.length);
  for (const edge of data.connections) {
    assert.ok(keys.has(edge.sourceId));
    assert.ok(keys.has(edge.destinationId));
  }
  for (const shape of data.drawing) assert.ok(keys.has(shape.diagramModelId));
  for (const label of data.labels) {
    assert.ok(data.nodes.some(node=>node.text===label));
    assert.ok(data.drawing.some(node=>node.text===label));
  }
  return {labels:data.labels,parts:data.parts,layout:data.layout,styleName:data.styleName,
    colorName:data.colorName,nodes:keys.size,edges:data.connections.length};
}
scenario('P106',samples.P106,deck=>{
  const rename = value => diagramText(deck,256,'Gate review',value);
  const id = diagram(deck,257).nodes.find(node=>node.text==='Intake').id;
  return {
    actions:[()=>rename('Gate recheck'),()=>at(address(257,31),'insertDiagramNode',{
      nodeId:id,position:'after',text:'Backup intake'}),()=>rename('Gate signed off')],
    observe(d,n) {
      const flow = diagram(d,256), branch = diagram(d,257);
      assert.equal(flow.labels[1],['Gate review','Gate recheck','Gate recheck','Gate signed off'][n]);
      assert.deepEqual(branch.labels.filter(v=>v!=='Backup intake'),diagram(deck,257).labels);
      assert.equal(branch.labels.length,diagram(deck,257).labels.length+(n>=2?1:0));
      if(n>=2) {
        const parent = id => branch.connections.find(e=>e.type==='parOf' && e.destinationId===id)?.sourceId;
        assert.ok(parent(id));
        assert.equal(parent(branch.nodes.find(node=>node.text==='Backup intake').id),parent(id));
      }
      for (const page of [256,257]) assert.deepEqual(diagram(d,page).parts,diagram(deck,page).parts);
      return {flow:inspectDiagram(flow),hierarchy:inspectDiagram(branch)};
    },
  };
});

scenario('P115',samples.P115,deck=>{
  const initial = ids(deck.slides);
  const last = initial.at(-1);
  const shift = position => command('moveSlide',{slideId:last,position});
  const original = findPage(deck,256);
  return {
    actions:[()=>shift(1),d=>diagramText(d,256,'Gate review','Gate recheck'),()=>shift(2)],
    observe(d,n) {
      const expected = [...initial];
      if (n) expected.splice(n===3?2:1,0,expected.pop());
      assert.equal(expected.length,160);
      assert.deepEqual(ids(d.slides),expected);
      assert.equal(new Set(d.slides.map(s=>s.partPath)).size,160);
      assert.equal(findPage(d,256).partPath,'ppt/slides/slide1.xml');
      assert.equal(findPage(d,last).partPath,findPage(deck,last).partPath);
      for (const [i,id] of expected.entries()) assert.equal(d.slides[i].layout.partPath,findPage(deck,id).layout.partPath);
      const target = diagram(deck,256).parts;
      assert.deepEqual(diagram(d,256).parts,n<2?target:{
        ...target,data:'ppt/diagrams/data3.xml',drawing:'ppt/diagrams/drawing3.xml',
      });
      const copies = deck.slides.filter(s=>s.id!=='256' && s.elements.some(e=>e.diagram?.parts.data===target.data));
      assert.ok(copies.length>1);
      for(const page of copies) {
        const frame = page.elements.find(e=>e.diagram?.parts.data===target.data);
        const peer = find(d,page.id,frame.id).diagram;
        assert.deepEqual(peer.parts,frame.diagram.parts);
        assert.deepEqual(peer.labels,frame.diagram.labels);
      }
      assert.deepEqual(diagram(d,256).labels,['Intake check',n>=2?'Gate recheck':'Gate review','Dispatch']);
      assert.deepEqual(d.masters.map(m=>m.partPath),deck.masters.map(m=>m.partPath));
      // Only the first six pages belong to a section in the source document.
      const roster = deck.sections.map(s=>s.slideIds);
      assert.deepEqual(roster,[['256','257'],['258','259'],['260','261']]);
      assert.deepEqual(d.sections.map(s=>s.slideIds),[expected.slice(0,n?3:2),roster[1],roster[2]]);
      assert.deepEqual(expected.slice(n?7:6),initial.slice(6,n?-1:undefined));
      return {slideCount:expected.length,first:expected.slice(0,4),last:expected.at(-1),
        order:sha256(Buffer.from(JSON.stringify(expected))),source:original.partPath,
        sections:d.sections.map(s=>[s.name,s.slideIds.length]),flow:inspectDiagram(diagram(d,256))};
    },
  };
});

scenario('P070',samples.P070,(deck,original)=>{
  const input = find(deck,256,5).resourceId;
  const source = find(deck,257,6).resourceId;
  assert.notEqual(input,source);
  const bytes = path => Buffer.from(original.readPreviewResource(path).bytes);
  const replacement = bytes(source);
  const inputDigest = sha256(bytes(input));
  assert.notEqual(sha256(bytes(input)),sha256(replacement));
  const values = {left:7,right:4,top:0,bottom:2};
  const all = {left:0,right:0,top:0,bottom:0};
  const crop = crop => at(address(256,5),'setImageCrop',{crop});
  return {
    actions:[()=>crop(values),()=>at(address(256,6),'replaceImage',{
      mimeType:'image/png',dataBase64:replacement.toString('base64')}),()=>crop(all)],
    observe(d,n,read) {
      const images = [5,6,8].map(id=>read({scope:'shape',...address(256,id)}).shape);
      assert.equal(images[0].resourceId,input);
      assert.deepEqual(find(d,256,5).crop,n===0?find(deck,256,5).crop:n===3?all:values);
      assert.equal(images[2].resourceId,input);
      assert.equal(find(d,257,5).resourceId,input);
      assert.equal(find(d,257,6).resourceId,source);
      assert.equal(images[1].resourceId!==input,n>=2);
      for(const id of [5,6,8]) assert.deepEqual(related(d,256,id),related(deck,256,id));
      return {references:images.map(v=>v.resourceId),crop:find(d,256,5).crop,
        original:inputDigest,replacement:sha256(replacement)};
    },
    extra({saved,live,i}) {
      const d = open('pictures.pptx',saved);
      for (const [index,id] of live.references.entries()) {
        const actual = sha256(d.readPreviewResource(id).bytes);
        assert.equal(actual,index===1 && i>=1?live.replacement:live.original);
      }
      d.close();
    },
  };
});

test('P115 three shared copies retain ownership after reordering and deleting the first one',()=>{
  const fixture = samples.P115;
  const dir = join(output,'shared-diagrams');
  mkdirSync(dir,{recursive:true});
  const source = readFileSync(join(base,fixture));
  const file = join(dir,'input.pptx');
  writeFileSync(file,source);
  const doc = open(file,source);
  const deck = doc.ast().presentation;
  const records = [];
  const steps = [
    diagramText(deck,268,'Gate review','First copy'),
    diagramText(deck,256,'Gate review','Second copy'),
    diagramText(deck,262,'Gate review','Third copy'),
    command('moveSlide',{slideId:'262',position:0}),
    at(address(268,31),'deleteShape',{}),
    diagramText(deck,274,'Gate review','Replacement copy'),
    diagramText(deck,256,'Gate review','Second copy updated'),
  ];
  const targets = [268,256,262,274];
  const inspect = (ast,i) => {
    const d = ast.presentation;
    const names = [i>=4?null:'First copy',i===6?'Second copy updated':'Second copy','Third copy','Replacement copy'];
    const revisions = [0,1,2,5];
    const current = targets.map((id,index)=>{
      const expected = i<revisions[index]?'Gate review':names[index];
      if(!expected) {
        assert.equal(find(d,id,31),undefined);
        return null;
      }
      const value = diagram(d,id);
      const slot = i<revisions[index]?1:[3,4,5,3][index];
      assert.equal(value.labels[1],expected);
      for(const name of ['drawing','data'])assert.equal(value.parts[name],'ppt/diagrams/'+name+slot+'.xml');
      const view = project(ast,{scope:'diagram',...address(id,31)}).pptx;
      assert.deepEqual(view.sourceParts,value.parts);
      return {id,expected,parts:value.parts};
    });
    assert.deepEqual(diagram(d,280).parts,diagram(deck,280).parts);
    assert.equal(diagram(d,280).labels[1],'Gate review');
    return current;
  };
  for (const [i,operation] of steps.entries()) {
    const before = doc.ast();
    const receipt = doc.apply(operation);
    assert.ok(receipt.changed);
    const state = inspect(doc.ast(),i);
    assert.ok(doc.undo());
    assert.strictEqual(doc.ast(),before);
    assert.ok(doc.redo());
    assert.deepEqual(inspect(doc.ast(),i),state);
    const next = join(dir,'step'+(i+1)+'.pptx');
    writeFileSync(next,doc.serialize({archiveMode:'incremental'}));
    const bytes = readFileSync(next);
    const fresh = open(next,bytes);
    assert.deepEqual(inspect(fresh.ast(),i),state);
    assert.deepEqual(changedParts(bytes,doc.serialize({archiveMode:'full'})),[]);
    assert.deepEqual(ids(doc.ast().presentation.slides),ids(fresh.ast().presentation.slides));
    assert.equal(fresh.state().dirty,false);
    assert.equal(fresh.state().canUndo,false);
    fresh.close();
    records.push({kind:operation.kind,current:state,sha:sha256(bytes),parts:receipt.changedParts});
  }
  assert.deepEqual(readFileSync(file),source);
  doc.close();
  writeFileSync(join(dir,'report.json'),JSON.stringify({tree,fixture,records},null,2)+'\n');
});

scenario('P096',samples.P096,deck=>{
  const set = (page,addressInMath,expected,value) => at(address(page,4),'setMathSlot',{
    paragraph:0,equation:0,address:addressInMath,expected,text:value});
  return {
    actions:[()=>set(256,'0.0.1','4','19'),()=>set(257,'0.0.2','t','t^3'),()=>set(256,'0.0.1','19','21')],
    observe(d,n,read) {
      const slot = (page,path) => read({scope:'math',...address(page,4),paragraph:0,equation:0,address:path}).node;
      const den = slot(256,'0.0.1').expected;
      assert.equal(den,['4','19','19','21'][n]);
      assert.equal(slot(256,'0.0.0.0.1').expected,'2');
      assert.equal(slot(257,'0.0.2').expected,n>=2?'t^3':'t');
      if(n>=2)assert.equal(slot(257,'0.0.2.0.1').expected,'3');
      for(const [page,id] of [[256,4],[257,4],[257,5]]) {
        const target = find(d,page,id), prior = find(deck,page,id);
        assert.deepEqual(target.bounds,prior.bounds);
        assert.deepEqual(target.textBody.paragraphs[0].defaultRunProperties,prior.textBody.paragraphs[0].defaultRunProperties);
        assert.equal(target.textBody.paragraphs[0].runs[0].math.display,'block');
        for(const title of [2,3])assert.equal(find(d,page,title).text,find(deck,page,title).text);
      }
      const formulas = [[256,4],[257,4],[257,5]].map(([p,id])=>find(d,p,id).text);
      assert.equal(formulas[2],find(deck,257,5).text);
      return {den,formulas};
    },
  };
});

scenario('P065',samples.P065,deck=>{
  const initial = ids(findPage(deck,256).elements);
  const extra = d=>ids(findPage(d,256).elements).filter(id=>!initial.includes(id));
  const duplicate = ids => command('duplicateShapes',{slideId:'256',shapeIds:ids,dx:150000,dy:210000});
  return {
    actions:[()=>duplicate(['8','4','5']),d=>at(address(256,extra(d)[1]),'setShapeAction',
      {action:{kind:'slide',targetSlideId:'257'}}),d=>duplicate(extra(d))],
    observe(d,n,read) {
      const all = ids(findPage(d,256).elements);
      assert.equal(new Set(all).size,all.length);
      const copies = extra(d);
      assert.equal(copies.length,[0,3,3,6][n]);
      const animations = read({scope:'timing',slideId:'256'}).animations.items;
      const links = [];
      for (const [i,group] of [['4','5','8'],copies.slice(0,3),copies.slice(3)].entries()) {
        if(!group.length)continue;
        const [start,end,path] = group;
        const line = find(d,256,path);
        assert.equal(line.startConnection.shapeId,start);
        assert.equal(line.endConnection.shapeId,end);
        const effects = animations.filter(a=>a.triggerShapeId===start && a.targetShapeId===end);
        assert.equal(effects.length,1);
        assert.equal(effects[0].delayMs,150);
        assert.equal(effects[0].durationMs,725);
        const action = find(d,256,end).clickAction;
        const link = action?.targetSlideId ?? d.slides.find(s=>s.partPath===action?.target)?.id;
        assert.equal(link,n>=2 && i>0?'257':undefined);
        links.push([start,path,end,link]);
      }
      return {ids:all,links,effects:animations.map(a=>[a.triggerShapeId,a.targetShapeId,a.preset])};
    },
  };
});

scenario('P124',samples.P124,deck=>{
  const select = d => find(d,257,5);
  const owner = address(257,5);
  const adjust = value => at(owner,'setChartData',{plotIndex:1,series:[{index:9,values:[20,value,62,85]}]});
  const axis = at(owner,'setChartLogScale',{axisId:'48672768',base:null,bounds:{maximum:90,majorUnit:15}});
  return {
    actions:[()=>adjust(44),()=>axis,()=>adjust(46)],
    observe(d,n,read) {
      const value = [42,44,44,46][n];
      const current = select(d);
      const chart = read({scope:'chart',...owner,plotIndex:1,pointIndex:1}).chart;
      assert.deepEqual(chart.plots.map(p=>p.type),['bar','line']);
      assert.equal(chart.plots[1].editableValues,true);
      assert.equal(chart.series.selectedPoint.value,value);
      assert.deepEqual(current.plots[0],select(deck).plots[0]);
      assert.deepEqual(current.series,select(deck).series);
      assert.deepEqual(current.plots[1].series[0].values,[20,value,62,85]);
      const cache = current.plots[1].series[0].sources.values.cache.levels[0];
      assert.equal(cache.find(pt=>pt.index===1).value,String(value));
      assert.deepEqual(current.axes.slice(2),select(deck).axes.slice(2));
      const primary = current.axes.find(a=>a.id==='48672768');
      assert.equal(primary.maximum,n>=2?90:75);
      assert.equal(primary.majorUnit,n>=2?15:undefined);
      assert.equal(primary.minimum,0);
      assert.deepEqual(current.compatibility,select(deck).compatibility);
      assert.equal(current.sourceWorkbook.partPath,select(deck).sourceWorkbook.partPath);
      return {source:current.sourceWorkbook.partPath,plots:chart.plots,values:current.plots[1].series[0].values,
        primary:current.series.map(s=>s.values),axes:current.axes,cache};
    },
    extra({parts}) { assert.deepEqual(parts,[select(deck).partPath]); },
  };
});

scenario('P078',samples.P078,deck=>{
  const owner = address(257,6);
  const select = d => find(d,257,6);
  const sheet = 'Review Data';
  const changes = [['A5','Batch 34'],['B5',48],['A6','Batch 35']].map(([cell,value])=>({sheet,cell,expected:null,value}));
  const rows = at(owner,'setEmbeddedWorkbookCells',{appendRows:true,changes});
  const extend = at(owner,'setChartSeriesSource',{seriesIndex:0,sourceRange:"'Review Data'!$B$2:$B$6",
    categoryRange:"'Review Data'!$A$2:$A$6"});
  const value = at(owner,'setEmbeddedWorkbookCells',{changes:[{sheet,cell:'B5',expected:48,value:49}]});
  return {
    actions:[()=>rows,()=>extend,()=>value],
    observe(d,n,read) {
      const selected = select(d);
      const [measured,reference] = selected.series;
      const current = selected.workbookAst.sheets[0].cells;
      assert.equal(current.B6,undefined);
      assert.equal(current.A6?.value,n?'Batch 35':undefined);
      assert.equal(current.A5?.value,n?'Batch 34':undefined);
      assert.equal(current.B5?.value,n?n===3?49:48:undefined);
      assert.deepEqual(current.E4,select(deck).workbookAst.sheets[0].cells.E4);
      assert.deepEqual(reference,select(deck).series[1]);
      assert.deepEqual(measured.values,n>=2?[42,39,52,n===3?49:48,'']:[42,39,52]);
      assert.deepEqual(measured.categories,n>=2?['Batch 31','Batch 32','Batch 33','Batch 34','Batch 35']:['Batch 31','Batch 32','Batch 33']);
      assert.equal(measured.categoryFormula,"'Review Data'!$A$2:$A$"+(n>=2?6:4));
      assert.equal(measured.valueFormula,"'Review Data'!$B$2:$B$"+(n>=2?6:4));
      const cache = measured.sources.values.cache;
      assert.equal(cache.count,n>=2?5:3);
      assert.deepEqual(cache.levels[0].map(pt=>[pt.index,Number(pt.value)]),
        measured.values.flatMap((v,i)=>v===''?[]:[[i,v]]));
      assert.deepEqual(find(d,258,6).series,find(deck,258,6).series);
      if(n) {
        const b5 = read({scope:'chart',...owner,address:"'Review Data'!B5"}).chart.sourceCell;
        assert.equal(b5.value,current.B5.value);
      }
      return {values:measured.values,categories:measured.categories,cache,reference:reference.values,
        added:[current.A5?.value,current.B5?.value,current.A6?.value],range:[measured.categoryFormula,measured.valueFormula]};
    },
    extra({i,parts}) {
      const {partPath,sourceWorkbook}=select(deck);
      assert.deepEqual(parts,[[sourceWorkbook.partPath],[partPath],[partPath,sourceWorkbook.partPath].sort()][i]);
    },
  };
});

scenario('P111',samples.P111,(deck,original)=>{
  const donor = join(base,samples.P070);
  const file = open(donor,readFileSync(donor));
  const replacement = Buffer.from(file.readPreviewResource('ppt/media/image5.png').bytes);
  file.close();
  const node = diagram(deck,256).nodes.find(v=>v.text==='Pressure log');
  const initial = node.picture.resourceId;
  const bytes = Buffer.from(original.readPreviewResource(initial).bytes);
  const image = at(address(256,31),'replaceImage',{nodeId:node.id,mimeType:'image/png',dataBase64:replacement.toString('base64')});
  const rename = text=>diagramText(deck,256,'Compare sensors',text);
  return {
    actions:[()=>rename('Compare readings'),()=>image,()=>rename('Compare gauges')],
    observe(d,n,read) {
      const view = read({scope:'diagram',...address(256,31),nodeId:node.id,detail:true});
      const drawing = find(d,256,31);
      const id = view.nodes.items[0].picture.resourceId;
      const cache = drawing.diagram.drawing.find(shape=>shape.diagramModelId===node.picture.drawingId).fill;
      assert.equal(id!==initial,n>=2);
      assert.equal(cache.resourceId,id);
      const {data,drawing:part} = drawing.diagramMarkup;
      assert.equal(data.relationships.filter(r=>r.type.endsWith('/image')).length,0);
      const links = part.relationships.filter(r=>r.type.endsWith('/image'));
      assert.equal(links.length,1);
      assert.equal(links[0].id,cache.relationshipId);
      assert.equal(links[0].resolvedTarget,id);
      assert.deepEqual(drawing.diagram.labels,['Pressure log',['Compare sensors','Compare readings','Compare readings','Compare gauges'][n],'Confirm intake']);
      return {image:id,sha:sha256(n>=2?replacement:bytes),role:node.id,owner:part.partPath,
        id:cache.relationshipId,dataImages:0,...inspectDiagram(drawing.diagram)};
    },
    extra({saved,live,i}) {
      const cold=open('images.pptx',saved);
      assert.equal(sha256(cold.readPreviewResource(live.image).bytes),live.sha);
      if(i>=1)assert.equal(cold.ast().resourcePaths.includes(initial),false);
      cold.close();
    },
  };
});

scenario('P104',samples.P104,deck=>{
  const owner=address(256,7);
  const lines = find(deck,256,7).text.split('\n');
  const add = i => at(owner,'addAnimation',{trigger:'onClick',preset:'appear',paragraphBuild:'p',
    paragraphStart:i,paragraphEnd:i,delayMs:100+i*50,durationMs:600});
  const styled = find(deck,256,7).textBody.paragraphs;
  const set = values=>at(owner,'setShapeText',{paragraphs:values.map((text,index)=>{
    const paragraph=styled[Math.max(0,index-values.length+styled.length)];
    return {...paragraph,text,runs:[{...paragraph.runs[0],text}]};
  })});
  return {
    actions:[()=>({kind:'document.batch',commands:[add(0),add(1),set(['Cue check',...lines])]}),
      d=>command('updateAnimation',{slideId:'256',animationId:findPage(d,256).animations[1].id,trigger:'afterPrevious'}),
      ()=>set(['Title cue','Cue check',...lines])],
    observe(d,n,read) {
      const phase=n===0?[]:n===3?['Title cue','Cue check']:['Cue check'];
      const value=find(d,256,7).text.split('\n');
      assert.deepEqual(value,[...phase,...lines]);
      const paragraphs=find(d,256,7).textBody.paragraphs;
      for(const [i,p] of paragraphs.entries()){
        const authored=styled[Math.max(0,i-phase.length)];
        assert.equal(p.alignment,authored.alignment);
        for(const [run,from] of [[p.defaultRunProperties,authored.defaultRunProperties],[p.runs[0],authored.runs[0]]]){
          for(const key of ['bold','fontSize','fontRoles','color'])assert.deepEqual(run[key],from[key]);
        }
      }
      const effects=findPage(d,256).animations;
      assert.equal(effects.length,n?2:0);
      const schedule=read({scope:'timing',slideId:'256',detail:true}).schedule.items;
      assert.equal(schedule.length,effects.length);
      for(const [i,effect] of effects.entries()) {
        const index=i+phase.length;
        assert.equal(effect.targetShapeId,'7');
        assert.equal(effect.paragraphStart,index);
        assert.equal(effect.paragraphEnd,index);
        assert.equal(effect.trigger,n>=2&&i===1?'afterPrevious':'onClick');
        assert.equal(effect.delayMs,100+i*50);
        assert.equal(schedule[i].paragraph,index);
        assert.equal(schedule[i].branch,n>=2?'click:1':'click:'+(i+1));
        assert.equal(value[index],lines[i]);
      }
      return {value,steps:effects.map(e=>[e.id,e.paragraphStart,e.paragraphEnd,e.trigger,e.delayMs]),
        plan:schedule.map(e=>[e.animationId,e.branch,e.paragraph,e.start,e.end])};
    },
  };
});

if(['words','textForms','nativeText','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerTextControls({scenario,at,address});

if(['grid','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerGridControls({scenario,at,address,test,base,open,output,build,tree,sha256,changedParts});

if(['objects','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerShapeControls({scenario,at,address,base,open,sha256});
if(['basic','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerBasicControls({scenario,at,address});

if(['references','all'].includes(process.env.MOKREW_HANDOFF_UI_SET))registerReferenceControls({scenario,address,command,text});
