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
import { unzipSync } from 'fflate';
import { derive } from './pptx-derive-performance.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { nestedCenter } from './pptx-checks/support/nested-center.mjs';

// The history suite owns the command/tool pair, revision checks and cold reopen.
// Q-02, Q-04 and Q-29 share their witnesses with the master, chart and image cases there.
export function registerPptxAgentQueryCases({scenario,cmd,text,thread,author,fromOriginal}) {
  const query = (id,code,command,inspect,{source,...options} = {}) =>
    scenario(id,code,command,inspect,source,{repeat:true,...options});
  const hide = slideId => cmd('setSlideHidden',{slideId,hidden:true});
  const rename = (slideId,shapeId) => cmd('setShapeName',{slideId,shapeId,name:'Revision probe'});
  const transform = (slideId,shapeId,bounds) => cmd('setShapeTransform',{slideId,shapeId,bounds});
  const caption = {slideId:'256',shapeId:'4'};
  const palette = {masterPartPath:'ppt/slideMasters/slideMaster1.xml',colors:{accent2:'#A24636'}};
  const originalBounds = (deck,page,id) => deck.slides[page-1].elements.find(shape => shape.id === id).bounds;
  const duplicate = count => source => derive(count,source,new Date(2026,11,16,10,23,14));
  const trial = ({tool,revision},command) => tool('document_edit',{command,revision,dryRun:true,enterEdit:true});
  const preflight = async (context,command) => {
    const reply = await trial(context,command);
    const {preflight} = JSON.parse(reply.text);
    assert.ok(preflight.valid && preflight.wouldChange);
    assert.equal(preflight.baseRevision,context.revision);
    return preflight;
  };
  async function collect({read,snapshot},selector,key) {
    const rows = [];
    let total, offset = 0;
    do {
      const page = (await read({...selector,snapshot,offset}))[key];
      assert.equal(page.offset,rows.length);
      assert.ok(page.items.length || page.total === 0);
      rows.push(...page.items);
      offset = page.nextOffset;
      // Search can stop at the first hit beyond this window. Only its last
      // response has scanned the whole file and can report a total.
      if (selector.scope === 'search' && offset !== undefined) assert.equal(page.total,undefined);
      else {
        total ??= page.total;
        assert.equal(page.total,total);
        assert.equal(offset,rows.length < total ? rows.length : undefined);
      }
      if (offset !== undefined) assert.equal(offset,rows.length);
    } while (offset !== undefined);
    assert.equal(rows.length,total);
    return rows;
  }

  query('Q-01','P046',hide('256'),async ({read,changed,d}) => {
    const overview = await read({scope:'overview',limit:4});
    assert.deepEqual(await read({limit:4}),overview);
    const page = await read({scope:'slide',page:1,limit:4});
    assert.deepEqual(await read({page:1,limit:4}),page);
    assert.deepEqual(await read({limit:4},1),page);
    assert.equal(page.slide.hidden,changed);
    assert.equal(page.slide.hidden,d.ast().presentation.slides[0].hidden);
    return [overview.slides.total,page.slide.slideId,page.slide.hidden,page.shapes.items.length];
  });

  const image = {slideId:'256',shapeId:'9'};
  query('Q-03','P065',cmd('setShapeLocks',{...image,locks:{noSelect:true}}),async context => {
    const {capabilities} = await context.read({scope:'capabilities',...image});
    const crop = cmd('setImageCrop',{...image,crop:{left:7,right:4,top:0,bottom:2}});
    if (context.changed) {
      assert.ok(capabilities.operations.every(op => op.status === 'blocked'));
      await assert.rejects(() => trial(context,crop));
    } else {
      assert.ok(capabilities.operations.some(op => op.command === crop.kind && op.status === 'candidate'));
      await preflight(context,crop);
    }
    return [capabilities.reason,capabilities.operations];
  });

  query('Q-05','P144',cmd('replyModernComment',{...thread,...author,text:'Test reply'}),async ({read,changed,d}) => {
    const all = [];
    for (let page=1; page<=d.ast().presentation.slides.length; page++) {
      all.push(...(await read({scope:'comments',page,detail:true,limit:100})).comments.items);
    }
    assert.equal(all.length,6);
    assert.equal(new Set(all.map(item => item.authorId)).size,4);
    const root = all.find(item => item.commentId === thread.commentId);
    const {replies} = await read({scope:'comments',page:1,commentId:root.nodeId,detail:true});
    assert.equal(replies.total,changed ? 1 : 0);
    assert.equal(root.replies.total,replies.total);
    if (changed) assert.equal(replies.items[0].authorName,author.authorName);
    return [all.length,root.nodeId,replies.total];
  });

  for (const section of [false,true]) {
    const command = section ? fromOriginal('P115',deck => cmd('moveSection',{sectionId:deck.sections[1].id,position:0})) : hide('256');
    query(section ? 'Q-06-section' : 'Q-06-page','P115',command,async ({read,changed,id,reference,tool,d}) => {
      const compare = id => ({scope:'comparison',against:{id},limit:100});
      const forward = await read(compare(reference));
      const reply = await tool('document_read',{id:reference,pptx:compare(id)});
      const reverse = JSON.parse(reply.text).content.pptx;
      assert.equal(forward.baseline.snapshot,reverse.current.snapshot);
      assert.equal(forward.current.snapshot,reverse.baseline.snapshot);
      assert.equal(forward.differences.total,reverse.differences.total);
      assert.equal(forward.differences.total > 0,changed);
      const {items} = forward.differences;
      const ambiguous = items.filter(item => item.kind === 'slide-ambiguous');
      const ids = d.ast().presentation.slides.map(slide => slide.id);
      if (ambiguous.length) {
        assert.equal(ambiguous.length,5);
        assert.ok(ambiguous.every(item => item.requiresConfirmation));
        const duplicates = new Set(ids.filter(slide => slide !== '415'));
        for (const field of ['before','after']) assert.deepEqual(new Set(ambiguous.flatMap(item => item[field])),duplicates);
      }
      if (changed && section) {
        assert.equal(items.find(item => item.field === 'sections').after[0].name,'Calibration');
        assert.equal(items.filter(item => item.kind === 'slide-moved').length,ambiguous.length ? 0 : 2);
      } else if (changed && !ambiguous.length) assert.equal(items.find(item => item.field === 'hidden').after,true);
      const {slide} = await read({scope:'slide',page:1});
      assert.equal(slide.slideId,changed && section ? '258' : '256');
      assert.equal(slide.hidden,changed && !section);
      return [slide.slideId,slide.hidden,ids.length];
    },{compare:true});
  }

  query('Q-07','P136',original => {
    const parts = unzipSync(original);
    return cmd('replaceImage',{slideId:'257',shapeId:'5',mimeType:'image/png',dataBase64:Buffer.from(parts['ppt/media/image.png']).toString('base64')});
  },async ({read,changed}) => {
    const query = {scope:'delivery',issueKind:'unavailable-image'};
    const all = await read(query), selected = await read({...query,page:2});
    assert.equal(all.issues.total,changed ? 0 : 1);
    assert.equal(all.issues.total,selected.issues.total);
    return [all.status,all.issues.total,all.issues.items.map(item => item.page)];
  });

  const diagram = {slideId:'257',shapeId:'31'};
  const detail = deck => deck.slides[1].elements.find(item => item.id === diagram.shapeId).diagram;
  const node = deck => detail(deck).hierarchy.find(item => item.title === 'Gauge audit').id;
  query('Q-08','P110',fromOriginal('P110',deck => cmd('changeDiagramNodeLevel',{
    ...diagram,nodeId:node(deck),direction:'promote'})),async ({read,changed,d}) => {
    const selector = {scope:'diagram',...diagram,detail:true}, nodeId = node(d.ast().presentation);
    const one = (await read({...selector,nodeId})).nodes.items[0];
    const all = await read({...selector,limit:100});
    assert.equal(one.hierarchy.depth,changed ? 4 : 5);
    assert.deepEqual(one,all.nodes.items.find(n => n.id === nodeId));
    return [one.hierarchy.depth,all.nodes.total,all.connections.total];
  });

  query('Q-09','P092',cmd('setTextBoxProperties',{...caption,properties:{leftInset:48}}),async ({read,snapshot}) => {
    const selector = {scope:'layout',page:1,snapshot};
    const one = await read({...selector,shapeId:'4'}), all = await read({...selector,limit:100});
    assert.ok(one.lineCount && one.boxes.total && all.boxes.total >= one.boxes.total);
    return [one.lineCount,one.boxes.total,all.boxes.total,one.layoutHash];
  });

  query('Q-10','P120',cmd('setSlideMasterPalette',palette),async ({read,d,changed}) => {
    const {slide} = await read({scope:'slide',page:1});
    const selected = await read({scope:'master',masterPartPath:slide.master.partPath,detail:true});
    const {masters} = await read({scope:'master',limit:100});
    assert.equal(masters.total,3);
    assert.equal(selected.master.partPath,slide.master.partPath);
    assert.equal(selected.referencedBy.total,4);
    const accent = selected.master.theme.colors.accent2;
    assert.equal(accent,changed ? '#A24636' : '#B23E35');
    for (const page of d.ast().presentation.slides) {
      assert.equal(page.theme.colors.accent2,page.master.partPath===slide.master.partPath ? accent : '#B23E35');
    }
    return [masters.total,selected.referencedBy.total,selected.master.partPath,accent];
  });

  const math = {scope:'math',...caption,paragraph:0,equation:0};
  const address = '0.0.1.0.2';
  query('Q-11','P096',cmd('setMathSlot',{...caption,paragraph:0,equation:0,address,expected:'4',text:'19'}),async ({read,changed}) => {
    const slot = await read({...math,address});
    assert.equal(slot.node.expected,changed ? '19' : '4');
    const {shapes} = await read({scope:'slide',page:1});
    const runs = [];
    for (const {shapeId} of shapes.items) {
      const body = await read({scope:'text',page:1,shapeId});
      runs.push(...body.paragraphs.items.flatMap(p => p.runs.items.filter(r => r.math)));
    }
    assert.equal(runs.length,1);
    const queue = [math], visited = new Set(), texts = [];
    for (const selector of queue) {
      const {node,children} = await read(selector);
      assert.ok(!visited.has(selector.address));
      visited.add(selector.address);
      assert.equal(children.items.length,children.total);
      if (node.text) texts.push(node.text);
      for (const child of children.items) queue.push({...math,address:child.address});
    }
    assert.ok(texts.includes(slot.node.expected));
    return [visited.size,texts];
  });

  query('Q-12','P126',cmd('setImageCrop',{slideId:'256',shapeId:'87',crop:{left:6,right:5,top:2,bottom:1}}),
    async ({read,resource,render,d,changed}) => {
      const model = (await read({scope:'model3d',page:1,shapeId:'87'})).models.items[0];
      assert.equal(model.fallback.crop.left,changed ? 6 : 0);
      const modelBytes = await resource(model.resourceId,'model/gltf-binary');
      const poster = await render({resource:model.fallback.resourceId});
      assert.deepEqual(poster,Buffer.from(d.readPreviewResource(model.fallback.resourceId).bytes));
      return [model.drawingId,model.fallback.crop.left,modelBytes,sha256(poster)];
    },{scoped:true});

  query('Q-13','P060',cmd('setNotesText',{slideId:'256',paragraphs:text('First note')}),async ({read,first,changed,d}) => {
    const source = await read({scope:'slide',page:1});
    const body = sha256(JSON.stringify(source.shapes));
    if (changed) assert.equal(body,first.projected[1]);
    const pages = [];
    const one = (await read({scope:'notes',page:1})).notes;
    for (let page=1; page<=d.ast().presentation.slides.length; page++) {
      pages.push((await read({scope:'notes',page})).notes.lines.items.map(item => item.text));
    }
    assert.equal(pages.length,5);
    assert.equal(one.lines.items[0].text,pages[0][0]);
    assert.equal(pages[0][0]==='First note',changed);
    return [pages,body];
  });

  for (const count of [30,100,300]) {
    query('Q-14-B'+count,'P101',fromOriginal('P101',deck => hide(deck.slides[0].id)),async ({read,changed,d}) => {
      const {slides} = await read({scope:'overview',limit:4});
      assert.equal(slides.total,count);
      assert.equal(slides.items.length,4);
      assert.equal(slides.items[0].hidden,changed);
      assert.equal(slides.items[0].hidden,d.ast().presentation.slides[0].hidden);
      return [slides.total,slides.items[0].hidden];
    },{source:duplicate(count)});
  }

  query('Q-15','P047',fromOriginal('P047',deck => transform('258','8',{...originalBounds(deck,3,'8'),x:12700})),async context => {
    const {read,changed,snapshot} = context;
    const {shape} = await read({scope:'shape',slideId:'258',shapeId:'8'});
    assert.equal(shape.bounds.x,changed ? 12700 : 0);
    const bounds = {...shape.bounds,x:shape.bounds.x+12700};
    const result = await preflight(context,transform('258','8',bounds));
    assert.deepEqual(result.affectedSlideIds,['258']);
    assert.deepEqual(result.changedNodeIds,['pptx:shape:258:8']);
    assert.deepEqual(result.resourceChanges,{added:[],removed:[]});
    await assert.rejects(() => trial(context,transform('258','9999',bounds)));
    const plan = await read({scope:'plan',action:'title-styles',style:{bold:true},snapshot});
    return [shape.bounds.x,shape.childCount,plan.wouldChange];
  });

  query('Q-16','P064',fromOriginal('P064',deck => transform('256','2',{...originalBounds(deck,1,'2'),x:-12700})),
    async ({read,changed}) => {
      const selector = {scope:'quality',issueKind:'overflow'};
      const page = await read({...selector,page:1}), all = await read(selector);
      assert.equal(all.issues.total,changed ? 1 : 0);
      assert.deepEqual(all.issues.items,page.issues.items);
      if (changed) assert.equal(all.issues.items[0].excess.left,12700);
      return [all.issues.total,all.pages,all.drawings,all.testedPairs];
    },{inverse:deck => transform('256','2',originalBounds(deck,1,'2'))});

  const grouped = async ({read,d,snapshot}) => {
    const deck = d.ast().presentation, {x,y} = nestedCenter(deck.slides[2]);
    const hits = async region => (await read({scope:'region',slideId:'258',region,limit:100,snapshot})).hits;
    const small = await hits({x:x-1,y:y-1,width:2,height:2});
    const leaf = small.items.find(item => item.shapeId === '71');
    assert.deepEqual(leaf.groupPath,['79','78']);
    assert.equal(leaf.intersection.length,4);
    return {small,hits,center:[Math.round(x),Math.round(y)]};
  };
  query('Q-17','P131',fromOriginal('P131',deck => transform('258','79',{...originalBounds(deck,3,'79'),x:2100000})),
    async context => {
      const {small,hits,center} = await grouped(context);
      const all = await hits({x:0,y:0,...context.d.ast().presentation.slideSize});
      assert.ok(all.items.some(item => item.groupPath.includes('92')));
      return [small.total,all.total,center];
    });

  query('Q-18','P101',rename('256','90'),async ({read,resource,render,changed}) => {
    const {resources} = await read({scope:'resources',limit:100});
    assert.equal(new Set(resources.items.map(item => item.partPath)).size,resources.total);
    const media = [];
    for (const {partPath,mimeType} of resources.items) {
      if (!/^(audio|video)\//u.test(mimeType)) continue;
      media.push(await resource(partPath,mimeType));
      await assert.rejects(() => render({resource:partPath}),error => !(error instanceof assert.AssertionError));
    }
    assert.equal(media.length,2);
    const {shape} = await read({scope:'shape',page:1,shapeId:'90'});
    assert.equal(shape.name==='Revision probe',changed);
    return [resources.total,media,shape.name];
  },{scoped:true});

  query('Q-19','P058',rename('271','5'),async context => {
    const matches = await collect(context,{scope:'search',query:'Calibration',limit:1},'matches');
    assert.deepEqual(matches.map(m => m.slideId),['256','271','271','273']);
    assert.equal(matches[3].target,'cell');
    const search = async query => (await context.read({scope:'search',query})).matches;
    const grouped = await search('Checkpoint: Calibration Ω-17');
    assert.equal(grouped.total,1);
    assert.equal(grouped.items[0].name==='Revision probe',context.changed);
    assert.equal((await search('Definitely absent ǝ')).total,0);
    return matches.map(m => [m.slideId,m.shape,m.name,m.offset]);
  });

  query('Q-20','P130',rename('258','71'),async context => {
    const path = [], names = [];
    for (const shapeId of ['79','78','71']) {
      const {shape} = await context.read({scope:'shape',slideId:'258',shapeId});
      assert.deepEqual(shape.groupPath,path);
      assert.equal(shape.name==='Revision probe',context.changed && shapeId==='71');
      path.push(shape.shapeId);
      names.push(shape.name);
    }
    const {center} = await grouped(context);
    return [path,names,center];
  });

  query('Q-21','P101',fromOriginal('P101',deck => cmd('moveSlide',{slideId:deck.slides[0].id,position:149})),
    async ({read,first,changed,d}) => {
      const ids = d.ast().presentation.slides.map(slide => slide.id);
      const original = first?.projected[0] ?? ids;
      assert.equal(ids.length,300);
      const expected = [...original];
      if (changed) expected.splice(149,0,expected.shift());
      assert.deepEqual(ids,expected);
      const checks = [];
      for (const page of [1,150,300]) {
        const slideId = original[page-1];
        const byPage = await read({scope:'slide',page});
        const byId = await read({scope:'slide',slideId});
        assert.equal(byPage.slide.slideId,expected[page-1]);
        assert.equal(byId.slide.page,expected.indexOf(slideId)+1);
        checks.push([byPage.slide.slideId,byId.slide.page]);
      }
      return [ids,checks];
    },{source:duplicate(300)});

  query('Q-22','P115',hide('256'),async context => {
    const order = context.d.ast().presentation.slides.map(slide => slide.id);
    assert.equal(order.length,160);
    for (const limit of [4,24,100]) {
      const pages = await collect(context,{scope:'slides',limit},'slides');
      assert.deepEqual(pages.map(slide => slide.slideId),order);
      assert.equal(pages[0].hidden,context.changed);
    }
    return [order.length,context.changed];
  });

  query('Q-23','P087',cmd('setSlideMasterPalette',palette),async ({read,d,changed}) => {
    const styles = await read({scope:'styles',page:1});
    const {master} = await read({scope:'master',masterPartPath:palette.masterPartPath,detail:true});
    const colors = ['2','4'].map(id => styles.runs.items.find(item => item.shapeId === id).effective.color);
    const accent = master.theme.colors.accent2;
    assert.equal(accent,changed ? '#A24636' : '#B23E35');
    assert.equal(accent,d.ast().presentation.slides[0].theme.colors.accent2);
    assert.deepEqual(colors,['#15364E','#203C50']);
    return [styles.runs.total,colors,accent];
  });

  const table = {slideId:'256',shapeId:'6'}, cellId = '6:cell:0:0';
  query('Q-24','P076',cmd('setTableCellText',{...table,cellId,paragraphs:text('Route 121')}),async ({read,changed,snapshot}) => {
    const selector = {scope:'table',...table};
    const {cell} = await read({...selector,cellId});
    const row = await read({...selector,snapshot,offset:6,limit:6});
    const {cells} = await read({...selector,limit:100});
    assert.equal(cell.text,changed ? 'Route 121' : 'Route');
    assert.equal(cells.total,30);
    assert.equal(row.cells.items.length,6);
    assert.deepEqual(row.cells.items,cells.items.slice(6,12));
    assert.ok(cells.items.every(item => item.row+item.rowSpan<=5 && item.column+item.columnSpan<=6));
    assert.equal(cell.text,cells.items[0].text);
    return [cell.text,cells.total,row.cells.items.map(item => item.text)];
  });

  const layoutPartPath = 'ppt/slideLayouts/slideLayout1.xml';
  query('Q-25','P063',cmd('setSlideLayout',{slideId:'256',layoutPartPath}),async ({read,changed}) => {
    const current = await read({scope:'template',page:1});
    const selected = await read({scope:'template',page:1,layoutPartPath});
    assert.equal(current.layoutPartPath===layoutPartPath,changed);
    assert.equal(selected.layoutPartPath,layoutPartPath);
    return [current.layoutPartPath,current.roles,current.slots.total,current.slots.items.map(slot => slot.shapeId)];
  });

  query('Q-26','P068',cmd('setShapeTextCharacters',{...caption,replacements:[
    {paragraphIndex:0,runIndex:2,expected:'FE',text:'ND'}]}),async ({read,changed}) => {
    const full = await read({scope:'text',...caption});
    const range = (start,end) => read({scope:'text',...caption,range:{start,end}});
    const word = await range(5,9), cjk = await range(18,23), astral = await range(24,26);
    assert.equal(full.offsets.unit,'utf16');
    assert.equal(full.offsets.length,26);
    assert.equal(word.text,changed ? 'SAND' : 'SAFE');
    assert.equal(word.runs.total,2);
    assert.equal(cjk.text,'交接 Ω号');
    assert.equal(astral.text,'𐐷');
    assert.equal(full.paragraphs.items.map(row => row.text).join('\n').slice(5,9),word.text);
    return [full.paragraphs.total,word.text,cjk.text,astral.text];
  });

  query('Q-27','P095',cmd('updateAnimation',{slideId:'305',animationId:'17',delayMs:350,durationMs:800}),async context => {
    const target = await context.read({scope:'timing',page:5,query:'spTgt',limit:100});
    const nodes = await collect(context,{scope:'timing',page:5,detail:true,limit:100},'nodes');
    const effect = target.animations.items.find(item => item.id === '17');
    assert.equal(effect.targetShapeId,'2');
    assert.equal(effect.durationMs,context.changed ? 800 : 400);
    const conditions = nodes.filter(n => n.name.localName === 'cond');
    assert.equal(conditions.length,context.changed ? 7 : 6);
    if (context.changed) {
      assert.equal(effect.delayMs,350);
      assert.ok(conditions.some(n => n.effectiveAttributes.delay.value === '350'));
    }
    const paths = list => list.filter(n => n.name.localName==='spTgt').map(n => n.path);
    assert.deepEqual(paths(target.nodes.items),paths(nodes));
    return [effect.durationMs,effect.delayMs,target.nodes.total,target.animations.total,nodes.length,conditions.length];
  });

  query('Q-28','P101',fromOriginal('P101',deck => transform('256','2',{...originalBounds(deck,1,'2'),x:1524000})),
    async ({render,changed,first}) => {
      const images = [];
      for (const width of [960,240]) {
        const picture = await render({page:1,width});
        assert.equal(picture.width,width);
        if (changed) assert.notEqual(picture.sha256,first.projected[images.length][1]);
        images.push([width,picture.sha256]);
      }
      return images;
    },{scoped:true});
}
