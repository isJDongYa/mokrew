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

export function registerPptxAgentDiagramCases({ scenario, cmd, batch, prepare, fromOriginal, text }) {
  const process = { slideId:'256', shapeId:'31' };
  const hierarchy = { slideId:'257', shapeId:'31' };
  const find = (deck,target) => deck.slides.find(row => row.id === target.slideId).elements.find(item => item.id === target.shapeId);
  const base = (source,n,target) => fromOriginal(n,deck => find(deck,target))(source);
  const key = (diagram,title) => diagram.nodes.find(node => node.editable && node.text === title).id;
  const probe = async (ctx,target) => {
    const shape = find(ctx.d.ast().presentation,target);
    const diagram = shape.diagram;
    const info = await ctx.read({scope:'diagram',...target,detail:true,limit:100});
    assert.deepEqual(info.nodes.items.map(item => item.id),diagram.semanticOrder);
    assert.deepEqual(info.nodes.items.map(item => item.text).filter(Boolean),diagram.labels);
    assert.deepEqual(info.connections.items,diagram.connections.slice(0,100));
    assert.deepEqual(info.appearance,diagram.appearance);
    const valid = new Set(diagram.nodes.map(item => item.id));
    for (const edge of diagram.connections) assert.ok(valid.has(edge.sourceId) && valid.has(edge.destinationId));
    for (const item of info.nodes.items) {
      const chain = new Set();
      for (let p = item; p; p=info.nodes.items.find(node => node.id === p.hierarchy?.parentId)) {
        assert.ok(!chain.has(p.id),'no cycles in the hierarchy');
        chain.add(p.id);
      }
      if (item.editable) {
        const cached = diagram.drawing.filter(node => item.drawingIds.includes(node.diagramModelId));
        assert.ok(cached.length && cached.every(node => node.text === (item.text ?? '')));
      }
    }
    return diagram;
  };
  const graph = data => [data.labels,data.connections.map(edge => [edge.type,edge.sourceId,edge.destinationId,edge.sourceOrder])];
  const branch = (diagram,title) => diagram.hierarchy.find(node => node.title === title);

  scenario('PC-047','65',fromOriginal('65',deck => {
    const { diagram } = find(deck,hierarchy);
    const level = (label,direction) => cmd('changeDiagramNodeLevel',{...hierarchy,nodeId:key(diagram,label),direction});
    return batch(level('Gauge audit','promote'),level('Gauge log','demote'));
  }),async ctx => {
    const current = await probe(ctx,hierarchy);
    const intake = branch(current,'Intake');
    assert.equal(branch(current,'Gauge audit').parentId,branch(current,ctx.changed ? 'Intake' : 'Gauge log').id);
    assert.equal(branch(current,'Gauge log').parentId,branch(current,ctx.changed ? 'Flow check' : 'Intake').id);
    assert.deepEqual(current.hierarchy.filter(node => node.parentId === intake.id).map(node => node.title),
      ['Flow check',ctx.changed ? 'Gauge audit' : 'Gauge log']);
    await ctx.reject(cmd('changeDiagramNodeLevel',{...hierarchy,nodeId:current.hierarchy[0].id,direction:'demote'}));
    await ctx.reject(cmd('changeDiagramNodeLevel',{...hierarchy,nodeId:intake.id,
      parentId:branch(current,'Gauge audit').id,direction:'demote'}),/cycle/u);
    return graph(current);
  });

  const list = {slideId:'256',shapeId:'71'};
  const outline = ['Scope','Collect','Measure','Review'];
  const levels = [0,1,2,1];
  const sourceList = prepare('72', cmd('setShapeText',{...list,paragraphs:outline.map((label,index) =>
    ({ level:levels[index],runs:[{text:label}] }))}));
  scenario('PC-048','72',cmd('convertListToDiagram',list),async ctx => {
    const selected = find(ctx.d.ast().presentation,list);
    if (!ctx.changed) {
      const before = (await ctx.read({scope:'shape',...list})).shape;
      assert.equal(before.text,outline.join('\n'));
      assert.deepEqual(selected.textBody.paragraphs.map(row => row.level),levels);
      return [before.text,levels];
    }
    const data = await probe(ctx,list);
    assert.deepEqual(data.labels,outline);
    assert.deepEqual(data.hierarchy.map(item => item.depth),[1,2,3,2]);
    assert.deepEqual(data.hierarchy.map(node => data.hierarchy.find(item => item.id === node.parentId)?.title),
      [undefined,'Scope','Collect','Scope']);
    assert.deepEqual(data.drawing.filter(node=>node.text).map(node=>node.text),outline);
    return graph(data);
  },sourceList);

  const pictures = {slideId:'257',shapeId:'72'};
  const convert = cmd('convertPicturesToDiagram',{slideId:'257',shapeIds:['72','73']});
  const resources = ['ppt/media/intakeCaption.png','ppt/media/dischargeCaption.png'];
  scenario('PC-049','72',convert,async ctx => {
    const slide = ctx.d.ast().presentation.slides[1];
    const agent = await ctx.read({scope:'slide',slideId:'257'});
    assert.equal(agent.shapes.items.length,ctx.changed ? 1 : 2);
    if (!ctx.changed) return slide.elements.map(node => node.description);
    const data = await probe(ctx,pictures);
    assert.deepEqual(data.labels,['Intake status indicator','Discharge runner & valves']);
    assert.deepEqual(data.drawing.flatMap(item => item.fill?.resourceId ? [item.fill.resourceId] : []),resources);
    if (ctx.saved) {
      const before = unzipSync(ctx.original), after = unzipSync(ctx.saved);
      for (const path of resources) assert.deepEqual(after[path],before[path]);
      for (const path of [data.parts.data,data.parts.drawing]) {
        const rels = Buffer.from(after[path.replace(/\/([^/]+)$/u,'/_rels/$1.rels')]).toString();
        for (const media of resources) assert.ok(rels.includes('../'+media.slice(4)));
      }
    }
    return graph(data);
  });

  scenario('PC-050','65',fromOriginal('65',deck =>
    cmd('deleteDiagramNode',{...hierarchy,nodeId:key(find(deck,hierarchy).diagram,'Intake')})),async ctx => {
    const data = await probe(ctx,hierarchy);
    const old = base(ctx.original,'65',hierarchy).diagram;
    const removed = branch(old,'Intake').id;
    assert.equal(data.drawing.length,old.drawing.length-(ctx.changed ? 3 : 0));
    assert.equal(data.hierarchy.some(item => item.id === removed),!ctx.changed);
    for (const label of ['Flow check','Gauge log'])
      assert.equal(branch(data,label).parentId,ctx.changed ? branch(data,'Shift lead').id : removed);
    if (ctx.changed) {
      const valid = new Set(data.nodes.map(node => node.id));
      assert.ok(data.drawing.every(shape => valid.has(shape.diagramModelId)));
    }
    return graph(data);
  });

  const sameName = fromOriginal('65',deck => cmd('setDiagramNodeText',
    {...process,nodeId:key(find(deck,process).diagram,'Compare sensors'),text:'Pressure log'}));
  scenario('PC-051','65',fromOriginal('65',deck => cmd('insertDiagramNode',
    {...process,nodeId:find(deck,process).diagram.semanticOrder[1],position:'after',text:'After second'})),async ctx => {
    const data = await probe(ctx,process);
    const expected = ['Pressure log','Pressure log',...(ctx.changed ? ['After second'] : []),'Confirm intake'];
    assert.deepEqual(data.labels,expected);
    assert.equal(data.semanticOrder[1],ctx.command.nodeId);
    assert.deepEqual(data.drawing.filter(item => item.text).sort((a,b)=>a.bounds.x-b.bounds.x).map(item=>item.text),expected);
    return graph(data);
  },bytes => prepare('65',sameName(bytes))(bytes));

  for (const [id,kind,values] of [['052','resetDiagramStyle',{}],['053','setDiagramLayout',{layout:'vertical'}],
      ['055','setDiagramPalette',{palette:'accent3'}]]) {
    scenario('PC-'+id,'67',cmd(kind,{...process,...values}),async ctx => {
      const data = await probe(ctx,process);
      const original = base(ctx.original,'67',process).diagram;
      assert.deepEqual(graph(data),graph(original));
      const cards = data.drawing.filter(item => item.text);
      if (id === '052') {
        assert.equal(cards[0].line.width,ctx.changed ? 2 : 5);
        assert.equal(cards[0].effects.length === 0,ctx.changed);
        if (ctx.changed) assert.equal(data.styleName,'Simple');
      } else if (id === '053') {
        assert.equal(data.appearance.layout,ctx.changed ? 'vertical' : 'horizontal');
        assert.equal(new Set(cards.map(row => row.bounds.y)).size,ctx.changed ? 3 : 1);
        assert.ok(data.drawing.some(shape => shape.geometry?.preset === (ctx.changed ? 'downArrow' : 'rightArrow')));
      } else {
        assert.equal(cards[0].fill.color,ctx.changed ? '#9BBB59' : '#B23E35');
        assert.deepEqual(data.layout,original.layout);
        assert.deepEqual(cards.map(item => item.bounds),original.drawing.filter(item => item.text).map(item => item.bounds));
        if (ctx.saved) assert.deepEqual(unzipSync(ctx.saved)[data.parts.layout],unzipSync(ctx.original)[data.parts.layout]);
      }
      return [data.appearance, data.styleName, cards.map(item => [item.bounds,item.fill.color,item.line.width,item.effects.length])];
    });
  }

  scenario('PC-054','60',fromOriginal('60',deck => cmd('setDiagramNodeText',{
    ...process,nodeId:key(find(deck,process).diagram,'Gate review'),text:'Gate ready & reviewed'})),async ctx => {
    const data = await probe(ctx,process);
    assert.equal(data.labels[1],ctx.changed ? 'Gate ready & reviewed' : 'Gate review');
    assert.equal(data.textConflicts?.[0].cachedText,ctx.changed ? undefined : 'Prior review');
    if (ctx.saved) for (const path of [data.parts.data,data.parts.drawing])
      assert.match(Buffer.from(unzipSync(ctx.saved)[path]).toString(),/Gate ready &amp; reviewed/u);
    return graph(data);
  });

  scenario('PC-056','66',cmd('splitDiagramShapes',process),async ctx => {
    const source = base(ctx.original,'66',process);
    const item = find(ctx.d.ast().presentation,process);
    assert.deepEqual(item.bounds,source.bounds);
    if (!ctx.changed) return graph(await probe(ctx,process));
    assert.equal(item.type,'group');
    const image = 'ppt/media/diagramIntakeCard.png';
    const picture = item.children.find(node => node.fill?.resourceId === image);
    const before = source.diagram.drawing.find(node => node.fill?.resourceId === image);
    assert.deepEqual(picture.bounds,before.bounds);
    assert.notEqual(picture.fill.relationshipId,before.fill.relationshipId);
    const labels = item.children.filter(child => child.text);
    assert.deepEqual(labels.map(child => child.text),source.diagram.labels);
    for (const label of labels) {
      const shape = (await ctx.read({scope:'shape',slideId:process.slideId,shapeId:label.id})).shape;
      assert.equal(shape.text,label.text);
      assert.equal(ctx.d.preflight(cmd('setShapeText',{
        slideId:process.slideId,shapeId:label.id,paragraphs:text('Edit independently')})).changed,true);
    }
    return [item.bounds,picture.bounds,labels.map(child=>[child.id,child.text,child.bounds])];
  });

  const flow = {slideId:'256',shapeId:'5'};
  const change = cmd('setShapePreset',{...flow,preset:'ellipse'});
  scenario('PC-188','43',change,async ctx => {
    const probe = async shapeId => (await ctx.read({scope:'shape',slideId:flow.slideId,shapeId,detail:true})).shape;
    const shape = await probe(flow.shapeId), line = await probe('8');
    const original = base(ctx.original,'43',flow);
    assert.equal(shape.geometry.preset,ctx.changed?'ellipse':'roundRect');
    assert.equal(shape.text,'Customer intake');
    assert.deepEqual(shape.bounds,original.bounds);
    assert.deepEqual(line.endConnection,{shapeId:'5',index:ctx.changed?2:1});
    assert.deepEqual(line.startConnection,{shapeId:'4',index:0});
    if (ctx.changed) assert.equal(line.bounds.x+line.bounds.width,shape.bounds.x);
    const capability = async shapeId => (await ctx.read({scope:'capabilities',slideId:flow.slideId,shapeId}))
      .capabilities.operations.find(entry=>entry.command===change.kind);
    assert.equal((await capability('5')).status,'candidate');
    assert.equal((await capability('4')).reason,'noChangeShapeType');
    await ctx.reject({...change,shapeId:'4'},/noChangeShapeType/u);
    await ctx.reject({...change,preset:'invalidPreset'},/Invalid PPTX/u);
    return [shape.geometry.preset,shape.text,shape.bounds,line.startConnection,line.endConnection,line.bounds];
  },prepare('43',cmd('setShapeText',{...flow,paragraphs:text('Customer intake')})));
}
