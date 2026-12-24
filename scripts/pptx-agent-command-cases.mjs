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
// Additional two-adapter cases for check-pptx-agent-history.mjs.
import assert from 'node:assert/strict';
import { unzipSync } from 'fflate';

export function registerPptxAgentCommandCases({scenario,cmd,batch,prepare,fromOriginal,text,thread,author}) {
  function order(deck) { return deck.slides.map(slide => slide.id); }
  const expected = ['256','257','258','259','260'];
  const getOrder = async ({read,d}) => {
    const view = await read({scope:'slides',detail:true,limit:100});
    const deck = d.preview().presentation;
    assert.deepEqual(view.slides.items.map(row => row.slideId),order(deck));
    return {view,deck};
  };
  for (const [gap,ids] of [[0,['257','259','256','258','260']],[5,['256','258','260','257','259']]]) {
    scenario('PC-145-' + gap,'14',cmd('moveSlides',{slideIds:['259','257'],position:gap}),async ctx => {
      const {deck} = await getOrder(ctx);
      assert.deepEqual(order(deck),ctx.changed ? ids : expected);
      for (const slide of deck.slides) {
        const query = await ctx.read({scope:'slide',slideId:slide.id});
        assert.ok(query.shapes.items.every(shape => shape.slideId === slide.id));
        assert.ok(query.shapes.items.some(shape => shape.nodeId === 'pptx:shape:' + slide.id + ':2'));
      }
      return order(deck);
    });
  }

  const show = cmd('addCustomShow',{name:'Route A',slideIds:['256','258','259']});
  const shows = prepare('14',batch(show,cmd('addCustomShow',{name:'Route B',slideIds:['257','260']})));
  const metric={partPath:'customXml/survey-profile.xml',role:'characteristic',index:0,field:'relation',value:'lt'};
  const styleId = '{5940675A-B579-460E-94D1-54222C63F5DA}';
  const defaults = cmd('setDocumentDefaults',{recentColors:['#012345','#fe1200'],defaultTableStyleId:styleId,
    declaredConformance:'transitional'});
  scenario('PC-193','07',defaults,async ctx => {
    const view = await ctx.read({scope:'overview',detail:true});
    const colors = view.recentColors?.items ?? [];
    assert.equal(view.declaredConformance,ctx.changed?'transitional':undefined);
    await ctx.reject(cmd('setDocumentDefaults',{declaredConformance:'strict'}),/package family/u);
    assert.equal(view.defaultTableStyleId,ctx.changed ? styleId : '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}');
    assert.deepEqual(colors,ctx.changed ? ['012345','FE1200'].map(val => ({
      kind:'srgbClr',components:{val},transforms:[],
    })) : []);
    await ctx.reject(cmd('setDocumentDefaults',{recentColors:['#ABC']}),/recent color/u);
    await ctx.reject(cmd('setDocumentDefaults',{defaultTableStyleId:'{00000000-0000-0000-0000-000000000000}'}),/Unknown PPTX table style/u);
    return [view.defaultTableStyleId,colors];
  });
  scenario('PC-190','shared223', cmd('setCustomXmlMetadata',metric),async ctx => {
    const view = await ctx.read({scope:'overview',detail:true,limit:100});
    const entry = view.customXmlMetadata.items.find(item=>item.partPath===metric.partPath);
    assert.equal(entry.role,'additionalCharacteristics');
    assert.deepEqual(entry.relations,[ctx.changed?'lt':'ge']);
    const original = fromOriginal('shared223',d=>d.package.customXml)(ctx.original);
    const previous = original.find(item=>item.partPath===metric.partPath);
    const item = ctx.d.ast().presentation.package.customXml.find(item=>item.partPath===metric.partPath);
    assert.equal(item.characteristics[0].val,previous.characteristics[0].val);
    assert.equal(item.characteristics[0].relation,entry.relations[0]);
    await ctx.reject(cmd('setCustomXmlMetadata',{...metric,value:'unknown'}),/无效/u);
    if (ctx.saved) {
      const before=unzipSync(ctx.original), after=unzipSync(ctx.saved);
      for (const [path,bytes] of Object.entries(before)) if (path!==metric.partPath) assert.deepEqual(after[path],bytes);
    }
    return [entry.role,entry.relations];
  });
  const manager = cmd('setExtendedProperty',{name:'Manager', valueType:'lpwstr', value:'Administration 07'});
  scenario('PC-189','41',manager,async ctx => {
    const view = await ctx.read({scope:'overview',detail:true,limit:100});
    const fields = view.extendedProperties.items;
    const current = ctx.d.ast().presentation.package.properties.extended;
    const original = fromOriginal('41', d=>d.package.properties.extended)(ctx.original);
    assert.deepEqual(current,ctx.changed ? {...original,Manager:manager.value} : original);
    assert.deepEqual(fields.map(item=>item.name),Object.keys(current).sort());
    assert.ok(!JSON.stringify(fields).includes(manager.value));
    await ctx.reject({...manager,valueType:'i4'},/不匹配/u);
    if (ctx.saved) {
      const before = unzipSync(ctx.original), after = unzipSync(ctx.saved);
      assert.ok(Buffer.from(after['docProps/app.xml']).toString().includes(manager.value));
      for (const [path,bytes] of Object.entries(before)) if (path !== 'docProps/app.xml') assert.deepEqual(after[path],bytes);
    }
    return [current.Manager,fields];
  });
  const property = cmd('setCustomProperty',{name:'HarborNotice',valueType:'i4',value:52});
  const explicit = {...property,expectedValueType:'lpwstr',expectedPropertyId:2};
  scenario('PC-071','41',explicit,async ctx => {
    const selected = (await ctx.read({scope:'overview',detail:true})).customProperties.items[0];
    const value = ctx.d.ast().presentation.package.properties.custom[0];
    const previous = fromOriginal('41',d => d.package.properties.custom[0])(ctx.original);
    assert.equal(selected.propertyId,2);
    assert.equal(value.formatId,previous.formatId);
    assert.equal(selected.valueType,ctx.changed ? 'i4' : 'lpwstr');
    assert.equal(selected.name,'HarborNotice');
    assert.equal(value.value,ctx.changed ? 52 : previous.value);
    await ctx.reject({...explicit,expectedPropertyId:3},/身份或类型/u);
    await ctx.reject(ctx.changed ? explicit : property,/同名|身份或类型/u);
    if (ctx.saved) {
      const before = unzipSync(ctx.original), after = unzipSync(ctx.saved);
      assert.match(Buffer.from(after['docProps/custom.xml']).toString(),/<[^>]*i4>52<\//u);
      for (const [path,bytes] of Object.entries(before)) if (path !== 'docProps/custom.xml') assert.deepEqual(after[path],bytes);
    }
    return [selected.name,selected.propertyId,selected.valueType,value.value];
  });

  const repeat = ['260','256','259','256'];
  const rehearsal = prepare('09',batch(
    cmd('setSlideTransition',{slideId:'260',transition:{type:'wipe',direction:'d',speed:'slow',advanceOnClick:true,advanceAfterMs:2350}}),
    cmd('setSlideHidden',{slideId:'256',hidden:true}),
    cmd('addCustomShow',{name:'Read back',slideIds:repeat})));
  const selectShow = fromOriginal('09',deck => cmd('setShowProperties',{
    selection:{kind:'customShow',id:deck.customShows.at(-1).id},useTimings:true,loop:true,showAnimation:false}));
  const active = bytes => {
    const mixed = rehearsal(bytes);
    return prepare('09',selectShow(mixed))(mixed);
  };
  for (const range of [false,true]) {
    const command = range ? cmd('setShowProperties',{selection:{kind:'range',start:2,end:4},loop:false,useTimings:false}) : selectShow;
    scenario(range ? 'PC-073-range' : 'PC-073-custom','09',command,async ctx => {
      const {view} = await getOrder(ctx);
      const order = view.showOrder.items;
      const selected = ctx.changed !== range;
      const settings = view.showProperties;
      assert.equal(settings.selection.kind,selected ? 'customShow' : 'range');
      if (selected) {
        assert.equal(settings.loop,true);
        assert.equal(settings.useTimings,true);
        assert.deepEqual(order.map(row => row.slideId),repeat);
        assert.deepEqual(order.map(row => row.hidden),[false,true,false,true]);
        assert.equal(order[0].advanceAfterMs,2350);
      } else {
        assert.deepEqual(order.map(row => row.page),[2,4]);
        if (ctx.changed) {
          assert.equal(settings.loop,false);
          assert.equal(settings.useTimings,false);
          assert.ok(order.every(row => row.advanceAfterMs === undefined));
        }
      }
      assert.equal(ctx.d.ast().presentation.slides[4].transition.advanceAfterMs,2350);
      await ctx.reject(cmd('setShowProperties',{selection:{kind:'range',start:0,end:4}}));
      return [settings.selection,settings.loop,settings.useTimings,order.map(row => row.slideId)];
    },range ? active : rehearsal);
  }

  for (const mode of ['paper','fit','cover']) {
    const width = 9144000, height = 6858000;
    const change = cmd('setSlideSize',{type:'screen4x3',width,height,mode});
    scenario('PC-074-'+mode,'07',change,async ctx => {
      const original = fromOriginal('07',d => d)(ctx.original);
      const page = original.slides[0];
      const before = page.elements.find(item => item.id === '2').bounds;
      const native = (await ctx.read({scope:'overview'})).slideSize;
      const selected = (await ctx.read({scope:'shape',slideId:page.id,shapeId:'2'})).shape.bounds;
      assert.deepEqual(native,ctx.changed ? {width,height} : original.slideSize);
      const expected = mode === 'fit' ? {
        x:Math.round(before.x*.75),y:Math.round(before.y*.75+height/8),width:Math.round(before.width*.75),height:Math.round(before.height*.75),
      } : mode === 'cover' ? {...before,x:before.x-1524000} : before;
      assert.deepEqual(selected,ctx.changed ? expected : before);
      await ctx.reject({...change,height:0});
      return [native,selected];
    });
  }

  for (const removing of [true,false]) {
    scenario(removing ? 'PC-066' : 'PC-076','14',fromOriginal('14',deck => {
      const customShowId = deck.customShows.find(item => item.name === 'Route A').id;
      return removing ? cmd('deleteCustomShow',{customShowId})
        : cmd('updateCustomShow',{customShowId,slideIds:['259','258','256']});
    }),async ctx => {
      const {view,deck} = await getOrder(ctx);
      assert.deepEqual(order(deck),expected);
      const data = ctx.d.ast().presentation.customShows.map(show => [show.name,show.slideIds]);
      assert.equal(view.customShows.items.length,data.length);
      assert.deepEqual(data.find(([name]) => name === 'Route B')[1],['257','260']);
      const current = data.find(([name]) => name === 'Route A');
      if (removing && ctx.changed) assert.equal(current,undefined);
      else {
        assert.deepEqual(current[1],ctx.changed ? ['259','258','256'] : ['256','258','259']);
        if (!removing) await ctx.reject(batch(cmd('deleteSlide',{slideId:'257'}),
          {...ctx.command,slideIds:['256','257']}),/slide was not found: 257/u);
      }
      return data;
    },shows);
  }

  for (const merging of [true,false]) {
    scenario(merging ? 'PC-068' : 'PC-067','14',fromOriginal('14',deck => {
      const [first,second] = deck.sections;
      return merging ? cmd('mergeSections',{sectionId:second.id,targetSectionId:first.id}) :
        cmd('deleteSection',{sectionId:second.id});
    }),async ctx => {
      const {view,deck} = await getOrder(ctx);
      assert.deepEqual(order(deck),expected);
      const sections = ctx.d.ast().presentation.sections;
      assert.equal(sections.length,ctx.changed ? 1 : 2);
      assert.deepEqual(sections[0].slideIds,ctx.changed && merging ? expected : expected.slice(0,3));
      for (const item of view.showOrder.items) assert.equal(item.sectionId,sections.find(s => s.slideIds.includes(item.slideId))?.id);
      assert.deepEqual(ctx.d.ast().presentation.customShows.find(item => item.name === 'Route A').slideIds,['256','258','259']);
      return sections.map(section => [section.id,section.slideIds]);
    },shows);
  }

  const chart = {slideId:'257',shapeId:'6'};
  scenario('PC-020','31',cmd('setChartSeriesSource',{...chart,seriesIndex:0,sourceRange:"'Review Data'!$C$2:$C$4"}),
    async ctx => {
      const first = (await ctx.read({scope:'chart',...chart})).chart;
      const other = (await ctx.read({scope:'chart',...chart,seriesIndex:1})).chart;
      assert.equal(first.series.valueFormula,ctx.changed ? "'Review Data'!$C$2:$C$4" : "'Review Data'!$B$2:$B$4");
      assert.equal(first.series.points.total,3);
      assert.deepEqual(first.series.points.items.map(x => x.category),other.series.points.items.map(x => x.category));
      if (ctx.changed) assert.deepEqual(first.series.points.items.map(x => x.value),other.series.points.items.map(x => x.value));
      await ctx.reject({...ctx.command,sourceRange:"'Review Data'!$C$2:$C$3"});
      return [first.series.valueFormula,first.series.points.items];
    });

  const slideId = '256';
  const table = {slideId,shapeId:'5'};
  const address = (r,c) => '5:cell:' + r + ':' + c;
  const cell = (r,c) => ({...table,cellId:address(r,c)});
  const merge = cmd('mergeTableCells',{...table,startCellId:address(1,0),endCellId:address(2,1)});
  const top = {width:2,color:'#224466'};
  const merged = prepare('07',batch(merge,
    cmd('setTableCellPaint',{...cell(1,0),border:{target:'top',line:top}}),
    cmd('setTableCellPaint',{...cell(4,3),fill:{color:'#BCA954'}})));
  const matrix = async ctx => {
    const value = await ctx.read({scope:'table',...table,limit:100});
    const item = ctx.d.preview().presentation.slides[0].elements.find(s => s.id === '5');
    assert.equal(item.rows.length,value.rows);
    assert.equal(item.columns.length,value.columns);
    for (const row of item.rows) assert.equal(row.cells.length,value.columns);
    return item;
  };
  const lookup = async (ctx,r,c) => (await ctx.read({scope:'table',...cell(r,c)})).cell;
  const rowValue = (item,r) => item.rows[r].cells.map(c => c.text);
  const sizes = item => [item.columns.map(c => c.width),item.rows.map(r => r.height)];
  const total = collection => collection.reduce((a,b) => a+b,0);

  scenario('PC-166','07',merge,async ctx => {
    const grid = await matrix(ctx);
    const owner = await lookup(ctx,1,0);
    assert.equal(owner.rowSpan,ctx.changed ? 2 : 1);
    assert.equal(owner.columnSpan,ctx.changed ? 2 : 1);
    assert.equal(owner.text,ctx.changed ? 'North Pier\n42\nOuter Bay\n38' : 'North Pier');
    if (ctx.changed) {
      await ctx.reject({...merge,startCellId:address(2,1),endCellId:address(3,2)});
      for (const [r,c] of [[1,0],[1,1],[2,0],[2,1]]) {
        assert.equal((await lookup(ctx,r,c)).ownerCellKey,owner.cellKey);
      }
    }
    return [owner.text,owner.cellKey,rowValue(grid,3)];
  });

  scenario('PC-155','07',cmd('setTableCellText',{...cell(1,0),paragraphs:text('Merged data')}),async ctx => {
    const owner = await lookup(ctx,1,0), covered = await lookup(ctx,2,1);
    assert.equal(covered.covered,true);
    assert.equal(covered.ownerCellKey,owner.cellKey);
    assert.equal(owner.text === 'Merged data',ctx.changed);
    assert.equal(covered.text,undefined);
    await ctx.reject({...ctx.command,...cell(2,1)});
    return [owner.text,owner.rowSpan,owner.columnSpan];
  },merged);

  scenario('PC-158','07',cmd('pasteTableRange',{...table,startCellId:address(3,0),values:[['Q','R'],['S','T']]}),
    async ctx => {
      const grid = await matrix(ctx);
      if (ctx.changed) assert.deepEqual([rowValue(grid,3).slice(0,2),rowValue(grid,4).slice(0,2)],[['Q','R'],['S','T']]);
      await ctx.reject({...ctx.command,startCellId:address(2,1)});
      await ctx.reject({...ctx.command,startCellId:address(4,3)});
      const owner = await lookup(ctx,1,0);
      assert.equal(owner.columnSpan,2);
      return [rowValue(grid,3),rowValue(grid,4),owner.text];
    },merged);

  for (const [code,kind,fields,rows,columns,spanY,spanX] of [
    ['PC-160','deleteTableColumn',{columnId:'5:column:1'},5,3,2,1],
    ['PC-161','deleteTableRow',{rowId:'5:row:1'},4,4,1,2],
    ['PC-164','insertTableColumn',{referenceColumnId:'5:column:0',position:'after'},5,5,2,3],
    ['PC-165','insertTableRow',{referenceRowId:'5:row:1',position:'after'},6,4,3,2],
  ]) {
    scenario(code,'07',cmd(kind,{...table,...fields}),async ctx => {
      const grid = await matrix(ctx), owner = await lookup(ctx,1,0);
      assert.equal(grid.rows.length,ctx.changed ? rows : 5);
      assert.equal(grid.columns.length,ctx.changed ? columns : 4);
      assert.equal(owner.rowSpan,ctx.changed ? spanY : 2);
      assert.equal(owner.columnSpan,ctx.changed ? spanX : 2);
      assert.equal(owner.text,'North Pier\n42\nOuter Bay\n38');
      const corner = await lookup(ctx,grid.rows.length-1,grid.columns.length-1);
      assert.equal(corner.text,'Reviewed');
      assert.equal(corner.fill.color,'#BCA954');
      assert.equal(owner.borders.top.color,top.color);
      assert.equal(owner.borders.top.width,top.width);
      return [sizes(grid),owner.text,owner.rowSpan,owner.columnSpan,owner.borders,corner.fill];
    },merged);
  }

  for (const [id, kind] of [['PC-191','moveTableRow'], ['PC-192','duplicateTableRow']]) {
    const copying = kind === 'duplicateTableRow';
    scenario(id,'07',cmd(kind,{...table,rowId:'5:row:4',referenceRowId:'5:row:3',position:'before'}),async ctx => {
      const grid = await matrix(ctx);
      const reviewed = await lookup(ctx,ctx.changed ? 3 : 4,3);
      assert.equal(reviewed.text,'Reviewed');
      assert.equal(reviewed.fill.color,'#BCA954');
      assert.equal(grid.rows.length,ctx.changed && copying ? 6 : 5);
      assert.equal((await lookup(ctx,ctx.changed ? 4 : 3,0)).text,'Tide Beacon');
      const keys = [];
      for (const row of grid.rows) keys.push((await lookup(ctx,row.index,0)).cellKey);
      assert.equal(new Set(keys).size,grid.rows.length);
      if (ctx.changed && copying) assert.deepEqual(rowValue(grid,3),rowValue(grid,5));
      await ctx.reject({...ctx.command,rowId:'5:row:1'},/vertically merged/u);
      await ctx.reject({...ctx.command,referenceRowId:'5:row:2'},/vertically merged/u);
      await ctx.reject({...ctx.command,rowId:'5:row:01'},/row was not found/u);
      return [keys,reviewed.cellKey,reviewed.fill,grid.rows.map((_,i) => rowValue(grid,i))];
    },merged);
  }

  scenario('PC-169','07',cmd('setTableTrackSizes',{...table,widths:[2200000,2300000,1800000,2400000],
    heights:[650000,670000,690000,710000,730000]}),async ctx => {
    const grid = await matrix(ctx);
    if (ctx.changed) assert.deepEqual(sizes(grid),[ctx.command.widths,ctx.command.heights]);
    await ctx.reject({...ctx.command,widths:[2100000,2400000,2000000,2400000],heights:[650000,-1,690000,710000,730000]});
    return sizes(grid);
  });

  scenario('PC-162','07',cmd('distributeTableColumns',{...table,startId:'5:column:0',endId:'5:column:2'}),
    async ctx => {
      const grid = await matrix(ctx);
      const widths = sizes(grid)[0];
      const initial = fromOriginal('07',deck => sizes(deck.slides[0].elements.find(item => item.id === '5'))[0])(ctx.original);
      assert.equal(total(widths),total(initial));
      assert.equal(widths[3],initial[3]);
      if (ctx.changed) assert.ok(Math.max(...widths.slice(0,3))-Math.min(...widths.slice(0,3)) <= 1);
      return widths;
    },prepare('07',cmd('setTableTrackSizes',{...table,widths:[2200000,2300000,1800001,2400000]})));

  const textTarget = {slideId,shapeId:'3'};
  const replacement = cmd('replaceTextMatch',{...textTarget,paragraph:0,offset:21,length:11,search:'Calibration',replacement:'Review'});
  scenario('PC-177','13',replacement,async ctx => {
    const paragraph = await ctx.read({scope:'text',...textTarget,paragraph:0});
    assert.equal(paragraph.text.includes('Calibration / Review after'),ctx.changed);
    if (ctx.changed) await ctx.reject({...replacement,replacement:'Stale'});
    return paragraph.text;
  });

  const hide = slideId => cmd('setSlideHidden',{slideId,hidden:true});
  scenario('PC-183','07',batch(hide('256'),hide('257')),async ctx => {
    const {view} = await getOrder(ctx);
    assert.deepEqual(view.slides.items.map(row => row.hidden),[ctx.changed,ctx.changed,false]);
    await ctx.reject(batch(hide('258'),hide('absent')));
    return view.slides.items.map(row => [row.slideId,row.hidden]);
  });

  scenario('PC-153','55',cmd('setSlideTransition',{slideId,
    transition:{type:'wipe',direction:'l',speed:'slow',advanceOnClick:false,advanceAfterMs:3200}}),async ctx => {
    const timing = await ctx.read({scope:'timing',slideId});
    const transition = timing.transition;
    assert.equal(transition.type,ctx.changed ? 'wipe' : 'fade');
    assert.equal(transition.speed,ctx.changed ? 'slow' : 'med');
    assert.equal(transition.advanceOnClick,!ctx.changed);
    if (ctx.changed) {
      assert.equal(transition.advanceAfterMs,3200);
      assert.equal(transition.direction,'l');
    }
    if (ctx.phase === 'reopen') {
      const slide = Buffer.from(unzipSync(ctx.saved)['ppt/slides/slide1.xml']).toString();
      assert.equal((slide.match(/<p:transition\b/gu) ?? []).length,1);
      assert.doesNotMatch(slide,/<p:fade\b/u);
    }
    return transition;
  });

  scenario('PC-170','07',batch(cmd('splitTableCell',cell(1,0)),
    ...[[1,0],[1,1],[2,0],[2,1]].map(([r,c]) =>
      cmd('setTableCellText',{...cell(r,c),paragraphs:text('Separate ' + r + c)}))),async ctx => {
    const region = [];
    for (const [r,c] of [[1,0],[1,1],[2,0],[2,1]]) {
      const selected = await lookup(ctx,r,c);
      if (ctx.changed) {
        assert.equal(selected.text,'Separate ' + r + c);
        assert.equal(selected.covered,false);
        assert.equal(selected.rowSpan,1);
        assert.equal(selected.columnSpan,1);
        assert.equal(selected.ownerCellId,address(r,c));
      } else assert.equal(selected.ownerCellId,address(1,0));
      region.push([selected.text,selected.ownerCellId]);
    }
    return region;
  },merged);

  scenario('PC-154','07',cmd('setTableCellCharacters',{...cell(1,0),replacements:[
    {paragraphIndex:0,runIndex:1,expected:'Pier',text:'Deck'}]}),async ctx => {
    const item = (await matrix(ctx)).rows[1].cells[0];
    const [first,second] = item.textBody.paragraphs[0].runs;
    assert.equal(first.text,'North ');
    assert.equal(second.text,ctx.changed ? 'Deck' : 'Pier');
    assert.equal(second.bold,true);
    assert.equal((await lookup(ctx,1,1)).text,'42');
    assert.equal((await lookup(ctx,1,0)).text,item.text);
    return [first.text,second.text,second.bold];
  },prepare('07',cmd('setTableCellText',{...cell(1,0),paragraphs:[
    {runs:[{text:'North '},{text:'Pier',bold:true}]}]})));

  scenario('PC-156','07',cmd('setTableCellPaint',{...cell(1,0),fill:{color:'#516273'},
    border:{target:'right',line:top}}),async ctx => {
    const [selected,neighbor] = await Promise.all([lookup(ctx,1,0),lookup(ctx,1,1)]);
    assert.equal(selected.fill.color,ctx.changed ? '#516273' : '#FFFFFF');
    assert.equal(selected.borders?.right.color,ctx.changed ? top.color : undefined);
    assert.equal(neighbor.borders,undefined);
    assert.equal(neighbor.fill.color,'#FFFFFF');
    const edges = async c => (await ctx.read({scope:'table',detail:true,...cell(1,c)})).effective.edges;
    if (ctx.changed) for (const c of [0,1]) {
      const common = (await edges(c)).find(edge => edge.segment === 'v:1:1');
      assert.equal(common.line.color,top.color);
    }
    return [selected.fill,selected.borders,neighbor.fill];
  });

  const conditionalTable={slideId,shapeId:'6'};
  const conditionalCell=(r,c)=>({...conditionalTable,cellId:'6:cell:'+r+':'+c});
  const flags=enabled=>({firstRow:enabled,lastRow:enabled,firstColumn:enabled,lastColumn:enabled,
    bandedRows:enabled,bandedColumns:enabled});
  const inspectCell=(ctx,r,c)=>ctx.read({scope:'table',...conditionalCell(r,c),detail:true});
  const layerStyle='{76A140E5-9A47-40FE-8E93-AEB739DBEB90}';
  for(const [id,operation] of [['PC-157','setTableCellStyle'],['PC-171','clearTableDirectStyle']]) {
    const keepBorder=operation==='setTableCellStyle';
    scenario(id,'rtl76',cmd(operation,{...conditionalCell(0,4),...(keepBorder
      ? {fill:null,marginLeft:null,textDirection:'eastAsianVertical',verticalAlignment:'bottom'} : {})}),async ctx=>{
      const {cell,effective}=await inspectCell(ctx,0,4);
      const neighbor=await inspectCell(ctx,0,3);
      const {appearance}=await ctx.read({scope:'table',...conditionalTable});
      assert.equal(appearance.styleId,layerStyle);
      for(const key of Object.keys(flags(true))) assert.equal(appearance[key],true);
      assert.equal(cell.text,'ROUTE 1.5');
      assert.equal(cell.fill?.color,ctx.changed?undefined:'#347882');
      assert.equal(effective.fill.color,ctx.changed?'#C84055':'#347882');
      assert.equal(effective.text.color,'#FFFFFF');
      assert.equal(cell.borders?.bottom?.color,!ctx.changed||keepBorder?top.color:undefined);
      assert.equal(cell.marginLeft,ctx.changed&&keepBorder?undefined:12);
      if (keepBorder) {
        assert.equal(cell.textDirection,ctx.changed?'eastAsianVertical':undefined);
        assert.equal(cell.verticalAlignment,ctx.changed?'bottom':'middle');
      }
      assert.equal(neighbor.effective.fill.color,'#F2AD62');
      return [cell.fill?.color,effective.fill.color,cell.marginLeft,cell.borders?.bottom?.color,appearance.styleId,
        cell.textDirection,cell.verticalAlignment];
    },prepare('rtl76',batch(
      cmd('setTableCellStyle',{...conditionalCell(0,4),marginLeft:12}),
      cmd('setTableCellPaint',{...conditionalCell(0,4),fill:{color:'#347882'},border:{target:'bottom',line:top}}))));
  }
  scenario('PC-172','rtl76',cmd('setTableStyle',{...conditionalTable,...flags(true)}),async ctx=>{
    const {appearance}=await ctx.read({scope:'table',...conditionalTable});
    assert.equal(appearance.styleId,layerStyle);
    for(const key of Object.keys(flags(true))) assert.equal(appearance[key],ctx.changed);
    const colors=[];
    for(const [r,c,expected] of [[0,0,'#4A79AF'],[0,4,'#C84055'],[4,0,'#437A52'],[4,4,'#B55C9D'],
      [0,1,'#F2AD62'],[4,1,'#DB9BAF'],[1,0,'#88BAB2'],[1,4,'#E7BF7B'],[1,1,'#76C1A7'],[1,2,'#A9ABF5']]) {
      const sample=await inspectCell(ctx,r,c);
      assert.equal(sample.effective.fill.color,ctx.changed?expected:undefined);
      colors.push(sample.effective.fill.color);
    }
    return colors;
  },prepare('rtl76',cmd('setTableStyle',{...conditionalTable,...flags(false)})));

  const tall=cmd('setTableCellText',{...cell(1,0),paragraphs:Array.from({length:5},(_,index)=>({
    runs:[{text:'Vessel '+index,fontSize:26}],
  }))});
  const measured=async ctx=>{
    const box=(await ctx.read({scope:'layout',...cell(1,0)})).boxes.items[0];
    assert.equal(box.cellId,cell(1,0).cellId);
    assert.equal(box.lineCount,5);
    assert.equal(box.measured,true);
    assert.ok(box.overflow.y>0);
    return box.overflow.y;
  };
  scenario('PC-163','07',cmd('distributeTableRows',{...table,startId:'5:row:1',endId:'5:row:3'}),async ctx=>{
    const grid=await matrix(ctx), heights=sizes(grid)[1];
    assert.equal(heights[0],480000);
    assert.equal(heights[4],530000);
    assert.equal(total(heights.slice(1,4)),1700001);
    if(ctx.changed) assert.ok(Math.max(...heights.slice(1,4))-Math.min(...heights.slice(1,4))<=1);
    const overflow=await measured(ctx);
    assert.equal(overflow>1200000,ctx.changed);
    return [heights,overflow];
  },prepare('07',batch(tall,cmd('setTableTrackSizes',{...table,heights:[480000,1200000,200001,300000,530000]}))));
  for(const [code,kind,axis,amount] of [['PC-167','Column','width',1810000],['PC-168','Row','height',127000]]) {
    const row=axis==='height';
    scenario(code,'07',cmd('setTable'+kind+(row?'Height':'Width'),{...table,[row?'rowId':'columnId']:row?'5:row:1':'5:column:1',[axis]:amount}),
      async ctx=>{
        const grid=await matrix(ctx);
        const before=fromOriginal('07',deck=>deck.slides[0].elements.find(s=>s.id==='5'))(ctx.original);
        const expected=sizes(before);
        if(ctx.changed) expected[Number(row)][1]=amount;
        assert.deepEqual(sizes(grid),expected);
        assert.deepEqual(grid.bounds,before.bounds);
        const detail=await ctx.read({scope:'table',...cell(1,1),detail:true});
        assert.equal(detail.cell[row?'rowHeight':'columnWidth'],expected[Number(row)][1]);
        const overflow=row?await measured(ctx):0;
        if(row) assert.equal(overflow>1600000,ctx.changed);
        await ctx.reject({...ctx.command,[axis]:0});
        return [expected,grid.bounds,overflow];
      },row?prepare('07',tall):undefined);
  }
  scenario('PC-159','07',cmd('addTable',{slideId,shapeId:'120',rows:3,columns:4,
    bounds:{x:1400000,y:2400000,width:5000000,height:1200000}}),async ctx => {
    const grid = ctx.d.ast().presentation.slides[0].elements.find(item => item.id === '120');
    const select = {scope:'table',slideId,shapeId:'120'};
    if (!ctx.changed) {
      assert.equal(grid,undefined);
      await assert.rejects(() => ctx.read(select));
      return false;
    }
    const view = await ctx.read(select);
    assert.equal(view.columns,4);
    assert.equal(view.rows,3);
    assert.deepEqual(grid.bounds,ctx.command.bounds);
    assert.equal(total(sizes(grid)[0]),grid.bounds.width);
    assert.equal(total(sizes(grid)[1]),grid.bounds.height);
    return [grid.bounds,sizes(grid)];
  });

  // Existing OPC links carry a slide part path. Live links may additionally carry an explicit slide ID.
  const resolveSlide = (ctx,action) => {
    assert.equal(action.kind,'slide');
    const match = ctx.d.ast().presentation.slides.find(slide => slide.partPath === action.target);
    assert.ok(match);
    if (action.targetSlideId !== undefined) assert.equal(action.targetSlideId,match.id);
    return match.id;
  };
  const jump = cmd('setShapeAction',{slideId,shapeId:'2',action:{kind:'slide',targetSlideId:'258'}});
  scenario('PC-069','14',fromOriginal('14',deck => cmd('moveSection',{sectionId:deck.sections[1].id,position:0})),
    async ctx => {
      const {deck} = await getOrder(ctx);
      assert.deepEqual(order(deck),ctx.changed ? ['259','260','256','257','258'] : expected);
      const target = (await ctx.read({scope:'shape',slideId,shapeId:'2'})).shape.clickAction;
      assert.equal(resolveSlide(ctx,target),'258');
      const route = ctx.d.ast().presentation.customShows.find(item => item.name === 'Route A');
      assert.deepEqual(route.slideIds,['256','258','259']);
      return [order(deck),route.slideIds,resolveSlide(ctx,target)];
    },prepare('14',batch(jump,show)));

  scenario('PC-077','14',fromOriginal('14',deck =>
    cmd('updateSection',{sectionId:deck.sections[1].id,name:'New section'})),async ctx => {
    const {view,deck} = await getOrder(ctx);
    const sections = ctx.d.ast().presentation.sections;
    assert.deepEqual(order(deck),expected);
    const old = fromOriginal('14',deck => deck.sections)(ctx.original);
    assert.deepEqual(sections,[old[0],ctx.changed ? {...old[1],name:'New section'} : old[1]]);
    assert.equal(view.sections.items[1].name,sections[1].name);
    return sections;
  });

  const remove = cmd('deleteSlide',{slideId:'258'});
  scenario('PC-140','15',batch({...jump,action:null},remove),async ctx => {
    const {deck} = await getOrder(ctx);
    const {customShows,sections} = ctx.d.ast().presentation;
    const inScope = list => list.some(item => item.slideIds.includes('258'));
    assert.equal(order(deck).includes('258'),!ctx.changed);
    assert.equal(inScope(customShows),!ctx.changed);
    assert.equal(inScope(sections),!ctx.changed);
    const shape = (await ctx.read({scope:'shape',slideId,shapeId:'2'})).shape;
    if (!ctx.changed) {
      assert.equal(resolveSlide(ctx,shape.clickAction),'258');
      await ctx.reject(remove,/incoming slide action/u);
      const report = (await ctx.read({scope:'slide',slideId:'258',detail:true})).deletion;
      for (const source of ['action','section','customShow']) {
        assert.ok(report.impacts.items.some(impact => impact.source === source));
      }
    } else {
      assert.equal(shape.clickAction,undefined);
      assert.deepEqual(customShows[0].slideIds,['256','260']);
      assert.deepEqual(sections[1].slideIds,['259']);
      await assert.rejects(() => ctx.read({scope:'slide',slideId:'258'}));
    }
    return [order(deck),customShows[0].slideIds,sections[1].slideIds];
  },prepare('15',jump));

  scenario('PC-122','14',batch(jump,cmd('moveSlide',{slideId:'258',position:0})),async ctx => {
    const {deck} = await getOrder(ctx);
    const source = (await ctx.read({scope:'shape',slideId,shapeId:'2'})).shape;
    if (ctx.changed) {
      assert.equal(resolveSlide(ctx,source.clickAction),'258');
      assert.equal(order(deck)[0],'258');
      assert.equal((await ctx.read({scope:'slide',slideId:resolveSlide(ctx,source.clickAction)})).slide.page,1);
    } else assert.equal(source.clickAction,undefined);
    return [order(deck),source.clickAction && resolveSlide(ctx,source.clickAction)];
  });

  for (const [start,groups] of [
    ['256',[[],['256','257','258'],['259','260']]],
    ['258',[['256','257'],['258'],['259','260']]],
  ]) scenario('PC-065-' + start,'14',cmd('addSection',{name:'Added section',startSlideId:start}),async ctx => {
    const {view,deck} = await getOrder(ctx);
    assert.deepEqual(order(deck),expected);
    const selected = ctx.d.ast().presentation.sections;
    const target = ctx.changed ? groups : [['256','257','258'],['259','260']];
    assert.deepEqual(selected.map(s => s.slideIds),target);
    assert.deepEqual(view.sections.items.map(item => item.count),target.map(group => group.length));
    return selected.map(s => [s.id,s.name,s.slideIds]);
  });

  const comments = async (ctx,page=1) => (await ctx.read({scope:'comments',page,detail:true})).comments.items;
  const legacy = async (ctx,page) => (await comments(ctx,page)).filter(row => row.kind === 'legacy');
  const comment = (id,content) => cmd('addComment',{slideId:id,text:content,authorName:'Mira Quay',
    authorInitials:'MQ',createdAt:author.createdAt,x:210,y:140});
  const firstComment = {slideId,commentId:'1',authorId:'0'};
  const project = list => list.map(row => [row.nodeId,row.commentId,row.authorId,row.authorName,row.position,row.text]);

  scenario('PC-025','52',batch(comment('256','Page one'),comment('257','Page two')),async ctx => {
    const a = await legacy(ctx,1);
    const b = await legacy(ctx,2);
    assert.equal(a.length,ctx.changed ? 3 : 2);
    assert.equal(b.length,ctx.changed ? 1 : 0);
    if (ctx.changed) {
      for (const [item,id,content] of [[a.at(-1),'2','Page one'],[b[0],'3','Page two']]) {
        assert.equal(item.authorId,'0');
        assert.equal(item.commentId,id);
        assert.equal(item.text,content);
        assert.deepEqual(item.position,{x:210,y:140});
      }
    }
    return project([...a,...b]);
  });

  for (const remove of [true,false]) {
    const edit = remove ? cmd('deleteComment',firstComment) : cmd('updateComment',{...firstComment,text:'Revised'});
    scenario(remove ? 'PC-026' : 'PC-027','52',edit,async ctx => {
      const list = await legacy(ctx,1);
      const target = list.find(row => row.authorId === '0');
      const other = list.find(row => row.authorId === '1');
      assert.equal(other.commentId,'1');
      assert.equal(other.text,'Check the tide window before loading.');
      assert.equal(other.authorName,'Jun Narrows');
      assert.deepEqual(other.position,{x:1320,y:2000});
      if (remove && ctx.changed) assert.equal(target,undefined);
      else {
        assert.equal(target.text,ctx.changed ? 'Revised' : 'Confirm the gauge reference before dispatch.');
        assert.deepEqual(target.position,other.position);
        assert.equal(target.authorName,'Mira Quay');
        assert.equal(target.commentId,'1');
        await ctx.reject(cmd('deleteComment',{slideId,commentId:'1'}),/ambiguous/u);
      }
      assert.equal((await comments(ctx)).filter(row => row.kind === 'modern').length,1);
      return project(list);
    });
  }

  scenario('PC-028','52',cmd('updateCommentAuthor',{authorId:'0',name:'Jun Narrows',initials:'JN'}),async ctx => {
    const list = [...await legacy(ctx,1),...await legacy(ctx,2)];
    assert.equal(list.length,3);
    assert.deepEqual(list.map(item => item.authorId),['0','1','0']);
    assert.equal(ctx.d.ast().presentation.commentAuthors.length,2);
    for (const item of list) {
      const renamed = ctx.changed || item.authorId === '1';
      assert.equal(item.authorName,renamed ? 'Jun Narrows' : 'Mira Quay');
      assert.equal(item.authorInitials,renamed ? 'JN' : 'MQ');
    }
    return project(list);
  },prepare('52',comment('257','Cross-page history')));

  const addThread = cmd('addModernComment',{...author,slideId:'257',text:'Selection',
    anchor:{kind:'text',shapeId:'2',start:0,length:7}});
  const timeline = async (ctx,page=1) => (await comments(ctx,page)).filter(item => item.kind === 'modern');
  scenario('PC-057','52',addThread,async ctx => {
    const roots = await timeline(ctx,2);
    assert.equal(roots.length,ctx.changed ? 2 : 1);
    assert.equal((await timeline(ctx,1)).length,1);
    const added = roots.find(item => item.text === 'Selection');
    if (!ctx.changed) return false;
    const {anchor} = added;
    assert.deepEqual([anchor.kind,anchor.slideId,anchor.shapeId,anchor.start,anchor.length,anchor.contextLength],
      ['text','257','2',0,7,27]);
    const label = (await ctx.read({scope:'shape',page:2,shapeId:anchor.shapeId})).shape.text;
    assert.equal(label.slice(anchor.start,anchor.start + anchor.length),'Picture');
    assert.equal((label + '\r').length,anchor.contextLength);
    return [added.commentId,anchor];
  });

  const reply = (text,createdAt=author.createdAt) => cmd('replyModernComment',{...thread,...author,text,createdAt});
  const later = '2026-03-18T10:31:00.000Z';
  const responses = batch(reply('First'),reply('Second',later));
  const withReplies = prepare('52',responses);
  const initialThread = deck => deck.slides[0].modernComments[0];
  const contextual = (kind,details) => fromOriginal('52',deck =>
    cmd(kind,{...thread,replyId:initialThread(deck).replies[0].id,...details}));
  const assertThread = async (ctx,expected,status='active') => {
    const roots = await timeline(ctx);
    const model = initialThread(ctx.d.ast().presentation);
    if (!expected) {
      assert.equal(model,undefined);
      assert.equal(roots.length,0);
      return;
    }
    const root = roots[0];
    assert.equal(root.commentId,thread.commentId);
    assert.equal(root.status,status);
    assert.deepEqual(root.anchor,{kind:'slide',slideId});
    assert.equal(root.replyCount,expected.length);
    assert.deepEqual(root.replies.items.map(row => row.text),expected);
    for (const [index,row] of root.replies.items.entries()) {
      const entry = (await ctx.read({scope:'comments',page:1,commentId:row.nodeId})).comment;
      assert.equal(entry.parentNodeId,root.nodeId);
      assert.equal(entry.createdAt,row.text === 'First' ? author.createdAt : later);
      assert.equal(model.replies[index].id,row.commentId);
      assert.equal(entry.authorName,author.authorName);
      assert.equal(row.reactionCount,model.replies[index].reactions.length);
    }
    const available = new Set(ctx.d.ast().presentation.modernCommentAuthors.map(a => a.id));
    for (const item of [model,...model.replies]) assert.ok(available.has(item.authorId));
    return [root.status,root.anchor,root.replies.items.map(row => [row.commentId,row.text,row.createdAt,row.reactionCount])];
  };

  scenario('PC-059','52',responses,ctx => assertThread(ctx,ctx.changed ? ['First','Second'] : []));
  scenario('PC-060','52',cmd('updateModernComment',{...thread,status:'resolved'}),
    ctx => assertThread(ctx,['First','Second'],ctx.changed ? 'resolved' : 'active'),withReplies);
  for (const replyOnly of [true,false]) {
    const edit = replyOnly ? contextual('deleteModernComment') : cmd('deleteModernComment',thread);
    scenario(replyOnly ? 'PC-058-reply' : 'PC-058-thread','52',edit,async ctx => {
      const selected = ctx.changed ? (replyOnly ? ['Second'] : undefined) : ['First','Second'];
      const data = await assertThread(ctx,selected);
      const authors = ctx.d.ast().presentation.modernCommentAuthors;
      assert.equal(authors.some(item => item.name === author.authorName),!!selected);
      assert.equal((await legacy(ctx,1)).length,2);
      assert.equal((await timeline(ctx,2)).length,1);
      if (ctx.phase === 'reopen') {
        const parts = unzipSync(ctx.saved);
        assert.equal(!!parts['ppt/comments/thread1.xml'],replyOnly);
        const rels = Buffer.from(parts['ppt/slides/_rels/slide1.xml.rels']).toString();
        assert.equal(rels.includes('thread1.xml'),replyOnly);
      }
      return data ?? false;
    },withReplies);
  }

  const addReaction = contextual('addModernCommentReaction',{...author,reactionType:'like'});
  scenario('PC-061','52',addReaction,async ctx => {
    const data = await assertThread(ctx,['First','Second']);
    const model = initialThread(ctx.d.ast().presentation);
    const [first,second] = model.replies;
    assert.equal(first.reactions.length,ctx.changed ? 1 : 0);
    assert.equal(second.reactions.length,0);
    if (ctx.changed) {
      assert.equal(first.reactions[0].type,'like');
      assert.equal(first.reactions[0].authorId,first.authorId);
      await ctx.reject(ctx.command,/already reacted/u);
    }
    return data;
  },withReplies);

  scenario('PC-062','52',fromOriginal('52',deck => {
    const first = initialThread(deck).replies[0];
    return cmd('deleteModernCommentReaction',{...thread,replyId:first.id,authorId:first.authorId,reactionType:'like'});
  }),async ctx => {
    const data = await assertThread(ctx,['First','Second'],'resolved');
    const [first,second] = initialThread(ctx.d.ast().presentation).replies;
    assert.equal(first.reactions.length,ctx.changed ? 1 : 2);
    assert.equal(second.reactions.length,1);
    assert.equal(first.reactions.some(row => row.authorId === first.authorId),!ctx.changed);
    assert.equal(first.reactions.at(-1).authorName,'Lin');
    assert.equal(first.reactions.at(-1).type,'like');
    return data;
  },source => {
    const withComments = withReplies(source);
    const like = addReaction(withComments);
    const target = fromOriginal('52',deck => initialThread(deck).replies[1].id)(withComments);
    return prepare('52',batch(like,{...like,authorName:'Lin',authorInitials:'L',authorUserId:'lin-test'},
      {...like,replyId:target},cmd('updateModernComment',{...thread,status:'resolved'})))(withComments);
  });

  scenario('PC-184','39',{kind:'document.removeDigitalSignatures'},async ctx => {
    const deck = ctx.d.ast().presentation;
    const entries = deck.package.specialParts.signatures;
    assert.deepEqual(entries,ctx.changed ? [] : ['_xmlsignatures/dispatch.xml']);
    const slide = await ctx.read({scope:'slide',page:1});
    const source = fromOriginal('39',deck => deck.slides[0])(ctx.original);
    assert.equal(slide.shapes.total,source.elements.length);
    if (!ctx.changed) await ctx.reject(cmd('setSlideHidden',{slideId,hidden:true}),/signed/u);
    if (ctx.phase === 'reopen') {
      const before = unzipSync(ctx.original);
      const after = unzipSync(ctx.saved);
      const removed = Object.keys(before).filter(path => !(path in after));
      assert.equal(removed.length,5);
      assert.ok(removed.includes('_xmlsignatures/fictitious-transfer.cer'));
      assert.ok(removed.every(path => path.startsWith('_xmlsignatures/')));
      assert.ok(Object.keys(after).every(path => !path.startsWith('_xmlsignatures/')));
      for (const [path,bytes] of Object.entries(after)) {
        if (['[Content_Types].xml','_rels/.rels'].includes(path)) {
          assert.doesNotMatch(Buffer.from(bytes).toString(),/_xmlsignatures|digital-signature/u);
        } else assert.deepEqual(bytes,before[path]);
      }
    }
    return entries;
  });
}
