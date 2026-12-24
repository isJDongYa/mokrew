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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export function registerPptxHandoffCases({scenario,cmd,batch,prepare,fromOriginal,fixtures,file,openNative}) {
  const target = {slideId:'257',shapeId:'6'};
  const sheet = 'Review Data';
  const changes = [['A5','Batch 34'],['B5',48],['A6','Batch 35']].map(([cell,value])=>({sheet,cell,expected:null,value}));
  const append = cmd('setEmbeddedWorkbookCells',{...target,appendRows:true,changes});
  const source = cmd('setChartSeriesSource',{...target,seriesIndex:0,
    sourceRange:"'Review Data'!$B$2:$B$6",categoryRange:"'Review Data'!$A$2:$A$6"});
  const at = (ctx,extra={})=>ctx.read({scope:'chart',...target,...extra});
  scenario('PC-088-append','31',append,async ctx=>{
    const {chart}=await at(ctx);
    assert.equal(chart.series.points.total,3);
    const labels=[];
    for (const change of changes) {
      const read=()=>at(ctx,{address:sheet+'!'+change.cell});
      if(ctx.changed) {
        const {sourceCell}= (await read()).chart;
        labels.push(sourceCell.value);
        assert.equal(sourceCell.value,change.value);
      } else await assert.rejects(read);
    }
    await ctx.reject({...append,changes:[changes[1]]},/append|occupied|category/iu);
    for (const cell of ['A4','A8','D5']) await ctx.reject({...append,changes:[{...changes[0],cell}]},/chart|occupied|consecutive/iu);
    if(ctx.saved) {
      const part=chart.source.partPath;
      const before=unzipSync(ctx.original),after=unzipSync(ctx.saved);
      const prior=unzipSync(before[part]),next=unzipSync(after[part]);
      const sheet='xl/worksheets/sheet1.xml';
      const xml=Buffer.from(next[sheet]).toString();
      assert.ok(xml.includes('ref="A1:E6"') && xml.includes('r="B5"') && !xml.includes('r="B6"'));
      for(const path in before) if(path!==part && !path.endsWith('/'))assert.deepEqual(after[path],before[path]);
      for(const path in prior) if(path!==sheet && path!=='xl/workbook.xml' && !path.endsWith('/'))assert.deepEqual(next[path],prior[path]);
    }
    return labels;
  });
  scenario('PC-020-category-range','31',source,async ctx=>{
    const points=(await at(ctx)).chart.series.points;
    assert.equal(points.total,ctx.changed?5:3);
    assert.equal((await at(ctx,{seriesIndex:1})).chart.series.points.total,3);
    if(ctx.changed) {
      const b5=(await at(ctx,{pointIndex:3})).chart;
      assert.equal(b5.pointSource.value,48);
      assert.equal(b5.series.selectedPoint.category,'Batch 34');
      assert.equal(b5.pointSource.matchesCache,true);
      assert.equal(points.items[4].value,'');
    }
    await ctx.reject({...source,categoryRange:"'Review Data'!$B$2:$B$6"},/longer local/iu);
    await ctx.reject({...source,categoryRange:"'Review Data'!$A$2:$A$7",sourceRange:"'Review Data'!$B$2:$B$7"},/text labels/iu);
    if(ctx.saved) {
      const book=(await at(ctx)).chart.source.partPath;
      assert.deepEqual(unzipSync(ctx.saved)[book],unzipSync(ctx.original)[book]);
    }
    return points.items;
  },prepare('31',append));

  const shape={slideId:'256',shapeId:'31'};
  const picture=fromOriginal('66',deck=>{
    const f=deck.slides[0].elements.find(e=>e.id==='31');
    const item=f.diagram.nodes.find(n=>n.text==='Pressure log');
    const path=join(fixtures,file('23'));
    const donor=openNative(path,readFileSync(path));
    try {
      const bytes=donor.readPreviewResource('ppt/media/image5.png').bytes;
      return cmd('replaceImage',{...shape,nodeId:item.id,mimeType:'image/png',dataBase64:Buffer.from(bytes).toString('base64')});
    } finally { donor.close(); }
  });
  scenario('PC-085-diagram','66',picture,async ctx=>{
    const data=await ctx.read({scope:'diagram',...shape,detail:true});
    const item=data.nodes.items.find(node=>node.id===ctx.command.nodeId);
    const target=item.picture.resourceId;
    assert.equal(target==='ppt/media/diagramIntakeCard.png',!ctx.changed);
    const capability=(await ctx.read({scope:'capabilities',...shape})).capabilities;
    const action=capability.operations.find(row=>row.command===ctx.command.kind);
    assert.deepEqual(action.target.nodeIds,[ctx.command.nodeId]);
    await ctx.reject({...ctx.command,nodeId:data.nodes.items[1].id},/no editable embedded picture/iu);
    await ctx.reject({...ctx.command,dataBase64:'AAAA'},/image|picture/iu);
    if(ctx.saved){
      const after=unzipSync(ctx.saved);
      assert.equal(after['ppt/media/diagramIntakeCard.png'],undefined);
      assert.equal(Buffer.from(after[target]).toString('base64'),ctx.command.dataBase64);
      assert.deepEqual(after[data.sourceParts.data],unzipSync(ctx.original)[data.sourceParts.data]);
    }
    return [target,item.text];
  });

  const owner={slideId:'256',shapeId:'7'};
  const effect=i=>cmd('addAnimation',{...owner,trigger:'onClick',preset:'appear',paragraphBuild:'p',
    paragraphStart:i,paragraphEnd:i,delayMs:100+i*50,durationMs:600});
  const addLine=cmd('setShapeText',{...owner,paragraphs:['Cue check','Archive marker','Ledger confirmed'].map(text=>({runs:[{text}]}))});
  scenario('PC-001-paragraph','58',batch(effect(0),effect(1),addLine),async ctx=>{
    const view=await ctx.read({scope:'timing',slideId:'256',detail:true});
    assert.deepEqual(view.schedule.items.map(item=>[item.shapeId,item.paragraph,item.paragraphEnd,item.branch]),
      ctx.changed?[['7',1,1,'click:1'],['7',2,2,'click:2']]:[]);
    await ctx.reject(effect(4),/paragraph/iu);
    await ctx.reject({...effect(1),paragraphEnd:0},/range/iu);
    return view.schedule.items;
  });
}
