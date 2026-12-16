// Real file-tree and ribbon controls for the Mokrew side of checklist 04.
// The independent AST controls are read-only references. No edit is sent from
// this script via document.command, and no external editor results are implied.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve,basename} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
import {changedParts,sha256} from './pptx-external-agent-roundtrip.mjs';
import {replaceSlideTextInput} from './check-pptx-text-input.mjs';
import {equivalentHandoff} from './pptx-handoff-equivalence.mjs';
import {gestures} from './check-pptx-object-gestures-desktop.mjs';
import {pageCases,designCases,importCases,observePage} from './pptx-handoff-pages.mjs';
import {editPage} from './pptx-handoff-page-ui.mjs';
import {mediaCases,linkedCases,observeMedia,linkedPictureFixture} from './pptx-handoff-media.mjs';
import {editMedia} from './pptx-handoff-media-ui.mjs';
import {smartCases,observeSmart} from './pptx-handoff-smart.mjs';
import {editSmart} from './pptx-handoff-smart-ui.mjs';
import {textCases,observeText} from './pptx-handoff-text.mjs';
import {gridCases,observeGrid} from './pptx-handoff-grid.mjs';
import {referenceCases,observeReferences} from './pptx-handoff-references.mjs';
import {shapeCases,observeShapes} from './pptx-handoff-shapes.mjs';
import {basicCases,observeBasic} from './pptx-handoff-basic.mjs';
import {editBasic,verifyBasic} from './pptx-handoff-basic-ui.mjs';
import {editGrid,inspectGridEdge} from './pptx-handoff-grid-ui.mjs';
import {editText} from './pptx-handoff-text-ui.mjs';

const code=process.env.MOKREW_HANDOFF_UI_CASE;
const isThread=code==='P099'||code==='P144';
const mode=process.env.MOKREW_HANDOFF_UI_MODE??'inplace';
const fixtures={
  ...basicCases,
  ...pageCases,
  ...mediaCases,
  ...linkedCases,
  ...smartCases,
  ...textCases,
  ...shapeCases,
  ...referenceCases,
  ...Object.fromEntries(Object.entries(gridCases).filter(([k])=>k!=='P079')),
  ...designCases,
  ...importCases,
  P054:'pptx-09-native-show-settings.pptx',P061:'pptx-15-section-organization.pptx',
  P063:'pptx-17-master-layout-design.pptx',P094:'pptx-47-transition-directions-and-morph.pptx',
  P047:'pptx-02-shapes-groups-and-layering.pptx',
  P101:'pptx-55-audio-video-captions.pptx',P123:'pptx-78-narration-and-saved-timings.pptx',
  P106:'pptx-60-smartart-process-and-hierarchy.pptx',P115:'pptx-70-large-composite-geometry.pptx',
  P070:'pptx-23-picture-editing-and-shared-assets.pptx',P099:'pptx-52-native-review-anchors.pptx',
  P144:'regressions/modern-comments/pptx-52-optional-body-multi-monikers.pptx',
  P124:'pptx-79-chart-compatibility-and-secondary-axis.pptx',
  P078:'pptx-31-native-chart-workbooks-and-series-ranges.pptx',
  P084:'pptx-37-strict-channel-survey.pptx',P096:'pptx-49-native-office-math-and-subexpressions.pptx',
  P065:'pptx-19-object-clipboard-and-trigger.pptx',P111:'pptx-66-smartart-split-picture-relationships.pptx',
  P104:'pptx-58-native-animation-cues-and-paragraphs.pptx',
};
export const handoffUiFixtures=fixtures[code]?[fixtures[code]]:[];
const ribbon='.document-ribbon:not([hidden])';
const canvas='.document-body .slide-surface[data-document-page]:not([hidden])';
const field='.form-popover form';
const title=name=>'.tab[data-active=true] button.title[aria-label='+JSON.stringify(name)+']';
const clone=data=>JSON.parse(JSON.stringify(data));
const state=({id,revision,astRevision,cursor,cleanCursor,dirty,version,path})=>({id,revision,astRevision,cursor,cleanCursor,dirty,version,name:path.split('/').at(-1)});

function describe(deck,cells){
  if(referenceCases[code])return observeReferences(code,deck);
  if(basicCases[code])return observeBasic(code,deck);
  if(shapeCases[code])return observeShapes(code,deck);
  if(gridCases[code])return observeGrid(code,deck);
  if(textCases[code])return observeText(code,deck);
  if(smartCases[code])return observeSmart(code,deck);
  if(mediaCases[code]||linkedCases[code])return observeMedia(code,deck);
  if(pageCases[code]||designCases[code]||importCases[code])return observePage(code,deck);
  const {slides,customShows,sections,masters}=deck;
  if(code==='P054'){
    const show=customShows[0];
    const shape=slides.find(s=>s.id==='257').elements.find(s=>s.id==='2');
    return {order:slides.map(s=>s.id),show:show.name,route:show.slideIds,
      heading:shape.textBody.paragraphs[0].runs.map(r=>r.text).join('')};
  }
  if(code==='P061')return {sections,shows:customShows,...(process.env.MOKREW_HANDOFF_EXTERNAL_SOURCE?{order:slides.map(s=>s.id)}:{})};
  if(code==='P063')return {layout:slides[0].layout.partPath,masterFonts:masters.map(m=>m.theme.fonts)};
  const at=(page,id)=>slides.find(s=>s.id===page).elements.find(s=>s.id===id);
  if(code==='P104'){
    const effects=slides[0].animations;
    for(const e of effects){
      assert.equal(e.targetShapeId,'7');assert.equal(e.preset,'appear');assert.equal(e.durationMs,600);
    }
    return {value:at('256','7').text.split('\n'),steps:effects.map(e=>[e.id,e.paragraphStart,e.paragraphEnd,e.trigger,e.delayMs])};
  }
  if(code==='P065'){
    const {elements,animations}=slides[0],ids=elements.map(s=>s.id),links=[];
    assert.equal(ids.length,new Set(ids).size);
    for(const group of [['4','5','8'],ids.slice(8,11),ids.slice(11)]){
      if(!group.length)continue;
      const [start,end,path]=group,line=at('256',path);
      assert.equal(line.startConnection.shapeId,start);assert.equal(line.endConnection.shapeId,end);
      const effects=animations.filter(a=>a.triggerShapeId===start&&a.targetShapeId===end);
      assert.equal(effects.length,1);assert.equal(effects[0].delayMs,150);assert.equal(effects[0].durationMs,725);
      const action=at('256',end).clickAction;
      links.push([start,path,end,action?.targetSlideId??slides.find(s=>s.partPath===action?.target)?.id]);
    }
    return {ids,links,effects:animations.map(a=>[a.triggerShapeId,a.targetShapeId,a.preset])};
  }
  if(code==='P084'){
    const obj=at('256','6'),pic=at('256','5');
    return {border:pic.line,link:obj.clickAction,bounds:obj.bounds,conformance:deck.conformance};
  }
  if(code==='P096'){
    const formulas=[at('256','4').text,at('257','4').text,at('257','5').text];
    const den=formulas[0].match(/\/(\d+)$/u)?.[1];
    return {den,formulas};
  }
  if(code==='P078'){
    const chart=at('257','6'),[measured,reference]=chart.series,current=cells??chart.workbookAst.sheets[0].cells;
    assert.equal(current.B6,undefined);
    return {values:measured.values,categories:measured.categories,cache:measured.sources.values.cache,reference:reference.values,
      added:[current.A5?.value,current.B5?.value,current.A6?.value],range:[measured.categoryFormula,measured.valueFormula]};
  }
  if(isThread){
    const comment=slides.find(s=>s.id==='257').modernComments[0];
    return {id:comment.id,anchor:comment.anchor,position:comment.position,bounds:at('257','2').bounds,
      replies:comment.replies.map(r=>[r.authorName,r.createdAt,r.text])};
  }
  if(code==='P070'){
    const images=['5','6','8'].map(id=>at('256',id));
    assert.equal(images[0].resourceId,images[2].resourceId);
    assert.equal(images[0].resourceId,at('257','5').resourceId);
    return {references:images.map(v=>v.resourceId),crop:images[0].crop};
  }
  if(code==='P124'){
    const chart=at('257','5'),line=chart.plots[1].series[0];
    const plots=chart.plots.map(({type,axisIds,series,editableValues})=>({type,axisIds,editableValues,seriesIndices:series.map(s=>s.index)}));
    return {source:chart.sourceWorkbook.partPath,plots,values:line.values,primary:chart.series.map(s=>s.values),axes:chart.axes,cache:line.sources.values.cache.levels[0]};
  }
  if(code==='P101'||code==='P123'){
    const video=at('256','90'),audio=at('256','91');
    const original={picture:video.posterResourceId,video:video.resourceId,captions:video.mediaCaptions,bookmarks:video.mediaBookmarks,
      playback:video.playback,audio:audio.resourceId,audioBookmarks:audio.mediaBookmarks};
    return code==='P101'?{bounds:video.bounds,audioPlayback:audio.playback,...original}
      :{heading:at('256','2').text,transition:slides[0].transition,voice:audio.playback,...original};
  }
  if(code==='P106'||code==='P115'||code==='P111'){
    const inspect=({labels,parts,layout,styleName,colorName,nodes,connections,drawing})=>{
      const keys=new Set(nodes.map(n=>n.id));assert.equal(keys.size,nodes.length);
      for(const edge of connections)assert.ok(keys.has(edge.sourceId)&&keys.has(edge.destinationId));
      for(const item of drawing)assert.ok(keys.has(item.diagramModelId));
      for(const text of labels)assert.ok(nodes.some(n=>n.text===text)&&drawing.some(n=>n.text===text));
      return {labels,parts,layout,styleName,colorName,nodes:keys.size,edges:connections.length};
    };
    const flow=inspect(at('256','31').diagram);
    if(code==='P111'){
      const {diagram,diagramMarkup}=at('256','31');
      const node=diagram.nodes.find(n=>n.text==='Pressure log'),image=node.picture.resourceId;
      const cache=diagram.drawing.find(v=>v.diagramModelId===node.picture.drawingId).fill;
      assert.equal(cache.resourceId,image);
      if(diagramMarkup){
        assert.equal(diagramMarkup.data.relationships.filter(r=>r.type.endsWith('/image')).length,0);
        const links=diagramMarkup.drawing.relationships.filter(r=>r.type.endsWith('/image'));
        assert.equal(links.length,1);assert.equal(links[0].resolvedTarget,image);assert.equal(links[0].id,cache.relationshipId);
      }
      return {image,role:node.id,owner:flow.parts.drawing,id:cache.relationshipId,dataImages:0,...flow};
    }
    if(code==='P106')return {flow,hierarchy:inspect(at('257','31').diagram)};
    const order=slides.map(s=>s.id);
    assert.equal(new Set(slides.map(s=>s.partPath)).size,160);
    return {slideCount:order.length,first:order.slice(0,4),last:order.at(-1),order:sha256(Buffer.from(JSON.stringify(order))),
      source:slides[0].partPath,sections:sections.map(s=>[s.name,s.slideIds.length]),flow};
  }
  if(code==='P047'){
    const item=at('258','8');
    return {rotation:item.rotation,bounds:item.bounds,children:item.children.map(o=>[o.id,o.text,o.bounds])};
  }
  if(code==='P094')return {bounds:at('258','6').bounds,peer:at('257','6').bounds,pair:at('258','6').name,
    transition:slides.find(s=>s.id==='258').transition,sound:slides.find(s=>s.id==='256').transition.sound};
  assert.fail('unexpected handoff sample');
}

export async function checkHandoffUiStages(c){
  const {host,tree,savedChecklistSamples,call,activeDocument,openOffice,reopenSavedOffice,resize,ui,evaluate,
    hit,until,project,saveDocument,waitForForm,valueOf,passed}=c;
  assert.ok(fixtures[code]&&['inplace','saveAs'].includes(mode),'select one native fixture and save mode');
  const standard=join(resolve(process.env.MOKREW_HANDOFF_UI_REFERENCE),code);
  const output=join(savedChecklistSamples,code,mode);
  mkdirSync(output,{recursive:true});
  const reference=JSON.parse(readFileSync(join(standard,'report.json'),'utf8'));
  const fingerprint=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  assert.equal(reference.tree,fingerprint,'regenerate the independent controls on the current build');
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const external=process.env.MOKREW_HANDOFF_EXTERNAL_SOURCE;
  const fixturePath=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx',fixtures[code]);
  const prepared=(shapeCases[code]||referenceCases[code])&&reference.preparation;
  const source=external||(linkedCases[code]||prepared?join(standard,'input.pptx'):fixturePath);
  let name=basename(fixtures[code]);
  if(linkedCases[code]||prepared){
    const owner=readFileSync(fixturePath);
    assert.equal(sha256(owner),reference.original);assert.deepEqual(readFileSync(join(project,name)),owner);
    const contents=prepared?readFileSync(join(standard,'input.pptx')):linkedPictureFixture(owner);
    assert.equal(sha256(contents),reference.source);assert.notEqual(reference.source,reference.original);
    assert.notEqual(resolve(project,name),resolve(fixturePath));
    writeFileSync(join(project,name),contents);
  }
  if(external){
    if (code==='P130'||code==='P131') {
      assert(!reference.verify && !prepared);
      assert.deepEqual(reference.stages.map(stage=>stage.step),['A','B','C']);
      assert.notEqual(resolve(project,name),resolve(fixturePath));
      assert.deepEqual(readFileSync(join(project,name)),readFileSync(fixturePath));
    } else {
      assert(['P047','P054','P061','P094'].includes(code));
      if(code==='P061'){
        assert.equal(reference.code,code);assert.equal(reference.fixture,fixtures[code]);
        assert.match(reference.rename,/^(WM|MW)-061-A[12]$/u);
        assert.notEqual(resolve(project,name),resolve(fixturePath));
        assert.deepEqual(readFileSync(join(project,name)),readFileSync(fixturePath));
        if(reference.step==='A')assert.equal(sha256(readFileSync(fixturePath)),reference.source);
      }
      if(code==='P047'){
        assert.notEqual(resolve(project,name),resolve(fixturePath));
        assert.deepEqual(readFileSync(join(project,name)),readFileSync(fixturePath));
        assert.equal(reference.code,code);
        assert.equal(reference.fixture,fixtures[code]);
        if(!reference.verify){
          const [target]=reference.stages;
          assert(['A','B','C'].includes(target.step));
          assert.equal(target.from,reference.source);
          const expected=clone(reference.baseline);
          assert.deepEqual(expected.children.map(child=>child[0]),target.step==='C'?['6','5']:['5','6']);
          if(target.step==='A'){
            assert.equal(reference.source,sha256(readFileSync(fixturePath)));
            assert.equal(expected.rotation,0);
            expected.rotation=27;
          }else if(target.step==='B')expected.children.reverse();
          else expected.bounds.x+=12*12700;
          assert.deepEqual(target.observed,expected);
        }
      }
      if(code==='P054'){
        assert.match(reference.heading,/^(WM|MW) P054 (Inplace|Save)$/u);
        assert.notEqual(resolve(project,name),resolve(fixturePath));
        assert.deepEqual(readFileSync(join(project,name)),readFileSync(fixturePath));
      }
      assert.equal(reference.stages.length,reference.verify?0:1);
    }
    const contents=readFileSync(external);
    assert.equal(sha256(contents),reference.source);
    assert.notEqual(resolve(external),resolve(project,name));
    writeFileSync(join(project,name),contents);
  }
  const read=()=>readFileSync(join(project,name));
  const input=read();
  assert.equal(reference.source,sha256(input));
  assert.equal(reference.source,sha256(readFileSync(source)));
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const deck=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.presentation;
  const resource=async resource=>{
    const {id,revision}=await status();
    return Buffer.from((await host.runtime.dispatch('document.resource',{id,revision,resource})).base64,'base64');
  };
  const observed=async(data,readResource=resource,cold)=>{
    let cells;
    if(code==='P078'&&readResource===resource){
      cells={};
      const {id,revision}=await status();
      for(const ref of ['A5','B5','A6','B6','A4']){
        try{
          const selector={scope:'chart',slideId:'257',shapeId:'6',address:"'Review Data'!"+ref};
          const {content,document}=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector});
          assert.equal(document.revision,revision);assert.equal(document.readSource,'live');
          cells[ref]=content.pptx.chart.sourceCell;
          assert.equal(cells[ref].reference,ref);assert.equal(cells[ref].sheet,'Review Data');
        }catch(error){assert.match(error.message,/图表源单元格不存在或无法访问/u)}
      }
      assert.equal(cells.A4.value,'Batch 33');
    }
    const result=clone(describe(data,cells));
    if(code==='P092'){
      const selector={scope:'layout',page:2,shapeId:'5',width:960};
      let layout;
      if(cold)layout=cold.preview({view:'pptx-agent-ast',selector}).pptx;
      else{
        const {id,revision}=await status();
        const projected=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector});
        assert.equal(projected.document.revision,revision);assert.equal(projected.document.readSource,'live');
        layout=projected.content.pptx;
      }
      const box=layout.boxes.items[0];
      result[0].layout={scale:box.scale,lines:box.lines.length};
    }
    if(code==='P104'){
      const selector={scope:'timing',slideId:'256',detail:true};
      let timing;
      if(cold){
        const {readPptxAgentView}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js')));
        timing=readPptxAgentView(cold.ast(),selector).pptx;
      }else{
        const {id,revision}=await status();
        const projected=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector});
        assert.equal(projected.document.revision,revision);assert.equal(projected.document.readSource,'live');
        timing=projected.content.pptx;
      }
      result.plan=clone(timing.schedule.items.map(e=>[e.animationId,e.branch,e.paragraph,e.start,e.end]));
    }
    if(code==='P111')result.sha=sha256(await readResource(result.image));
    if(code==='P070'){
      const replacement=data.slides[1].elements.find(s=>s.id==='6').resourceId;
      result.original=sha256(await readResource(result.references[0]));
      result.replacement=sha256(await readResource(replacement));
      assert.equal(sha256(await readResource(result.references[1])),result.references[1]===result.references[0]?result.original:result.replacement);
    }
    return result;
  };
  const matches=async expected=>assert.deepEqual(await observed(await deck()),expected);
  const visible=selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),selector);
  const frame=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const fresh=async(selector=canvas)=>{
    const r=await status();
    await until(()=>evaluate(ui(selector)+'?.dataset.documentRevision==='+JSON.stringify(String(r.revision))),'current slide revision '+r.revision);
    await frame();
    return r;
  };
  const click=selector=>hit(selector,selector);
  const choose=label=>click('[role=menuitem][aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const tab=label=>click(ribbon+' [role=tab][aria-label='+JSON.stringify(label)+']');
  const tool=label=>click(ribbon+' button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  const go=async id=>{
    const row='.office-nav [data-slide-id='+JSON.stringify(id)+'][data-slide-number]';
    await click(row);await visible(row+'[aria-current=page]');
    const target=canvas+'[data-slide-id='+JSON.stringify(id)+']';
    await visible(target);await fresh(external&&['P047','P061'].includes(code)?target:canvas);
  };
  const form=async(label,text)=>{
    const input=field+(label?' [aria-label='+JSON.stringify(label)+']':' input');
    await visible(input);await evaluate(ui(input)+'.focus();'+ui(input)+'.select()');
    await call('Input.insertText',{text});await evaluate(ui(field)+'.requestSubmit()');await waitForForm();
  };
  const key=async(key,code)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
  };
  const size=async(property,text)=>{
    const input='.office-properties:not([hidden]) [data-slide-number-field="'+property+'"] input';
    if(!await evaluate('Boolean('+ui(input)+')')){await tab('视图');await tool('属性窗格')}
    await visible(input);await evaluate(ui(input)+'.focus();'+ui(input)+'.select()');
    await call('Input.insertText',{text:String(text)});await key('Enter',13);
  };
  const perform=async(i,checkpoint)=>{
    if(referenceCases[code]){
      const {editReferences}=await import('./pptx-handoff-references-ui.mjs');
      return editReferences(c,code,i,reference.stages[i].observed,
        {deck,canvas,field,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose,resource});
    }
    if(basicCases[code])return editBasic(c,code,i,reference.stages[i].observed,{canvas,field,go,tab,tool,click,visible,key});
    if(shapeCases[code]){
      const edit=['P051','P071','P072','P073','P081','P082','P113','P114','P118','P125'].includes(code)
        ? (await import('./pptx-handoff-content-ui.mjs')).editContent
        : (await import('./pptx-handoff-shapes-ui.mjs')).editShapes;
      return edit(c,code,i,reference.stages[i].observed,
        {deck,canvas,field,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose,resource});
    }
    if(gridCases[code])return editGrid(c,code,i,reference.stages[i].observed,{canvas,ribbon,click,go,tool,tab,size,visible,frame,key});
    if(textCases[code])return editText(c,code,i,reference.stages[i].observed,
      {deck,canvas,field,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose});
    if(smartCases[code])return editSmart(c,code,i,{deck,canvas,field,go,click,tool,tab,visible,form});
    if(mediaCases[code]||linkedCases[code])return editMedia(c,linkedCases[code]?'P083':code,i,reference.stages[i].observed,
      {deck,canvas,field,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose,resource});
    if(pageCases[code]||designCases[code]||importCases[code])return editPage(c,code,i,reference.stages[i].observed,
      {deck,canvas,field,ribbon,checkpoint,go,click,tool,tab,visible,frame,key,form,size,choose,resource});
    if(code==='P104'){
      await go('256');
      const shape=canvas+' [data-slide-shape="7"]';
      const select=async id=>{
        const row='.office-properties:not([hidden]) [data-slide-animation="'+id+'"]';
        if(!await evaluate('Boolean('+ui(row)+')'))await tool('动画窗格');
        await click(row+' button[data-animation-control="select"]');
        return row;
      };
      if(i===1){
        await tab('动画');
        const id=(await deck()).slides[0].animations[1].id;
        const row=await select(id);
        await valueOf(row+' select[aria-label="开始"]','afterPrevious');
        return;
      }
      if(!i)for(const n of [0,1]){
        await click(shape);await tab('动画');await tool('添加动画');
        await visible(field+' [aria-label="效果"]');
        await valueOf(field+' [aria-label="效果"]','appear');
        await valueOf(field+' [aria-label="开始"]','onClick');
        await valueOf(field+' [aria-label="延迟（毫秒）"]',String(100+50*n));
        await form('持续（毫秒）','600');
        const added=await checkpoint();
        assert.equal(added.steps.length,n+1);
        await select(added.steps[n][0]);await tool('文本属性');
        await visible(field+' [aria-label="文字构建"]');
        await valueOf(field+' [aria-label="文字构建"]','p');
        await valueOf(field+' [aria-label="起始段落（从 1 开始）"]',String(n+1));
        await form('结束段落（含）',String(n+1));
        const configured=await checkpoint();
        assert.deepEqual(configured.steps[n].slice(1),[n,n,'onClick',100+50*n]);
      }
      await tab('开始');
      await evaluate(ui(shape)+'.focus({preventScroll:true})');await key('F2',113);
      const editor=shape+' [data-slide-inline-editor]';await visible(editor);
      await replaceSlideTextInput(c,editor,reference.stages[i].observed.value.join('\n'));
      return;
    }
    if(code==='P065'){
      await go('256');
      const ids=(await deck()).slides[0].elements.map(v=>v.id);
      if(i===1){
        await click(canvas+' [data-slide-shape="'+ids[9]+'"]');await tab('绘图工具');
        await tool('单击跳转到幻灯片');await visible(field+' select');await valueOf(field+' select','257');
        await evaluate(ui(field)+'.requestSubmit()');await waitForForm();
        return;
      }
      await click('.slide-status-tools button[aria-label="适应整页"]');await frame();
      const g=gestures(c),members=i?ids.slice(8):['4','5','8'];
      for(const [index,id] of members.entries())await g.pick(1,id,index?8:0);
      await g.selection(1,members);
      const original=await g.point(1,members[0]),size=(await deck()).slideSize;
      const box=await g.box(canvas);
      const destination={x:original.x+150000*box.width/size.width,y:original.y+210000*box.height/size.height};
      await g.mouse('mousePressed',original);await g.mouse('mouseMoved',destination,3);
      await until(async()=>(await g.ghostRects(1)).length===members.length,'copy drag with snapping disabled');
      await g.mouse('mouseReleased',destination,3);
      return;
    }
    if(code==='P084'){
      await go('256');await click(canvas+' [data-slide-shape="'+(i===1?'6':'5')+'"]');
      if(i===1){await size('x',reference.stages[i].observed.bounds.x/12700);return}
      await tab('图片工具');await tool('图片边框');
      await visible(field+' [aria-label="边框颜色"]');
      await valueOf(field+' [aria-label="边框颜色"]','#954621');
      await form('边框宽度（pt）',i?'4':'3');
      return;
    }
    if(code==='P096'){
      await go(i===1?'257':'256');
      const address=i===1?'0.0.2':'0.0.1';
      const slot=canvas+' [data-slide-text-object="slide:4"] math [data-word-math-slot="'+address+'"]';
      await visible(slot);await evaluate(ui(slot)+'.focus()');await key('Enter',13);
      const input=field+' [aria-label="公式项内容"]';
      await visible(input);assert.equal(await evaluate(ui(input)+'.value'),['4','t','19'][i]);
      await form('公式项内容',['19','t^3','21'][i]);
      return;
    }
    if(code==='P078'){
      await go('257');await click(canvas+' [data-slide-shape="6"]');await tab('图表工具');
      const menu='.office-chart-source-menu';
      if(i===2){
        await tool('编辑图表数据');
        const grid='.office-slide-chart-editor',input=grid+' [data-source-address="Review Data!B5"]';
        await visible(input);assert.equal(await evaluate(ui(input)+'.value'),'48');
        await evaluate(ui(input)+'.focus();'+ui(input)+'.select()');await call('Input.insertText',{text:'49'});
        await click(grid+' button[type=submit]');await waitForForm();
      }else{
        await tool('选择数据');await visible(menu);
        if(!i){
          await click(menu+' details > summary');
          await valueOf(menu+' textarea[aria-label="新数据行"]','Batch 34\t48\nBatch 35');
          await click(menu+' button[aria-label="追加数据行"]:not(:disabled)');
        }else{
          const [categories,values]=reference.stages[i].observed.range;
          for(const [label,value] of [['分类区域',categories],['数值区域',values]]){
            const input=menu+' input[aria-label="'+label+'"]';
            await valueOf(input,value);await evaluate(ui(input)+'.dispatchEvent(new Event("input",{bubbles:true}))');
          }
          await click(menu+' button[aria-label="应用数值区域"]:not(:disabled)');
        }
      }
      return;
    }
    if(code==='P070'||code==='P111'&&i===1){
      await go('256');
      await click(canvas+' [data-slide-shape="'+(code==='P111'?'31':i===1?'6':'5')+'"]');await tab(code==='P111'?'图示设计':'图片工具');
      if(i===1){
        let bytes;
        if(code==='P111'){
          const donor=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx',fixtures.P070);
          const session=createPptxDocumentSession(donor,readFileSync(donor));
          try{
            const image=session.ast().presentation.slides[1].elements.find(s=>s.id==='6');
            bytes=Buffer.from(session.readPreviewResource(image.resourceId).bytes);
          }finally{session.close()}
          assert.equal(sha256(bytes),reference.stages[i].observed.sha);
        }else{
          const image=(await deck()).slides[1].elements.find(s=>s.id==='6');
          bytes=await resource(image.resourceId);assert.equal(sha256(bytes),reference.baseline.replacement);
        }
        const path=join(project,'handoff-picture.png');writeFileSync(path,bytes,{flag:'wx'});
        await tool(code==='P111'?'更换图示图片':'替换图片');await until(()=>evaluate('Boolean('+c.pickerAddress+')'),'PNG picker');
        await evaluate('(()=>{const a='+c.pickerAddress+';a.value='+JSON.stringify(project)+';a.form.requestSubmit()})()');
        await c.waitForFolder(project);
        const row=c.pickerRow(path);
        await until(()=>evaluate('Boolean('+row+')'),'replacement picture in project');
        await evaluate(row+'.click();'+c.pickerButton('确认')+'.click()');
        await until(()=>evaluate('!'+c.pathPicker),'picker closed');
      }else{
        await tool('裁剪');await visible(field+' [aria-label="左 (%)"]');
        const crop=reference.stages[i].observed.crop;
        for(const [key,label] of Object.entries({left:'左',top:'上',right:'右',bottom:'下'})){
          await valueOf(field+' [aria-label="'+label+' (%)"]',String(crop[key]));
        }
        await evaluate(ui(field)+'.requestSubmit()');await waitForForm();
      }
      return;
    }
    if(isThread){
      await go('257');
      if(i===1){await click(canvas+' [data-slide-shape="2"]');await size('x',61);return}
      await tab('审阅');
      const pane='.office-properties:not([hidden])',card=pane+' [data-slide-comment="257:modern:'+reference.baseline.id+'"]';
      if(!await evaluate('Boolean('+ui(card)+')'))await tool('批注窗格');
      await click(card+' button[aria-label="更多批注操作"]');await choose('回复批注');
      const area=field+' textarea[aria-label="批注内容"]';
      await visible(area);await evaluate(ui(area)+'.focus()');
      await call('Input.insertText',{text:'Follow up '+(i?2:1)});
      await click(field+' button[type=submit]');await waitForForm();
      return;
    }
    if(code==='P101'){
      await go('256');await click(canvas+' [data-slide-shape="'+(i===1?'91':'90')+'"]');
      if(i===1){await tab('音频工具');await valueOf(ribbon+' select[aria-label="开始方式"]','auto')}
      else await size('width',reference.stages[i].observed.bounds.width/12700);
      return;
    }
    if(code==='P124'){
      await go('257');await click(canvas+' [data-slide-shape="5"]');await tab('图表工具');
      if(i===1){
        await tool('主轴范围');await visible(field+' [aria-label="最大值"]');
        await valueOf(field+' [aria-label="最大值"]','90');await form('主要单位','15');
      }else{
        await tool('编辑图表数据');
        const grid='.office-slide-chart-editor',input=grid+' input[data-chart-row="1"][data-chart-column="0"]';
        await visible(grid+' select');assert.equal(await evaluate(ui(grid+' select')+'.value'),'1');
        await visible(input);assert.equal(await evaluate(ui(input)+'.value'),i?'44':'42');
        await evaluate(ui(input)+'.focus();'+ui(input)+'.select()');await call('Input.insertText',{text:i?'46':'44'});
        await click(grid+' button[type=submit]');await waitForForm();
      }
      return;
    }
    if(code==='P115'||code==='P106'||code==='P111'){
      if(code==='P115'&&i!==1){
        if(i===2){await go('415');await tab('开始');await tool('下移');return}
        await go('415');
        const thumb=id=>'.office-nav [data-slide-number][data-slide-id="'+id+'"]';
        const src=thumb('415'),dest=thumb('256');
        await evaluate(ui(src)+'.scrollIntoView({block:"center"})');await frame();
        const start=await c.mousePoint(src);
        const mouse=(type,point)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
        const drag=(type,point,data)=>call('Input.dispatchDragEvent',{type,...point,data});
        await call('Input.setInterceptDrags',{enabled:true});
        let at=start,data,dropped=false;
        try{
          await mouse('mousePressed',start);
          const [native]=await Promise.all([c.cdpEvent('Input.dragIntercepted'),mouse('mouseMoved',{x:start.x+13,y:start.y+8})]);
          data=native.data;
          assert.ok(data.items.some(p=>p.mimeType==='application/x-mokrew-pptx-slide'&&p.data));
          await evaluate(ui(dest)+'.scrollIntoView({block:"center"})');await frame();
          at=await evaluate('(()=>{const r='+ui(dest)+'.getBoundingClientRect();return {x:r.x+r.width/2,y:r.bottom-5}})()');
          await drag('dragEnter',at,data);await drag('dragOver',at,data);await visible('[data-slide-drop]');
          await drag('dragOver',at,data);await drag('drop',at,data);dropped=true;
        }finally{
          if(data&&!dropped)await drag('dragCancel',at,data).catch(()=>{});
          await mouse('mouseReleased',at);await call('Input.setInterceptDrags',{enabled:false});
        }
        return;
      }
      const insert=code==='P106'&&i===1,id=insert?'257':'256';
      await go(id);
      const data=(await deck()).slides.find(s=>s.id===id).elements.find(v=>v.id==='31').diagram;
      const label=code==='P111'?(i?'Compare readings':'Compare sensors'):insert?'Intake':i===2?'Gate recheck':'Gate review';
      const node=data.nodes.find(n=>n.text===label);
      assert.ok(node,'expected native node before edit');
      const marker=canvas+' button[data-slide-diagram-node='+JSON.stringify(node.id)+']';
      await click(marker);await visible(marker+'[aria-pressed=true]');
      await tab('图示设计');
      if(insert){
        await tool('图示文本窗格');
        const pane='.office-properties:not([hidden]) .office-slide-diagram-pane';
        await click(pane+' button[aria-label="插入节点"]:not(:disabled)');
        await visible(field+' select[aria-label="位置"]');
        await valueOf(field+' select[aria-label="位置"]','after');
        await form('节点文字','Backup intake');
        return;
      }
      await tool('编辑图示文字');
      await visible(field+' [aria-label="节点"]');
      await valueOf(field+' [aria-label="节点"]',node.id);
      await form('文字',code==='P111'?(i?'Compare gauges':'Compare readings'):i===2?'Gate signed off':'Gate recheck');
      return;
    }
    if(code==='P123'){
      await go('256');
      if(i===1){
        const item=canvas+' [data-slide-shape="2"]',editor=item+' [data-slide-inline-editor]';
        await evaluate(ui(item)+'.focus({preventScroll:true})');await key('F2',113);await visible(editor);
        await replaceSlideTextInput(c,editor,'Harbor source and recorded caption timing');
      }else{
        await tab('切换');
        await valueOf(ribbon+' input[aria-label="间隔 (秒)"]',i?'6.4':'5.1');
      }
      return;
    }
    if(code==='P054'){
      if(i!==1){
        await tab('放映');await tool('编辑放映方案');await choose('Short briefing');
        await form('页号（逗号分隔）',i?'4, 5, 1':'4, 1, 5');
      }else{
        await go('257');
        const item=canvas+' [data-slide-shape="2"]',editor=item+' [data-slide-inline-editor]';
        await evaluate(ui(item)+'.focus({preventScroll:true})');await key('F2',113);await visible(editor);
        await replaceSlideTextInput(c,editor,external?reference.heading:'Separate section review');
      }
      return;
    }
    if(code==='P061'){
      await go(i===1?'259':'258');await tab('开始');
      if(i===1)await tool('上移');
      else if(external&&i===2){await tool('管理分节');await choose('分节上移')}
      else{await tool('管理分节');await choose('重命名分节');await form(null,external?reference.rename:i?'Gauge handover':'Gauge review')}
      return;
    }
    if(code==='P063'){
      await go('256');
      if(i===1){
        await tab('视图');await tool('幻灯片母版');
        const row='.office-master-nav [data-master-part='+JSON.stringify((await deck()).masters[1].partPath)+']';
        await click(row);await visible(row+'[aria-current=page]');await frame();
        await tool('母版字体方案');await form('标题西文字体','Georgia');
        await tool('关闭母版视图');
      }else{
        await tab('开始');await tool('版式');
        await click('.office-slide-layout-picker [data-layout-part="ppt/slideLayouts/slideLayout'+(i?2:1)+'.xml"]');
      }
      return;
    }
    await go('258');
    if(code==='P094'&&i===1){
      await tab('切换');await valueOf(ribbon+' input[aria-label="切换时长 (秒)"]','1.8');
      return;
    }
    const id=code==='P094'?'6':i===1?'5':'8';
    await tab('视图');
    const pane='.office-slide-selection-list';
    if(!await evaluate('Boolean('+ui(pane)+')'))await tool('选择窗格');
    const row=id=>pane+' [data-slide-object="'+id+'"]';
    if(id==='5'&&!await evaluate(ui(row(id))+'?.getClientRects().length'))await click(row('8')+' .office-slide-object-disclosure');
    await click(row(id)+' .office-nav-item');await frame();
    if(code==='P047'&&i===1){
      await click(ribbon+' [data-office-tab="shape"]');await tool('图层顺序');await choose('上移一层');return;
    }
    if(external&&code==='P047'&&i===2){await size('x',reference.stages[0].observed.bounds.x/12700);return}
    if(external&&code==='P094'&&i===2){await size('y',167.75);return}
    const property=code==='P094'?'x':'rotation';
    await size(property,code==='P094'?(i?88.5:83.5):(i?43:27));
  };
  const save=async next=>{
    if(mode==='inplace'){await saveDocument();return}
    const picker='dialog.path-picker[open]',input=picker+' .path-picker-details input[type=text]';
    await click(ribbon+' .office-file-menu');await choose('另存为');await visible(input);
    await valueOf(input,next);await click(picker+' .path-picker-accept:not(:disabled)');
    await visible(title(next));
    await until(async()=>!(await status()).dirty,'new path committed');
    name=next;
  };
  const report={code,mode,tree:fingerprint,fixture:fixtures[code],source:reference.source,stages:[]};
  const sectionsProbe=external&&code==='P061';
  const inspectSections=async(label,expected,collapse=false)=>{
    const nav='.office-nav button[data-slide-section]';
    const current=await status();
    const readRows=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(nav)+'),h=>({id:h.dataset.slideSection,name:h.ariaLabel,count:Number(h.querySelector(".office-section-count").textContent),expanded:h.ariaExpanded==="true",hidden:h.nextElementSibling.hidden,slides:Array.from(h.nextElementSibling.querySelectorAll("[data-slide-number][data-slide-id]"),r=>[r.dataset.slideId,Number(r.dataset.slideNumber),!!r.getClientRects().length])}))');
    const check=async(folded=-1)=>{
      const actual=await readRows();
      const wanted=expected.sections.map(({id,name,slideIds},i)=>({id,name,count:slideIds.length,expanded:i!==folded,hidden:i===folded,
        slides:slideIds.map(slide=>[slide,expected.order.indexOf(slide)+1,i!==folded])}));
      assert.deepEqual(actual,wanted);
      return actual;
    };
    await frame();
    const stage={label,mode:current.mode,state:state(current),rows:await check()};
    (report.navigation??=[]).push(stage);
    await c.shot('handoff-P061-'+label);
    if(collapse){
      const index=expected.sections.findIndex(s=>s.slideIds.includes('258'));
      const header=nav+'[data-slide-section='+JSON.stringify(expected.sections[index].id)+']';
      await click(header);await frame();
      stage.collapsed=await check(index);
      await c.shot('handoff-P061-'+label+'-folded');
      await click(header);await frame();
      stage.expanded=await check();
      await matches(expected);
      assert.deepEqual(state(await status()),stage.state);
      await c.shot('handoff-P061-'+label+'-expanded');
    }
  };
  const groupProbe=external&&code==='P047'&&process.env.MOKREW_PPTX_GROUP_PROBE==='1';
  const captureGroup=async(label,id='258')=>{
    if(groupProbe){
      const surface=canvas+'[data-slide-id='+JSON.stringify(id)+']';
      const current=await fresh(surface);
      const view=await evaluate(`(()=>{
        const surface=${ui(surface)};
        const box=e=>{const {x,y,width,height}=e.getBoundingClientRect();return {x,y,width,height}};
        const items=[...surface.querySelectorAll('[data-slide-text-object]')].map(node=>{
          const css=getComputedStyle(node),rect=box(node);
          return {key:node.dataset.slideTextObject,rect,visibility:css.visibility,opacity:css.opacity,
            text:node.innerText,rendered:node.checkVisibility({checkOpacity:true,checkVisibilityCSS:true})};
        });
        return {page:surface.dataset.documentPage,id:surface.dataset.slideId,rect:box(surface),items};
      })()`);
      assert.equal(view.id,id);
      (report.frames??=[]).push({label,state:state(current),view});
    }
    await c.shot(label);
  };
  if(linkedCases[code])report.original=reference.original;
  const verifyDonor=()=>{
    if(!report.import)return;
    assert.equal(sha256(readFileSync(join(project,'donor.pptx'))),report.import.copied);
    assert.equal(sha256(readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx',report.import.donor))),report.import.original);
  };
  if(importCases[code]){
    report.import=JSON.parse(readFileSync(join(standard,'donor.json'),'utf8'));
    writeFileSync(join(project,'donor.pptx'),readFileSync(join(standard,'donor.pptx')),{flag:'wx'});
    verifyDonor();
  }
  const checkShowRoute=async (route,label)=>{
    const show='.office-slideshow[open]',stage=show+' .office-slideshow-stage';
    const picker=show+' select[aria-label="跳转幻灯片"]';
    await go('257');
    if(await evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')')){
      await click('.document-mode[aria-label="编辑"]');
      await visible('.document-mode[aria-label="只读"]');
    }
    const playback=[];
    for(const [title,ids] of [['range',['257','259']],['Short briefing',route]]){
      await tab('放映');
      if(title==='range')await tool('从头放映');
      else {await tool('放映指定方案');await choose(title)}
      const seen=[];
      for(const id of ids){
        if(seen.length)await click(show+' button[aria-label="下一页"]');
        await until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(id)),'P054 show page '+id);
        const pages=await evaluate('Array.from('+ui(picker)+'.options,o=>Number(o.text.split(" · ")[0]))');
        assert.deepEqual(pages,ids.map(s=>Number(s)-255));
        await frame();
        await c.shot('p054-'+label+'-'+(title==='range'?'range':'custom')+'-'+id);
        seen.push(id);
      }
      await click(show+' button[aria-label="关闭"]');
      await until(()=>evaluate('!'+ui(show)),'P054 exit');
      await frame();
      const returned=await evaluate(ui(canvas)+'.dataset.slideId');
      assert.equal(returned,'257');
      playback.push({title,seen,returned});
    }
    return playback;
  };
  const persist=()=>writeFileSync(join(output,'desktop.json'),JSON.stringify(report,null,2)+'\n');
  await resize(1620,970);await openOffice(name,canvas);
  let previous=reference.baseline;
  try{
    if(external&&reference.verify){
      await matches(previous);
      const initial=await status();
      assert.equal(initial.dirty,false);
      if(groupProbe)for(const id of ['256','257']){
        await go(id);await captureGroup('handoff-P047-other-'+id,id);
      }
      await go('258');
      if(sectionsProbe){assert.equal(initial.mode,'read');await inspectSections('s3',previous,true)}
      else await captureGroup('handoff-'+code+'-s3');
      await reopenSavedOffice(name,canvas);
      const reopened=await status();
      assert.notEqual(reopened.id,initial.id);
      assert.equal(reopened.dirty,false);
      if(sectionsProbe){
        assert.equal(reopened.mode,'read');
        await go('258');await inspectSections('s3-reopened',previous,true);
      }
      if(code==='P047'){
        assert.equal(initial.mode,'read');
        assert.equal(reopened.mode,'read');
        await go('258');
        await captureGroup('handoff-P047-s3-reopened');
      }
      await matches(previous);
      assert.equal(sha256(read()),reference.source);
      assert.equal(sha256(readFileSync(source)),reference.source);
      verifyDonor();
      if(code==='P054'){
        report.playback=await checkShowRoute(previous.route,'verify');
        await matches(previous);assert.equal(sha256(read()),reference.source);
        assert.equal((await status()).dirty,false);
      }
      report.verification={initial:state(initial),reopened:state(reopened),observed:previous};
      persist();
      passed(code+' '+mode+' S3 cold read and reopen');
      return;
    }
    for(const [index,control] of reference.stages.entries()){
      const i=external?'ABC'.indexOf(control.step):index;
      assert.equal(control.step,'ABC'[i]);
      const target=clone(control);
      const step=target.step;
      const prior=read(),original=join(project,name);
      const record={step,prior:sha256(prior),kind:target.kind};report.stages.push(record);
      const edge=async (state,n)=>{
        if(sectionsProbe){
          if(state==='reopened')await go('258');
          await inspectSections(step+'-'+state,state==='undo'?previous:target.observed,state==='reopened');
        }
        if(external&&code==='P047'){
          if(state==='reopened')await go('258');
          await fresh(canvas+'[data-slide-id="258"]');
          await captureGroup('handoff-P047-'+step+'-'+state);
        }
        if(!code.startsWith('P091'))return;
        (record.edge??={})[state]=await inspectGridEdge(c,canvas,code,n);
      };
      await matches(previous);
      await click('.document-mode[aria-label="编辑"]');await visible('.document-mode[aria-label="只读"]');
      const start=await fresh();record.start=state(start);
      if(sectionsProbe)await inspectSections(step+'-before',previous,true);
      if(groupProbe){
        await go('258');
        await captureGroup('handoff-P047-'+step+'-before');
      }
      const moved=async revision=>{
        await until(async()=>(await status()).revision>revision,'new document revision after '+step);
        return fresh();
      };
      const begin=Date.now();
      let latest=start;
      const checkpoints=[];
      await perform(i,async()=>{
        latest=await moved(latest.revision);
        const value=await observed(await deck());
        checkpoints.push({state:state(latest),value});
        return value;
      });
      if(code==='P104'&&!i)assert.equal(checkpoints.length,4);
      let live=await moved(latest.revision);
      if(isThread){
        const replies=target.observed.replies;
        for(const [j,reply] of previous.replies.entries()){
          assert.equal(replies[j][2],reply[2]);replies[j]=reply;
        }
        if(i!==1){
          const [author,time,text]=(await observed(await deck())).replies.at(-1);
          assert.equal(author,'mokrew');assert.equal(text,replies.at(-1)[2]);
          record.replyWindow=[begin,Date.now()];
          assert.ok(Date.parse(time)>=begin&&Date.parse(time)<=record.replyWindow[1]);
          replies[replies.length-1]=[author,time,text];
        }
      }
      const widthOnly=code==='P101'&&i!==1?{...previous,bounds:{...previous.bounds,width:target.observed.bounds.width}}:null;
      if(widthOnly){
        record.widthOnly=state(live);await matches(widthOnly);
        await size('height',target.observed.bounds.height/12700);live=await moved(live.revision);
      }
      record.live=state(live);assert.ok(live.dirty);await matches(target.observed);
      await edge('live',i+1);
      if(code==='P115'){
        await go('256');
        record.liveLabel=await confirmFlow(target.observed,i);
      }
      const history=label=>click('.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
      await history('撤销');let undone=await moved(live.revision);
      if(checkpoints.length){
        record.checkpoints=checkpoints;
        for(const item of checkpoints.slice().reverse()){
          item.undo=state(undone);await matches(item.value);
          await history('撤销');undone=await moved(undone.revision);
        }
      }
      if(widthOnly){
        record.undoHeight=state(undone);await matches(widthOnly);
        await history('撤销');undone=await moved(undone.revision);
      }
      record.undo=state(undone);await matches(previous);
      await edge('undo',i);
      assert.equal(undone.cursor,start.cursor);
      await history('重做');let redone=await moved(undone.revision);
      for(const item of checkpoints){
        item.redo=state(redone);await matches(item.value);
        await history('重做');redone=await moved(redone.revision);
      }
      if(widthOnly){
        record.redoWidth=state(redone);await matches(widthOnly);
        await history('重做');redone=await moved(redone.revision);
      }
      record.redo=state(redone);await matches(target.observed);
      await edge('redo',i+1);
      assert.equal(redone.cursor,live.cursor);assert.equal(sha256(read()),record.prior);
      if(code==='P115'){await go('256');record.preSaveLabel=await confirmFlow(target.observed,i)}
      await save('handoff-'+code+'-'+step+'.pptx');
      const saved=await status();record.saved=state(saved);
      assert.equal(saved.path,join(project,name));assert.equal(saved.dirty,false);
      if(mode==='saveAs')assert.equal(sha256(readFileSync(original)),record.prior);
      const bytes=read();record.output=sha256(bytes);
      writeFileSync(join(output,step+'.pptx'),bytes);
      const standardBytes=readFileSync(join(standard,step+'.pptx'));
      assert.equal(sha256(standardBytes),target.to);
      record.parts=changedParts(prior,bytes);
      const comparison=equivalentHandoff(code,step,input,bytes,standardBytes,target.observed);
      record.referenceDelta=comparison.delta;
      if(comparison.delta.length)record.comparison=comparison;
      record.unchanged=Object.keys(unzipSync(prior)).filter(p=>!p.endsWith('/')&&!record.parts.includes(p)).length;
      assert.deepEqual(record.parts,target.parts);
      const cold=createPptxDocumentSession(saved.path,bytes);
      try{
        assert.deepEqual(await observed(cold.ast().presentation,path=>cold.readPreviewResource(path).bytes,cold),target.observed);
        assert.equal(cold.state().legacyFallbackCount,0);assert.equal(cold.undo(),false);
      }finally{cold.close()}
      await reopenSavedOffice(name,code==='P115'?canvas+'[data-document-page="1"]':canvas);
      const reopened=await status();record.reopened=state(reopened);
      assert.notEqual(reopened.id,start.id);assert.equal(reopened.dirty,false);
      await matches(target.observed);
      if(code==='P115')record.coldLabel=await confirmFlow(target.observed,i);
      if(code==='P054'&&external){
        assert.equal(record.output,target.to,'P054 desktop and Agent must save the same bytes');
        report.playback=await checkShowRoute(target.observed.route,step);
        await matches(target.observed);assert.equal(sha256(read()),record.output);
        assert.equal((await status()).dirty,false);
      }
      if(['P095','P098'].includes(code)&&i===2){
        const {verifyReferences}=await import('./pptx-handoff-references-ui.mjs');
        record.check=await verifyReferences(c,code,target.observed,{canvas,click,go,visible});
        const final=await status();
        assert.equal(final.dirty,false);assert.equal(final.version,reopened.version);
        assert.equal(sha256(read()),record.output);await matches(target.observed);
      }
      if(basicCases[code]&&i===2){
        record.check=await verifyBasic(c,code,target.observed,{canvas,field,go,tab,tool,click,visible,key,choose});
        const final=await status();
        assert.equal(final.dirty,false);assert.equal(final.version,reopened.version);
        assert.equal(sha256(read()),record.output);await matches(target.observed);
      }
      await edge('reopened',i+1);
      assert.equal(sha256(readFileSync(source)),reference.source);
      if(linkedCases[code])assert.equal(sha256(readFileSync(fixturePath)),reference.original);
      record.observed=target.observed;previous=target.observed;persist();
      passed(code+' '+mode+' '+step+' saved, restored and independently reopened');
    }
  }catch(error){
    report.error=String(error.message).slice(0,540);
    report.failure=await evaluate('({notice:document.querySelector("#notice")?.textContent,dialogs:[...document.querySelectorAll("dialog[open],.form-popover")].map(d=>d.innerText.slice(0,180)),active:document.activeElement?.outerHTML?.slice(0,210)})').catch(()=>null);
    persist();await c.shot('handoff-'+code+'-failed').catch(()=>{});
    throw error;
  }

  async function confirmFlow(expected,i){
    const diagram=canvas+' [data-slide-diagram="31"]';
    const label=expected.flow.labels[1];
    await until(()=>evaluate(ui(diagram)+'?.textContent.includes('+JSON.stringify(label)+')'),'first slide shows '+label);
    const result=await evaluate(ui(diagram)+'.textContent');
    assert.ok(!result.includes('Prior review')&&!result.includes(i?'Gate review':'Gate recheck'));
    return label;
  }
}
