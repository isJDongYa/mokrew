// Optional, separate measurements. Register this per child with --diagnostic.
// Instrument exact function bodies in memory. Each scope retains the original
// body, arguments, throw paths and return values. Never write to a build.
import { registerHooks } from 'node:module';
import { PerformanceObserver } from 'node:perf_hooks';
import ts from 'typescript';

// Observe GC only in diagnostic runs, never request a collection. A pause
// overlapping a slow operation is evidence of overlap, not exclusive cost.
const events=[];
const gc=new PerformanceObserver(list=>events.push(...list.getEntries()));
gc.observe({entryTypes:['gc']});
export async function collections(start,ms){
  await new Promise(resolve=>setImmediate(resolve));
  events.push(...gc.takeRecords());
  return events.splice(0).filter(e=>e.startTime<start+ms&&e.startTime+e.duration>start)
    .map(e=>({start:e.startTime,ms:e.duration,...e.detail}));
}

const pptx='growth.document.pptx/dist/engine/pptxRuntime/';
const probes=new Map([
  ['document/dist/native',['load','open','preflight','apply','project','serialize','saved','asset','compare']],
  ['document/dist/opc/opc/package',['readOoxmlArchive']],
  ['document/dist/drawing/drawing-frame',['childDrawingFrame','shapeDrawingFrame','convertDrawingPoint']],
  ['growth.tools/dist/toolkit',['prepare','compactResult']],
  ['growth.documents/dist/documents',['open','update','preview','command','save','previewPptx','keepBase']],
  ['growth.resources/dist/resources',['create','register']],
  ['storage/dist/index',['write']],
  ['document/dist/drawing/chartWorkbook',['parseChartWorkbookAst','writeChartWorkbook','readChartWorkbook','editChartWorkbookAst']],
  ['document/dist/opc/ooxml/packageModel',['discoverOoxmlDigitalSignatureParts','parseOoxmlPackageModel']],
  [pptx+'editor/changePlan',['planPptxEdit']],
  [pptx+'session',['preview','readPreviewResource','isolatedResource','preflight','projectionGuard']],
  [pptx+'parser/chartPivot',['resolvePivot']],
  [pptx+'ast/resourceBytes',['readPptxResourceBytes']],
  [pptx+'ast/agentView',['modelDrawings','slideSummary','shapeSummary','commentSummary','window','commentSelection',
    'auxiliaryMasterSelection','slideDesignSelection','richTextSelection','readPptxAgentView','selectPptxPage']],
  [pptx+'ast/comparison',['compareVersions','shapes','paragraphDiff','align','fingerprint','asset','timing']],
  [pptx+'ast/inspection',['inspectTextStyles','objectCapabilities']],
  [pptx+'ast/quality',['inspectPptxQuality']],
  [pptx+'ast/region',['inspectPptxRegion','visit']],
  [pptx+'ast/mathSelection',['selectPptxOfficeMath','projection']],
  [pptx+'render/pageInspection',['inspectPage']],
  [pptx+'render/pageRaster',['renderPage','picture','paint','visit','table','cellPaint']],
  [pptx+'render/textLayout',['paintText','flow','measure','finish']],
  [pptx+'render/pageFonts',['resolve','system']],
  [pptx+'render/mathLayout',['layoutMath','drawMath']],
  [pptx+'render/effectLayer',['effectLayer','compose']],
  [pptx+'presentation/pictureRaster',['decodePptxStaticPicture']],
  [pptx+'presentation/diagramText',['resolveDiagramDrawing']],
  [pptx+'presentation/diagramSplit',['makePptxDiagramSplitGroup']],
  [pptx+'presentation/drawingModel',['projectPptxDiagramDrawingMarkup','projectDiagramDrawing']],
  [pptx+'editor/presentationMutations',['setDiagram','setChartData','editChartOwner','setShapeTransform','applyPptxAstCommand']],
  [pptx+'editor/preflightIdentity',['pptxPreflightKey']],
  ['document/dist/drawing/office-chart',['paintOfficeChart','plotGridLine','plainLegend']],
  ['document/dist/drawing/slide-chart-scene',['chartTextBox','chartTextAtLayout']],
  ['document/dist/drawing/office-chart-presentation',['chartValueScales','paintChartDataLabels']],
  ['document/dist/drawing/pptx-table-style',['resolvePptxTable']],
  [pptx+'render/delivery',['deliveryReport']],
  [pptx+'editor/transaction',['applyPptxTransaction']],
  [pptx+'compiler/package',['compilePptxArchive','verifyPptxArchive']],
]);
if(process.env.MOKREW_RENDER_TRIAL){
  probes.set(pptx+'editor/transaction',['applyPptxTransaction','applyOne','checkTargetLocks','retainReviewAnchors']);
  probes.set(pptx+'editor/imageProperties',['editPptxAstImageProperties','updateImage']);
  probes.set(pptx+'editor/changePlan',['planPptxEdit','resources']);
  probes.set(pptx+'editor/diagramChangePlan',['diagramEditParts']);
  probes.set('document/dist/drawing/pptx-chart-rendering',['chartTicks','paintPptxChart','paintDataTable']);
  probes.set('document/dist/drawing/pptx-chart-families',['range','grid','paintPptxChartFamily']);
}
let buckets={};
const note=(name,ms=0,n=1)=>{
  const bucket=buckets[name]??={calls:0,ms:0};bucket.calls+=n;bucket.ms+=ms;
};
const handle=Symbol.for('mokrew.pptx.agent.test.probes');
globalThis[handle]={note,clock:()=>performance.now()};
export function take(){
  const current=buckets;buckets={};return current;
}
const hooks=registerHooks({load(url,context,next){
  const output=next(url,context);
  if(output.format!=='module'||!url.includes('/@mokrew/'))return output;
  const key=url.split('/@mokrew/').at(-1).replace(/\.js$/u,'');
  const names=probes.get(key);if(!names)return output;
  const source=typeof output.source==='string'?output.source:Buffer.from(output.source).toString();
  const file=ts.createSourceFile(key+'.js',source,ts.ScriptTarget.Latest,true,ts.ScriptKind.JS);
  const label=key.split('/').at(-1),edits=[];
  const insert=(at,code)=>edits.push({at,code});
  const timer=(at,end,name)=>{
    insert(at,'{const __agentStart=__agentProbe.clock();try{');
    insert(end,'}finally{__agentProbe.note("'+name+'",__agentProbe.clock()-__agentStart)}}');
  };
  const visit=node=>{
    if((ts.isMethodDeclaration(node)||ts.isFunctionDeclaration(node)||ts.isArrowFunction(node))
      &&node.body&&ts.isBlock(node.body)&&!node.asteriskToken){
      const name=(node.name??node.parent?.name)?.getText(file);
      // Cooperative opening first enumerates directory metadata with a
      // separate filter. Count physical validation, not both callbacks.
      if(label==='package'&&name==='filter'&&node.parameters[0]?.name.getText(file)==='info'&&
          node.body.getText(file).includes('canonicalParts.set(')){
        insert(node.body.getStart(file)+1,'__agentProbe.note("archive.entry");if(info.name==="xl/workbook.xml")__agentProbe.note("archive.workbook");if(info.name.includes(\'/media/\'))__agentProbe.note("archive.mediaBytes",0,info.originalSize);');
      }
      if(names.includes(name))timer(node.body.getStart(file)+1,node.body.end-1,label+'.'+name);
    }
    if(label==='toolkit'&&ts.isIfStatement(node)&&(node.expression.getText(file).includes('takePptxSelectionReply(result)')||node.expression.getText(file)==='builtIn')
        &&ts.isBlock(node.thenStatement)){
      insert(node.thenStatement.getStart(file)+1,'__agentProbe.note("toolkit.pptxSelection");');
    }
    if(label==='toolkit'&&ts.isIfStatement(node)&&(/9 \* text\.length|textBound/u.test(node.expression.getText(file)))&&
        node.expression.getText(file).includes('inlineToolResultBytes')&&ts.isReturnStatement(node.thenStatement)){
      insert(node.thenStatement.getStart(file),'{__agentProbe.note("toolkit.shortPptxSelection");');
      insert(node.thenStatement.end,'}');
    }
    if(label==='package'&&ts.isExpressionStatement(node)&&node.expression.getText(file)==='entries.set(normalized, bytes)'){
      insert(node.end,'if(normalized.includes("/media/"))__agentProbe.note("archive.materializedMediaBytes",0,bytes.byteLength);');
    }
    if(ts.isExpressionStatement(node)&&node.expression.getText(file).startsWith('this.files.atomicWrite(')){
      timer(node.getStart(file),node.end,label+'.atomicWrite');
    }
    if(ts.isCallExpression(node)){
      const target=node.expression.getText(file);
      if(label==='presentationMutations'&&target==='JSON.stringify'&&
          ['series','target.element.series'].includes(node.arguments[0]?.getText(file))){
        insert(node.getStart(file),'(()=>{const __agentT=__agentProbe.clock();try{return ');
        insert(node.end,'}finally{__agentProbe.note("chart.compareSeries",__agentProbe.clock()-__agentT)}})()');
      }
      if(target==='GlobalFonts.has'||target==='ctx.measureText'){
        const metric=target==='GlobalFonts.has'?'font.available':'font.metrics';
        insert(node.getStart(file),'(()=>{const __agentT=__agentProbe.clock();try{return ');
        insert(node.end,'}finally{__agentProbe.note("'+metric+'",__agentProbe.clock()-__agentT)}})()');
      }
      if(target==='now.ctx.canvas.encodeSync'||label==='documents'&&target==='JSON.stringify'){
        const name=target==='JSON.stringify'?'documents.stringify':'pageInspection.encode';
        insert(node.getStart(file),'(()=>{const __agentT=__agentProbe.clock();try{return ');
        insert(node.end,'}finally{__agentProbe.note("'+name+'",__agentProbe.clock()-__agentT)}})()');
      }
    }
    if(process.env.MOKREW_RENDER_TRIAL){
      if(label==='textLayout'&&ts.isIfStatement(node)&&node.expression.getText(file).includes("p.overflow === 'text-autofit'")){
        timer(node.getStart(file),node.end,'layout.testAndShrink');
      }
      if(label==='pageRaster'&&ts.isExpressionStatement(node)){
        const s=node.expression.getText(file);
        if(s.startsWith('ctx.stroke('))timer(node.getStart(file),node.end,'raster.stroke');
        if(s.startsWith('d = new Path2D('))timer(node.getStart(file),node.end,'raster.path');
      }
      if(label==='pptx-chart-rendering'&&ts.isForOfStatement(node)){
        const collection=node.expression.getText(file);
        if(['ticks','labels','item.values.entries()'].includes(collection))
          timer(node.getStart(file),node.end,'chart.'+collection);
      }
    }
    if(label==='agentView'&&ts.isForStatement(node)&&ts.isBlock(node.statement)&&
        node.condition?.getText(file)==='position < items.length'&&node.parent.parent?.name?.getText(file)==='visit'){
      insert(node.statement.getStart(file)+1,'__agentProbe.note("agentView.visitedShape");');
    }
    if(ts.isForOfStatement(node)&&ts.isBlock(node.statement)){
      const it=node.expression.getText(file);
      const unit=label==='agentView'&&it==='elements.entries()'?'visitedShape'
        :label==='agentView'&&it==='comments'?'visitedComment'
        :label==='comparison'&&it.startsWith('align(a.slides,')?'slidePair'
        :label==='delivery'&&it.includes('presentation.slides.entries')?'checkedSlide':undefined;
      if(unit)insert(node.statement.getStart(file)+1,'__agentProbe.note("'+label+'.'+unit+'");');
    }
    ts.forEachChild(node,visit);
  };
  visit(file);
  if(!edits.length)return output;
  let content=source;
  for(const {at,code} of edits.sort((a,b)=>b.at-a.at))content=content.slice(0,at)+code+content.slice(at);
  const preamble='const __agentProbe=globalThis[Symbol.for("mokrew.pptx.agent.test.probes")];\n';
  return {...output,source:preamble+content};
}});
export function stop(){gc.disconnect();hooks.deregister();delete globalThis[handle]}
