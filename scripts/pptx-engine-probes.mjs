// Diagnostic only. Instrument the loaded source in memory, and keep these runs
// separate from the uninstrumented A/B measurements. Only the synchronous
// driver runs here, including the generators it drains without suspension.
import { registerHooks } from 'node:module';
import ts from 'typescript';
const functions=new Set(`
  zipDirectory readOoxmlArchive writeOoxmlArchive writeOoxmlArchiveReusingParts readArchiveText
  parseOoxmlPackageModel resolveOoxmlOfficeDocumentPart parseContentTypes parseRelationshipSet
  parseOoxmlXml serializeOoxmlXml processMarkupCompatibility
  parsePptxDocument parsePptxPresentationAst parsePptxPresentationModel buildPptxSource
  assertPartRoot inspectPptxPackage resolvePptxPresentationPart declaredPresentationPart
  inspectSlideDependencies inspectMasterDependencies parseSlide parseNotes parsePptxTheme parseInheritedPart
  validatePptxPackageForSave validatePptxPackageForOpen validateLocalDrawingReferences validateRelationshipTargets
  readPptxMarkupPart rawDrawingIdentities cleanNodeMeta decorateElements createPptxMathFallbackIndex
  parseChartWorkbookAst editChartWorkbookAst writeChartWorkbook applyPptxChartDataEdit setChartSeriesValues
  cloneEntries compilePptxArchive materializePptxPresentationAst changedParts assessSignatures verifyPptxArchive
  restorePptxOpaqueMarkup retainPptxCompatibilityBranches
`.trim().split(/\s+/));
const stack=[];
const results=Object.create(null);
let stage;
globalThis.__pptxBenchEnter=(name,args)=>{
  const parent=stack.at(-1);
  const key=(parent?parent.name+'/':'')+name+(name==='parseInheritedPart'?'/'+args[0].rootName:'');
  const groups=results[stage]??=Object.create(null);
  const result=groups[key]??={count:0,inclusive:0,self:0,bytes:0};
  result.count++;
  if(name==='parseOoxmlXml' && process.env.MOKREW_PPTX_PROBE_CALLERS==='1' && !result.caller){
    result.caller=new Error().stack.split('\n').slice(3,8).map(s=>s.trim().split(' (')[0]);
    result.firstPath=args[1];
  }
  if(name==='readArchiveText'||name==='validateLocalDrawingReferences') {
    result.bytes+=args[0].get(args[1])?.byteLength??0;
    if(name==='validateLocalDrawingReferences')(result.parts??={})[args[1]]=args[0].get(args[1]).byteLength;
  }
  else if(name==='cloneEntries'||name.startsWith('writeOoxmlArchive')) for(const value of args[0].values()) result.bytes+=value.byteLength;
  else if(name==='parseOoxmlXml')result.bytes+=Buffer.byteLength(args[0]);
  else result.bytes+=args[0]?.byteLength??0;
  const part=name==='validateLocalDrawingReferences'?args[1]:undefined;
  stack.push({name,result,part,start:performance.now(),nested:0});
};
globalThis.__pptxInflated=bytes=>{
  const target=stack.at(-1).result;
  target.decodedBytes=(target.decodedBytes??0)+bytes;
};
globalThis.__pptxBenchLeave=items=>{
  const {result,start,nested,part}=stack.pop();
  if(items!==undefined)result.items=(result.items??0)+items;
  const elapsed=performance.now()-start;
  if(part){
    const times=result.partMs??=Object.create(null);
    times[part]=(times[part]??0)+elapsed;
  }
  result.inclusive+=elapsed;
  result.self+=elapsed-nested;
  if(stack.length) stack.at(-1).nested+=elapsed;
};
globalThis.__pptxBenchInit=(name,compute)=>{
  globalThis.__pptxBenchEnter(name,[]);
  try {
    const result=compute();
    const group=stack.at(-1).result;
    group.items=(group.items??0)+(result.size??result.length??0);
    return result;
  } finally {globalThis.__pptxBenchLeave();}
};
registerHooks({
  load(url,context,next){
    const raw=next(url,context);
    if(!/\/@mokrew\/(?:document|growth\.document\.pptx)\/dist\/.+\.js$/.test(url)||!raw.source)return raw;
    let src=Buffer.from(raw.source).toString('utf8');
    if(![...functions].some(n=>src.includes('function '+n+'(')||src.includes('function* '+n+'Steps(')))return raw;
    const file=ts.createSourceFile(url,src,ts.ScriptTarget.Latest,false,ts.ScriptKind.JS);
    const changes=[];
    for(const f of file.statements){
      if(!ts.isFunctionDeclaration(f)||!f.body||!f.name) continue;
      const name=f.asteriskToken?f.name.text.replace(/Steps$/u,''):f.name.text;
      if(!functions.has(name)||(!f.asteriskToken&&src.includes('function* '+name+'Steps(')))continue;
      if((f.asteriskToken&&!f.name.text.endsWith('Steps'))||f.modifiers?.some(m=>m.kind===ts.SyntaxKind.AsyncKeyword))throw Error('Expected a synchronous function');
      changes.push([f.body.getStart(file)+1,'globalThis.__pptxBenchEnter('+JSON.stringify(name)+',arguments);try{'],
        [f.body.end-1,'}finally{globalThis.__pptxBenchLeave()}']);
    }
    // Attribute only the real index initializers. No synthetic traversal in
    // timed code. Count the number of keys returned by each initializer.
    if(/\/(?:parser\/presentation|presentation\/presentationModel)\.js$/.test(url)){
      const measured=new Set(['slideIdsByPart','mastersByPart','layoutsByPart','notesMastersByPart',
        'themes','designTags','slides','layouts','masters','notesMasters']);
      // The slide initializer is now a loop with a checkpoint between records.
      const stepped=src.includes('function* parsePptxPresentationModelSteps(');
      function capture(node){
        if(stepped&&ts.isForOfStatement(node)&&node.expression.getText(file)==='parts.slides.entries()'){
          changes.push([node.getStart(file),'globalThis.__pptxBenchEnter("init.slides",[]);try{'],
            [node.end,'}finally{globalThis.__pptxBenchLeave(slides.length);}']);
        }
        if(ts.isVariableDeclaration(node)&&ts.isIdentifier(node.name)&&measured.has(node.name.text)&&node.initializer){
          if(stepped&&node.name.text==='slides')return;
          const name='init.'+node.name.text;
          changes.push([node.initializer.getStart(file),'globalThis.__pptxBenchInit('+JSON.stringify(name)+',()=>('],
            [node.initializer.end,'))']);
        }
        ts.forEachChild(node,capture);
      }
      capture(file);
    }
    for(const [idx,insert] of changes.sort(([a],[b])=>b-a))src=src.slice(0,idx)+insert+src.slice(idx);
    if(url.endsWith('/document/dist/opc/opc/package.js')){
      for(const [expression,body] of [
        ['return entries;', 'globalThis.__pptxInflated(totalUncompressedBytes);return entries;'],
        ['stream.ondata(null, payload, true);', 'globalThis.__pptxBenchEnter("copyCompressed",[payload]);try{stream.ondata(null,payload,true);}finally{globalThis.__pptxBenchLeave()}'],
        ['stream.push(bytes, true);', 'globalThis.__pptxBenchEnter("compress",[bytes]);try{stream.push(bytes,true);}finally{globalThis.__pptxBenchLeave()}'],
      ]){
        if(src.split(expression).length!==2)throw Error('ZIP probe target changed: '+expression);
        src=src.replace(expression,body);
      }
    }
    return {...raw,source:src};
  }
});
export function setStage(value){stage=value;}
export {results};
