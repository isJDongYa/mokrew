import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [action,fixtureArgument,otherArgument]=process.argv.slice(2);
const fixtures=resolve(fixtureArgument);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pkg,file)).href);
const {create}=await load('format.js');
const {writePdfWithFullCrossReference}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {readPdfInitialModelSource}=await load('engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const key=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const filename='pdf20-u3d-gauge-presentation.pdf';
const source=join(fixtures,filename);
const modelName='gauge-pyramid-translated-double-sided.u3d';
const donorHash='fab3ef05649e597abfb57e498963c3d11d7015bf2716724f226c75c58a3d5de9';
const nodeName='GaugePyramid';
const identity=[1,0,0,0,1,0,0,0,1,0,0,0];
const coordinateBasis=[.57357644,0,.81915204,-.23949688,.95630476,.16769752,-.783359,-.2923717,.54851387,
  17.66717992,6.64743409,-9.97027748];
const posterColor=[.88,.93,.95];
const helveticaWidths=[278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
  556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,
  722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,
  556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584];
const edgeColor=[.72,.16,.24];
const faceColor=[.42,.74,.59];
const capColor=[.92,.58,.18];
const script='/* mokrew passive-document fixture */\nvar gaugePresentationFixture = true;\n';
const cases=[
  {id:'baseline',label:'Baseline',description:'Original material and registration mark'},
  {id:'cut',label:'Section',description:'Open section through the model',cut:[false,false]},
  {id:'capped',label:'Capped section',description:'Solid cap at the cut plane',cut:[false,true]},
  {id:'clipped',label:'Transparent section',description:'Keep the clipped half translucent',cut:[true,true]},
  {id:'outline',label:'Illustration',description:'Face and edge colours at 35 degrees',mode:'Illustration',crease:35},
  {id:'crease',label:'Soft outline',description:'A 170-degree threshold hides interior edges',mode:'Illustration',crease:170},
  {id:'node',label:'Node override',description:'A translucent node over an empty background',nodeMode:true,transparent:true},
  {id:'transparent',label:'Transparent render mode',description:'Explicit render-mode opacity on all faces',mode:'Transparent',transparent:true},
];

function generate(donor) {
  const geometry=readFileSync(join(donor,modelName));
  assert.equal(hash(geometry),donorHash);
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const put=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const stream=(bytes,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(bytes)});
  const root=add(null), pages=add(null), page=add(null), model=add(null);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),
    Encoding:name('WinAnsiEncoding'),FirstChar:32,LastChar:126,Widths:helveticaWidths,
    FontDescriptor:dict({Type:name('FontDescriptor'),FontName:name('Helvetica'),Flags:32,
      FontBBox:[-166,-225,1000,931],ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88})}));
  const sampler=stream('0.88 0.93 0.95 rg 0 0 200 104 re f .17 .36 .42 rg 40 20 m 162 22 l 68 84 l h f\n'
    +'.28 .58 .62 rg 40 20 m 68 84 l 63 50 l h f .72 .79 .8 RG 1 w 40 20 m 162 22 l 68 84 l h S',
    {Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,200,104],Resources:dict({})});
  const referenceResource=add(dict({Type:name('3DView'),XN:'Inspection reference',MS:name('M'),C2W:coordinateBasis}));
  const overlay=stream('.96 .72 .23 rg -.34 -.042 .68 .084 re f -.042 -.34 .084 .68 re f',
    {Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[-.35,-.35,.35,.35],Resources:dict({})});
  const init=stream(script);
  const views=[], annotations=[];
  const both=new Map();
  const draw=['.96 .98 .99 rg 0 0 482 754 re f','.11 .24 .29 rg BT /F1 28 Tf 30 712 Td (Gauge model presentation) Tj ET',
    '.27 .43 .49 rg BT /F1 10 Tf 30 691 Td (Eight views of the same embedded Universal 3D model) Tj ET'];
  const rgb=color=>[name('DeviceRGB'),...color];
  const renderMode=(type,options)=>dict({Type:name('3DRenderMode'),Subtype:name(type),...options});
  const cut=(clipped,cap)=>dict({Type:name('3DCrossSection'),C:[1.1,0,0],O:[null,0,0],PV:false,
    PO:0,PC:rgb(capColor),IV:true,IC:rgb([.14,.72,.66]),ST:clipped,SC:cap});
  for (const [index,item] of cases.entries()) {
    const x=index%2===0 ? 30 : 252;
    const y=528-Math.floor(index/2)*160;
    const node=dict({Type:name('3DNode'),N:nodeName,V:true,M:identity,
      ...(item.nodeMode ? {O:.55,RM:renderMode('TransparentWireframe',{AC:rgb(edgeColor),O:.4})} : {})});
    const mode=item.mode==='Illustration' ? renderMode('Illustration',{AC:rgb(edgeColor),FC:rgb(faceColor),CV:item.crease})
      : item.mode==='Transparent' ? renderMode('Transparent',{O:.33}) : undefined;
    const view=add(dict({Type:name('3DView'),XN:item.label,IN:item.id,MS:name('M'),C2W:coordinateBasis,CO:20,
      P:dict({Subtype:name('O'),CS:name('XNF'),N:1,F:100,OS:32,OB:name('Absolute')}),NA:[node],NR:true,
      ...(item.id==='baseline' ? {O:overlay} : {}),
      ...(mode ? {RM:mode} : {}),...(item.cut ? {SA:[cut(...item.cut)]} : {}),
      ...(!item.transparent ? {BG:dict({Type:name('3DBG'),Subtype:name('SC'),CS:name('DeviceRGB'),C:[.18,.24,.31]})} : {})}));
    const activation=add(dict({Type:name('3DActivation'),A:name('XA'),AIS:name('I'),D:name('XD'),DIS:name('U'),
      Style:name('Embedded'),TB:false,NP:false,...(item.transparent ? {Transparent:true} : {})}));
    const ref=add(dict({Type:name('Annot'),Subtype:name('3D'),P:page,Rect:[x,y,x+200,y+104],F:4,
      NM:item.id,Contents:item.label,AP:dict({N:sampler}),'3DD':model,'3DV':view,'3DA':activation,'3DI':true}));
    both.set(item.id,{annotation:key(ref),view:key(view)});
    views.push(view); annotations.push(ref);
    draw.push(`.11 .24 .29 rg BT /F1 14 Tf ${x} ${y+126} Td (${item.label}) Tj ET`,
      `.25 .41 .47 rg BT /F1 9 Tf ${x} ${y+111} Td (${item.description}) Tj ET`);
  }
  const resourceTree=add(dict({Names:['Inspection reference',referenceResource]}));
  put(model,{kind:'stream',data:deflateSync(geometry),dict:dict({Type:name('3D'),Subtype:name('U3D'),Filter:name('FlateDecode'),
    ColorSpace:name('DeviceRGB'),VA:views,DV:name('F'),Resources:resourceTree,OnInstantiate:init})});
  put(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,482,754],Resources:dict({Font:dict({F1:font})}),
    Contents:stream(draw.join('\n')),Annots:annotations}));
  put(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
  put(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US'}));
  const info=add(dict({Title:'Gauge model presentation',Creator:'mokrew test1'}));
  const id={kind:'hex-bytes',data:createHash('sha256').update(geometry).update(filename).digest().subarray(0,16)};
  const bytes=Buffer.from(writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[id,id]},'2.0'));
  mkdirSync(fixtures,{recursive:true});
  writeFileSync(source,bytes);
  writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({filename,sha256:hash(bytes),modelName,donorHash,assetRef:key(model),
    initRef:key(init),resourceRef:key(referenceResource),overlayRef:key(overlay),cases:Object.fromEntries(both)},null,2)+'\n');
}

function object(model,reference) {
  const [objectNumber,generationNumber]=reference.split(':').map(Number);
  return model.resolve({kind:'ref',objectNumber,generationNumber});
}

async function pixels(bytes) {
  const image=await loadImage(bytes);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const rgba=context.getImageData(0,0,image.width,image.height).data;
  return {at:(x,y)=>[...rgba.subarray((y*image.width+x)*4,(y*image.width+x)*4+4)],
    count:accept=>{
      let count=0;
      for (let i=0;i<rgba.length;i+=4) if (accept(rgba[i],rgba[i+1],rgba[i+2],rgba[i+3])) count++;
      return count;
    }};
}

async function verify(output) {
  const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
  const original=readFileSync(source);
  assert.equal(hash(original),manifest.sha256);
  // Verify the exact stream in the immutable fixture, including its original
  // producer comment. Regenerating it can change that comment and its length.
  const originalScript=object(parsePdfDocumentModel(original),manifest.initRef).data;
  assert.match(originalScript.toString(),/^\/\* [^\r\n]+ passive-document fixture \*\/\nvar gaugePresentationFixture = true;\n$/u);
  const signal=new AbortController().signal;
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  mkdirSync(output,{recursive:true});
  const inspect=async (bytes,file,id)=>{
    const parsed=parsePdfDocumentModel(bytes);
    const parsedAsset=object(parsed,manifest.assetRef);
    const sourceState=Buffer.from(parsedAsset.data);
    assert.equal(parsed.header.version,'2.0');
    assert.equal(parsedAsset.dict.entries.ColorSpace.value,'DeviceRGB');
    assert.deepEqual(object(parsed,manifest.initRef).data,originalScript);
    await driver.open({id,name:filename,bytes,history:[],cursor:0,cleanCursor:0});
    const projected=await driver.project(id,{page:1},signal);
    const results={};
    const snapshots={};
    for (const item of cases) {
      const itemId='annot:'+manifest.cases[item.id].annotation;
      const found=projected.annotationIndex.find(annotation=>annotation.id===itemId);
      assert.ok(found);
      const details=found.specialized;
      assert.deepEqual(details.initial.resetNodes,true);
      assert.equal(details.initial.name,item.label);
      assert.equal(details.artworkColorSpace,'DeviceRGB');
      assert.deepEqual(details.resources,[{name:'Inspection reference',ref:manifest.resourceRef}]);
      assert.deepEqual(details.initializationScript,{ref:manifest.initRef,storageBytes:originalScript.length});
      assert.equal(details.controls.transparent,item.transparent);
      assert.equal(details.initial.overlayRef,item.id==='baseline' ? manifest.overlayRef : undefined);
      if (item.cut) assert.deepEqual(details.initial.cuts.map(cut=>[cut.showClipped,cut.capSection]),[item.cut]);
      if (item.crease) assert.equal(details.initial.renderMode.crease,item.crease);
      if (item.nodeMode) assert.deepEqual(details.initial.nodes[0].renderMode,
        {type:'TransparentWireframe',edgeColor,opacity:.4});
      const payload=readPdfInitialModelSource(parsed,itemId,manifest.assetRef);
      assert.equal(hash(payload.bytes),donorHash);
      const rendered=await driver.project(id,{view:'model-preview',annotationId:itemId,assetRef:manifest.assetRef},signal);
      const png=Buffer.from(rendered.image,'base64');
      results[item.id]=await pixels(png);
      snapshots[item.id]={sha256:hash(png),renderedPrimitives:rendered.renderedPrimitives,cutCount:rendered.sectionCount};
      writeFileSync(join(output,`${id}-${item.id}.png`),png);
    }
    const matches=rgb=>(r,g,b)=>rgb.every((value,channel)=>Math.abs(Math.round(value*255)-[r,g,b][channel])<=2);
    const counts={cap:results.capped.count(matches(capColor)),uncapped:results.cut.count(matches(capColor)),
      overlay:results.baseline.count(matches([.96,.72,.23])),
      illustrationFaces:results.outline.count(matches(faceColor)),outlineEdges:results.outline.count(matches(edgeColor)),
      softOutlineEdges:results.crease.count(matches(edgeColor)),nodeAlpha:results.node.count((r,g,b,a)=>a>0 && a<255),
      renderModeAlpha:results.transparent.count((r,g,b,a)=>a>0 && a<255)};
    assert.ok(counts.cap>400 && counts.uncapped===0,JSON.stringify(counts));
    assert.ok(counts.overlay>140 && matches([.96,.72,.23])(...results.baseline.at(320,166)),JSON.stringify(counts));
    assert.ok(counts.illustrationFaces>1500 && counts.outlineEdges>counts.softOutlineEdges+40,JSON.stringify(counts));
    assert.ok(counts.nodeAlpha>3000 && counts.renderModeAlpha>3000,JSON.stringify(counts));
    const newCutPixels=results.clipped.count((r,g,b)=>b>98 && g>78 && r>=46)
      -results.capped.count((r,g,b)=>b>98 && g>78 && r>=46);
    assert.ok(newCutPixels>600,JSON.stringify({newCutPixels,counts}));
    assert.deepEqual(results.node.at(0,0),[0,0,0,0]);
    assert.equal(results.baseline.at(0,0)[3],255);
    const nativePage=Buffer.from((await driver.render(id,1,signal)).bytes);
    const poppler=execFileSync('pdftoppm',['-r','72','-singlefile','-png',file]);
    for (const [label,png] of [['page',nativePage],['poppler',poppler]]) {
      const image=await pixels(png);
      assert.ok(image.count(matches(posterColor))>57000);
      writeFileSync(join(output,`${id}-${label}.png`),png);
    }
    return {parsed,sourceState,snapshots,counts:{...counts,newCutPixels}};
  };
  try {
    const before=await inspect(original,source,'source');
    const target=manifest.cases.baseline.annotation;
    driver.apply('source',{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:'annot:'+target,x:34,y:528});
    assert.equal(driver.undo('source'),true);
    assert.equal(driver.redo('source'),true);
    const saved=Buffer.from(await driver.serialize('source',false));
    assert.deepEqual(saved.subarray(0,original.length),original);
    const reopened=join(output,'native-presentation-reopened.pdf');
    writeFileSync(reopened,saved);
    const after=await inspect(saved,reopened,'reopened');
    for (const item of Object.values(manifest.cases)) {
      assert.deepEqual(object(before.parsed,item.view),object(after.parsed,item.view));
    }
    assert.deepEqual(after.sourceState,before.sourceState);
    assert.deepEqual(after.snapshots,before.snapshots);
    assert.deepEqual(object(after.parsed,target).entries.Rect,[34,528,234,632]);
    const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
    const results=[{status:'verified',source,sourceSha256:hash(original),reopened,reopenedSha256:hash(saved),version:'2.0',pages:1,
      renderers:['mokrew native model and PDF poster','Poppler poster','Intel IFX source geometry'],
      edit:'pdf.moveAnnotation',modelPixels:after.counts,modelRenders:after.snapshots}];
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results},null,2)+'\n');
    console.log(`Verified ${cases.length} U3D views and their saved PDF presentation.`);
  } finally {
    await driver.release();
  }
}

if (action==='generate') generate(resolve(otherArgument));
else if (action==='verify') await verify(resolve(otherArgument));
else throw new Error('Use generate or verify.');
