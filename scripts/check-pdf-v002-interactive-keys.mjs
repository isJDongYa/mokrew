import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,sourceArg,proofArg]=process.argv.slice(2);
const corpus=resolve(process.env.MOKREW_PDF_FIXTURES??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const directory=resolve(sourceArg??join(corpus,'arlington-v002-interactive-keys'));
const proof=resolve(proofArg??'dist/test-results/pdf-v002-interactive/verified');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pdf,file)).href);
const {create}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {writePdfWithFullCrossReference}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {effectivePdfVersion}=await load('engine/pdfRuntime/document/pdfDocumentHeader.js');
const {decodePdfStreamData}=await load('engine/pdfRuntime/filters/pdfFilters.js');
const {readPdfInitialModelSource,snapshotPdfSpecialAnnotation}=await load('engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js');
const {u3dPreviewGeometry}=await load('engine/pdfRuntime/model3d/pdfU3dGeometry.js');
const {renderPdfInitialModelView}=await load('engine/pdfRuntime/model3d/pdfModelPreview.js');
const drawing={context:async()=>({createCanvas,DOMMatrix,Image})};
const qpdf=process.env.MOKREW_QPDF??join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const key=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const id=ref=>'annot:'+key(ref);
const signal=new AbortController().signal;
const cameraBasis=[1,0,0,0,1,0,0,0,1];
const cameras={classic:[...cameraBasis,2,.25,-20],rich:[...cameraBasis,3,.25,-20]};
const geometryName='gauge-pyramid-translated-double-sided.u3d';
const javascript='/* Passive local test1 declaration. */\nvoid 0;\n';
const sound=Buffer.from([2,127,6,180,4,115]);
const clauses=[
  'https://pdfa.org/resource/iso-32000-2/',
  'https://pdf-issues.pdfa.org/32000-2-2020/clause13.html',
  'https://pdfa.org/resource/pdf-specification-archive/',
  'https://www.ecma-international.org/wp-content/uploads/ECMA-363_1st_edition_december_2004.pdf',
];
const geometryPath=join(corpus,'arlington-classic-3d',geometryName);

function u3dCameras(donor) {
  const u32=(...values)=>{
    const bytes=Buffer.alloc(values.length*4);
    values.forEach((value,index)=>bytes.writeUInt32LE(value,index*4));
    return bytes;
  };
  const f32=(...values)=>{
    const bytes=Buffer.alloc(values.length*4);
    values.forEach((value,index)=>bytes.writeFloatLE(value,index*4));
    return bytes;
  };
  const string=value=>{
    const bytes=Buffer.from(value);
    const prefix=Buffer.alloc(2);
    prefix.writeUInt16LE(bytes.length);
    return Buffer.concat([prefix,bytes]);
  };
  const block=(type,fields)=>{
    const body=Buffer.concat(fields);
    return Buffer.concat([u32(type,body.length,0),body,Buffer.alloc((4-body.length%4)%4)]);
  };
  const view=(label,parent,x,y,z)=>block(0xffffff24,[string(label),u32(1),string(parent),
    f32(1,0,0,0,0,1,0,0,0,0,1,0,x,y,z,1),string('GaugePass'),u32(2),
    f32(1,100,6,264,166,0,0),u32(0,0)]);
  const viewResource=block(0xffffff52,[string('GaugePass'),u32(1),string(''),u32(0,0),f32(0,0,0,1,1,100)]);
  const declaration=donor.readUInt32LE(20);
  const cameraBlocks=Buffer.concat([view('GaugeCam','',2,.25,-20),view('DetailCam','GaugeCam',1,0,0),viewResource]);
  const output=Buffer.concat([donor.subarray(0,declaration),cameraBlocks,donor.subarray(declaration)]);
  output.writeUInt32LE(declaration+cameraBlocks.length,20);
  output.writeBigUInt64LE(BigInt(output.length),24);
  return output;
}

function document(title,version) {
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const stream=(payload,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(payload)});
  const root=add(null),pages=add(null),page=add(null);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
    FirstChar:32,LastChar:126,Widths:Array(95).fill(600),FontDescriptor:dict({Type:name('FontDescriptor'),
      FontName:name('Courier'),Flags:33,FontBBox:[-23,-250,715,805],ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51})}));
  const resources=dict({Font:dict({F1:font})});
  const text=(value,x,y,size=12)=>`BT /F1 ${size} Tf ${x} ${y} Td (${value}) Tj ET\n`;
  const appearance=(caption,w,h,fill)=>stream(fill+' rg 0 0 '+w+' '+h+' re f .12 .23 .27 rg '+text(caption,10,11,11),
    {Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,w,h],Resources:resources});
  const annotation=(subtype,rect,appearance,entries)=>add(dict({Type:name('Annot'),Subtype:name(subtype),P:page,
    Rect:rect,F:4,AP:dict({N:appearance}),...entries}));
  const attachment=(label,bytes,type)=>{
    const payload=stream(bytes,{Type:name('EmbeddedFile'),Subtype:name(type),Params:dict({Size:bytes.length})});
    const file=add(dict({Type:name('Filespec'),F:label,UF:label,EF:dict({F:payload,UF:payload}),
      ...(version==='2.0' ? {AFRelationship:name('Supplement')} : {})}));
    return {payload,file};
  };
  function finish(annots,body,catalog={}) {
    const content=stream('.96 .98 .99 rg 0 0 600 385 re f .12 .24 .32 rg '+text(title,25,343,26)+
      '.32 .59 .61 rg 25 329 550 2 re f .12 .24 .32 rg '+body);
    set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,600,385],Contents:content,Resources:resources,Annots:annots}));
    set(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
    set(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',...catalog}));
    const info=add(dict({Title:title,Creator:'mokrew test1'}));
    const id={kind:'hex-bytes',data:createHash('sha256').update(title).digest().subarray(0,16)};
    const bytes=Buffer.from(writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[id,id]},version));
    return bytes;
  }
  return {add,set,stream,page,text,appearance,annotation,attachment,finish};
}

function authorModels() {
  const geometry=u3dCameras(readFileSync(geometryPath));
  const {add,set,stream,page,text,appearance,annotation,attachment,finish}=document('Gauge inspection comments','2.0');
  const {file:modelFile,payload:modelPayload}=attachment('gauge.u3d',geometry,'model/u3d');
  const {file:scriptFile,payload:scriptPayload}=attachment('gauge-notes.js',Buffer.from(javascript),'application/javascript');
  const instance=add(dict({Type:name('RichMediaInstance'),Subtype:name('3D'),Asset:modelFile}));
  const config=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('3D'),Name:'Gauge inspection',Instances:[instance]}));
  const assets=add(dict({Names:['gauge-notes.js',scriptFile,'gauge.u3d',modelFile]}));
  const sharedProjection=dict({Subtype:name('O'),CS:name('XNF'),N:1,F:100,OS:30,OB:name('Absolute')});
  const classicView=add(dict({Type:name('3DView'),XN:'Gauge camera',MS:name('U3D'),U3DPath:'GaugeCam',
    P:sharedProjection,CO:20}));
  const classicStream=stream(geometry,{Type:name('3D'),Subtype:name('U3D'),VA:[classicView],DV:name('F')});
  const classic=annotation('3D',[25,124,289,290],appearance('Gauge camera',264,166,'.68 .81 .88'),
    {'3DD':classicStream,'3DV':classicView,'3DA':dict({A:name('XA'),D:name('XD'),AIS:name('I'),DIS:name('U')})});
  const measurementRefs=[add(null),add(null),add(null)];
  const projectionRefs=measurementRefs.map((target,index)=>annotation('Projection',[311,86-index*27,521,108-index*27],
    appearance(['Inspection note','Perpendicular clearance','Gauge radius'][index],210,22,'.70 .86 .75'),{
      Contents:['Gauge reviewed','Perpendicular clearance from gauge edge','Gauge radius established'][index],
      NM:'gauge-projection-'+index,IT:name('3DMeasure'),StructParent:index,
      ExData:dict({Type:name('ExData'),Subtype:name('3DM'),M3DREF:target}),
    }));
  const measure=(type,entry,index)=>set(measurementRefs[index],dict({Type:name('3DMeasure'),Subtype:name(type),
    A1:[2,0,.5],TP:[3,1.8,.5],TS:10,C:[.78,.05,.45],S:projectionRefs[index],...entry}));
  measure('3DC',{N1:'GaugePyramid',TB:[20,2],UT:'Gauge reviewed'},0);
  measure('PD3',{N1:'GaugePyramid',N2:'GaugePyramid',A2:[3.5,1,.5],D1:[1,0,0],AP:[0,0,1],
    TX:[1,0,0],TY:[0,1,0],TP:[3,.65,.5],V:1,U:'m',P:1,UT:'clear'},1);
  measure('RD3',{N2:'GaugePyramid',A2:[3,0,.5],AP:[0,0,1],TX:[1,0,0],TY:[0,1,0],TP:[3,-1.5,.5],V:1,U:'m',P:1,UT:'ring'},2);
  const overlay=stream('0.95 .67 .16 rg -.34 -.04 .68 .08 re f -.04 -.34 .08 .68 re f',{
    Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[-.35,-.35,.35,.35],Resources:dict({}),
  });
  const stateText='inspection=clear';
  const stateStream=stream(deflateSync(Buffer.from('inspection=occluded')),{Filter:name('FlateDecode')});
  const richView=(label,visible,data,lighting)=>add(dict({Type:name('3DView'),XN:label,MS:name('U3D'),
    U3DPath:['GaugeCam','DetailCam'],P:sharedProjection,CO:20,O:overlay,
    LS:dict({Type:name('3DLightingScheme'),Subtype:name(lighting)}),NR:true,
    NA:[dict({Type:name('3DNode'),N:'GaugePyramid',V:visible,Instance:instance,Data:data})],MA:measurementRefs}));
  const visible=richView('Gauge inspection',true,stateText,'Headlamp');
  const hidden=richView('Occluded gauge',false,stateStream,'CAD');
  const richContent=add(dict({Type:name('RichMediaContent'),Assets:assets,Configurations:[config],Views:[visible,hidden]}));
  const richActivation=add(dict({Type:name('RichMediaActivation'),Condition:name('XA'),View:visible,Configuration:config,Scripts:[scriptFile]}));
  const settings=add(dict({Type:name('RichMediaSettings'),Activation:richActivation}));
  const rich=annotation('RichMedia',[311,124,575,290],appearance('Linked measurement view',264,166,'.77 .86 .74'),
    {RichMediaContent:richContent,RichMediaSettings:settings,Contents:'Gauge inspection with stored comments'});
  const structure=add(null);
  const elements=projectionRefs.map((projection,index)=>add(dict({Type:name('StructElem'),S:name('Annot'),P:structure,Pg:page,
    Alt:['Inspection note','Perpendicular clearance','Gauge radius'][index],K:dict({Type:name('OBJR'),Pg:page,Obj:projection})})));
  const parentTree=add(dict({Nums:elements.flatMap((element,index)=>[index,element])}));
  set(structure,dict({Type:name('StructTreeRoot'),K:elements,ParentTree:parentTree,ParentTreeNextKey:elements.length}));
  const bytes=finish([classic,rich,...projectionRefs],text('Classic 3D camera',25,305,14)+text('RichMedia camera and comments',311,305,14),
    {MarkInfo:dict({Marked:true}),StructTreeRoot:structure});
  return {filename:'pdf20-gauge-inspection-comments.pdf',version:'2.0',bytes,geometry:hash(geometry),
    refs:{classic,rich,classicView,classicStream,modelPayload,visible,hidden,instance,measurementRefs,projectionRefs,elements,
      parentTree,overlay,richActivation,settings,scriptFile,scriptPayload,stateStream},stateText};
}

function authorLegacy() {
  const {add,stream,text,appearance,annotation,attachment,finish}=document('Legacy inspection console','1.7');
  const geometry=readFileSync(join(directory,'gauge-steel.u3d'));
  const donorPath=join(corpus,'arlington-rich-media-views/pdf17-adobe3-reservoir-console.pdf');
  const donor=parsePdfDocumentModel(readFileSync(donorPath));
  const richDonor=donor.resolve(donor.resolve(donor.getPages()[0].dict.entries.Annots)[0]);
  const donorAssets=donor.resolve(donor.resolve(richDonor.entries.RichMediaContent).entries.Assets).entries.Names;
  const swf=donor.resolve(donor.resolve(donorAssets[1]).entries.EF.entries.F).data;
  const clip=donor.resolve(donor.resolve(donorAssets[3]).entries.EF.entries.F).data;
  const {file:modelFile,payload:modelPayload}=attachment('gauge.u3d',geometry,'model/u3d');
  const {file:flashFile,payload:flashPayload}=attachment('reservoir-console.swf',swf,'application/x-shockwave-flash');
  const {file:clipFile}=attachment('reservoir-timeline.flv',clip,'video/x-flv');
  const modelInstance=add(dict({Type:name('RichMediaInstance'),Subtype:name('3D'),Asset:modelFile}));
  const material='Steel';
  const params=add(dict({Type:name('RichMediaParams'),Binding:name('Material'),BindingMaterialName:material,
    FlashVars:'source=reservoir-timeline.flv'}));
  const flash=add(dict({Type:name('RichMediaInstance'),Subtype:name('Flash'),Asset:flashFile,Params:params}));
  const config=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('3D'),Instances:[modelInstance,flash]}));
  const assets=add(dict({Names:['gauge.u3d',modelFile,'reservoir-console.swf',flashFile,'reservoir-timeline.flv',clipFile]}));
  const richContent=add(dict({Type:name('RichMediaContent'),Assets:assets,Configurations:[config]}));
  const rich=annotation('RichMedia',[25,124,289,290],appearance('Legacy material binding',264,166,'.72 .83 .89'),
    {RichMediaContent:richContent,RichMediaSettings:dict({Activation:dict({Condition:name('XA'),Configuration:config})})});
  const compression=name('MokrewRLE8');
  const compressionParams=dict({PacketSize:2,Order:name('CountThenValue')});
  const legacyAudio=stream(deflateSync(sound),{Type:name('Sound'),R:8000,C:1,B:8,E:name('Raw'),
    CO:compression,CP:compressionParams,Filter:name('FlateDecode')});
  const audio=annotation('Sound',[311,124,575,290],appearance('Archived sound sample',264,166,'.83 .78 .69'),
    {Sound:legacyAudio,Name:name('Speaker'),Contents:'Private equipment encoding reference'});
  const bytes=finish([rich,audio],text('Flash material binding',25,305,14)+text('Sound compression parameters',311,305,14),
    {Extensions:dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})})});
  return {filename:'pdf17-legacy-inspection-console.pdf',version:'1.7',bytes,swf:hash(swf),geometry:hash(geometry),
    refs:{rich,flashPayload,modelPayload,params,legacyAudio,audio},material,compression,compressionParams};
}

function generate() {
  mkdirSync(directory,{recursive:true});
  const samples=[authorModels(),authorLegacy()].map(({bytes,...entry})=>{
    writeFileSync(join(directory,entry.filename),bytes);
    return {...entry,sha256:hash(bytes)};
  });
  writeFileSync(join(directory,'manifest.json'),JSON.stringify({samples,clauses},null,2)+'\n');
}

async function samplePixel(png,x,y) {
  const image=await loadImage(png),canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  return [...context.getImageData(Math.floor(x*image.width),Math.floor(y*image.height),1,1).data];
}

async function verifyModels(driver,docId,bytes,model,sample,phase) {
  const {classic,rich,classicView,classicStream,modelPayload,visible,hidden,instance,measurementRefs,projectionRefs,elements,
    overlay,richActivation,scriptFile,scriptPayload,stateStream}=sample.refs;
  const page=await driver.project(docId,{page:1});
  const row=ref=>page.annotationIndex.find(annotation=>annotation.id===id(ref));
  const classicDetails=row(classic).specialized;
  const richDetails=row(rich).specialized;
  assert.deepEqual(classicDetails.initial.u3dPath,['GaugeCam']);
  const [primary,alternate]=richDetails.views;
  assert.deepEqual([primary.u3dPath,primary.lightingScheme,primary.resetNodes,primary.overlayRef],
    [['GaugeCam','DetailCam'],'Headlamp',true,key(overlay)]);
  assert.deepEqual(primary.nodes,[{name:'GaugePyramid',visible:true,state:{instanceRef:key(instance),type:'string',bytes:sample.stateText.length}}]);
  assert.deepEqual(alternate.nodes,[{name:'GaugePyramid',visible:false,state:{instanceRef:key(instance),type:'stream',bytes:model.resolve(stateStream).data.length}}]);
  assert.equal(model.resolve(visible).entries.NA[0].entries.Data,sample.stateText);
  assert.deepEqual(model.resolve(hidden).entries.NA[0].entries.Data,stateStream);
  assert.deepEqual([model.resolve(classicView).entries.U3DPath,model.resolve(visible).entries.U3DPath],['GaugeCam',['GaugeCam','DetailCam']]);
  assert.equal(richDetails.controls.scriptDeclarations,1);
  assert.deepEqual(model.resolve(richActivation).entries.Scripts,[scriptFile]);
  assert.equal(model.resolve(scriptPayload).data.toString(),javascript);
  assert.ok(richDetails.assets.every(asset=>asset.mimeType!=='application/javascript' || !asset.playback));
  assert.deepEqual(primary.measurements.map(value=>value.projectionRef),projectionRefs.map(key));
  assert.deepEqual(primary.measurements.map(value=>value.node1),['GaugePyramid','GaugePyramid',undefined]);
  for (const [index,target] of projectionRefs.entries()) {
    assert.deepEqual([row(target).intent,row(target).structParent,row(target).specialized.measurementRef],
      ['3DMeasure',index,key(measurementRefs[index])]);
    assert.equal(page.logicalStructure.parentTree.entries[index].elementRefs[0],key(elements[index]));
    assert.deepEqual(model.resolve(elements[index]).entries.K.entries.Obj,target);
    assert.deepEqual(model.resolve(measurementRefs[index]).entries.S,target);
    assert.deepEqual(model.resolve(target).entries.ExData.entries.M3DREF,measurementRefs[index]);
  }
  const modelPreview=(annotation,asset)=>driver.project(docId,{view:'model-preview',annotationId:id(annotation),assetRef:key(asset)});
  for (const [label,annotation,asset] of [['classic',classic,classicStream],['rich',rich,modelPayload]]) {
    const source=readPdfInitialModelSource(model,id(annotation),key(asset));
    assert.equal(hash(source.bytes),sample.geometry);
    const geometry=u3dPreviewGeometry(source.bytes,signal,source.view.nodes,undefined,0,source.view.u3dPath);
    assert.deepEqual(geometry.camera,cameras[label]);
    const preview=await modelPreview(annotation,asset);
    assert.deepEqual([preview.format,preview.projection,preview.initialCamera,preview.renderedPrimitives],['U3D','O','document',4]);
    const png=Buffer.from(preview.image,'base64');
    if (label==='classic') {
      const equivalent=await renderPdfInitialModelView({...source,view:{...source.view,matrixSource:'M',u3dPath:undefined,
        cameraToWorld:cameras.classic}},drawing,signal);
      assert.deepEqual(png,Buffer.from(equivalent.image,'base64'));
    } else {
      assert.deepEqual(preview.measurements,['Gauge reviewed','1.0 m clear','R 1.0 m ring']);
      assert.deepEqual(await samplePixel(png,.5,.5),[242,171,41,255]);
    }
    writeFileSync(join(proof,phase+'-'+label+'-model.png'),png);
  }
  if (phase.endsWith('source')) {
    assert.equal(driver.apply(docId,{kind:'pdf.setRichMediaInitialView',pageNumber:1,annotationId:id(rich),viewRef:key(hidden)}).changed,true);
    const occluded=await modelPreview(rich,modelPayload);
    assert.equal(occluded.renderedPrimitives,0);
    assert.equal(occluded.measurements,undefined);
    writeFileSync(join(proof,'rich-hidden-model.png'),Buffer.from(occluded.image,'base64'));
    assert.equal(driver.undo(docId),true);
    assert.equal((await modelPreview(rich,modelPayload)).renderedPrimitives,4);
    assert.throws(()=>u3dPreviewGeometry(readPdfInitialModelSource(model,id(rich),key(modelPayload)).bytes,
      signal,[],undefined,0,['DetailCam','GaugeCam']),/Missing U3D camera node/);
  }
  assert.equal(hash(bytes.subarray(0,8)),hash(Buffer.from('%PDF-2.0')));
}

async function verifyLegacy(driver,docId,model,sample) {
  const {rich,flashPayload,modelPayload,params,legacyAudio,audio}=sample.refs;
  const page=await driver.project(docId,{page:1});
  const row=ref=>page.annotationIndex.find(annotation=>annotation.id===id(ref));
  const flash=row(rich).specialized.configurations[0].instances.find(instance=>instance.type==='Flash');
  assert.deepEqual([flash.flash.binding,flash.flash.material,flash.asset.playback],['Material',sample.material,undefined]);
  assert.equal(model.resolve(params).entries.BindingMaterialName,sample.material);
  assert.equal(hash(model.resolve(flashPayload).data),sample.swf);
  assert.equal(hash(model.resolve(modelPayload).data),sample.geometry);
  assert.ok(model.resolve(modelPayload).data.includes(Buffer.from(sample.material,'ascii')));
  assert.deepEqual(model.resolve(legacyAudio).dict.entries.CO,sample.compression);
  assert.deepEqual(model.resolve(legacyAudio).dict.entries.CP,sample.compressionParams);
  assert.ok(decodePdfStreamData(model.resolve(legacyAudio).data,model.resolve(legacyAudio).dict).equals(sound));
  assert.deepEqual([row(audio).specialized.compression,row(audio).specialized.stream.playback],['MokrewRLE8',undefined]);
  assert.deepEqual(snapshotPdfSpecialAnnotation(model,rich,'RichMedia').configurations[0].instances[1].flash,flash.flash);
}

async function verify() {
  const manifest=JSON.parse(readFileSync(join(directory,'manifest.json'),'utf8'));
  mkdirSync(proof,{recursive:true});
  const driver=create(drawing,{existsSync,readFileSync},{spawn});
  const results=[];
  try {
    for(const sample of manifest.samples) {
      const source=join(directory,sample.filename),bytes=readFileSync(source);
      const prefix=sample.filename.replace('.pdf','');
      assert.equal(hash(bytes),sample.sha256);
      const inspect=async (raw,file,phase)=>{
        execFileSync(qpdf,['--check',file],{stdio:['ignore','pipe','pipe']});
        const docId=prefix+'-'+phase;
        const model=parsePdfDocumentModel(raw);
        assert.equal(effectivePdfVersion(model),sample.version);
        await driver.open({id:docId,name:sample.filename,bytes:raw,history:[],cursor:0,cleanCursor:0});
        if (sample.version==='2.0') await verifyModels(driver,docId,raw,model,sample,docId);
        else await verifyLegacy(driver,docId,model,sample);
        const native=Buffer.from((await driver.render(docId,1,signal)).bytes);
        const poppler=execFileSync('pdftoppm',['-r','72','-singlefile','-png',file],{stdio:['ignore','pipe','pipe']});
        const sampleX=sample.version==='2.0'?507:277;
        const rgb=sample.version==='2.0'?[179,219,191]:[184,212,227];
        for (const [renderer,png] of [['echo',native],['poppler',poppler]]) {
          const probe=await samplePixel(png,sampleX/600,(385-(sample.version==='2.0'?100:150))/385);
          assert.ok(rgb.every((value,index)=>Math.abs(value-probe[index])<=2),`${phase} ${renderer}: ${probe}`);
          writeFileSync(join(proof,docId+'-'+renderer+'.png'),png);
        }
        return {docId,model,native:hash(native),poppler:hash(poppler)};
      };
      const before=await inspect(bytes,source,'source');
      const target=sample.refs.rich;
      const initial=before.model.resolve(target).entries.Rect;
      assert.equal(driver.apply(before.docId,{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:id(target),x:initial[0],y:initial[1]-5}).changed,true);
      assert.equal(driver.undo(before.docId),true);
      assert.equal(driver.redo(before.docId),true);
      const saved=Buffer.from(await driver.serialize(before.docId,false));
      assert.ok(saved.subarray(0,bytes.length).equals(bytes));
      const reopened=join(proof,prefix+'-native-reopened.pdf');
      writeFileSync(reopened,saved);
      const after=await inspect(saved,reopened,'reopened');
      const {Rect,...rest}=after.model.resolve(target).entries;
      assert.deepEqual(Rect,[initial[0],initial[1]-5,initial[2],initial[3]-5]);
      const {Rect:ignored,...originalEntries}=before.model.resolve(target).entries;
      assert.deepEqual(rest,originalEntries);
      assert.notEqual(after.native,before.native);
      assert.notEqual(after.poppler,before.poppler);
      if (sample.version==='2.0') for (const label of ['classic','rich']) {
        assert.deepEqual(readFileSync(join(proof,before.docId+'-'+label+'-model.png')),
          readFileSync(join(proof,after.docId+'-'+label+'-model.png')));
      }
      const {docId:beforeId,model:unusedBefore,...sourceRenders}=before;
      const {docId:afterId,model:unusedAfter,...reopenedRenders}=after;
      results.push({status:'verified',source,sourceSha256:sample.sha256,reopened,reopenedSha256:hash(saved),
        version:sample.version,pages:1,renderers:['mokrew native model and PDF page','Poppler PDF page'],
        operation:'pdf.moveAnnotation',sourceRenders,reopenedRenders});
      driver.close(beforeId);
      driver.close(afterId);
    }
  } finally {
    await driver.release();
  }
  const lock=join(tree,'tree-lock.sha256');
  writeFileSync(join(proof,'roundtrip.json'),JSON.stringify({summary:{treeLock:existsSync(lock)?readFileSync(lock,'utf8').trim():undefined,
    files:results.length,verified:results.length,unverified:0},results},null,2)+'\n');
  console.log('Verified classic and RichMedia U3D cameras, linked comments, passive state and scripts, historical material and sound keys.');
}

if (mode==='generate') generate();
else if (mode==='verify') await verify();
else throw Error('Use generate or verify.');
