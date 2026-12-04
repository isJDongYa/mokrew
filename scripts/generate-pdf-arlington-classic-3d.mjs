import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const input=resolve(process.argv[2]);
const output=resolve(process.argv[3]);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(join(native,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const profile=process.argv[4];
const motion=profile==='animation' ? JSON.parse(readFileSync(join(input,'normalization.json'),'utf8')) : undefined;
const provenance=motion ? {fixtures:[{
  file:motion.assets[0].name,bytes:motion.assets[0].bytes,sha256:motion.assets[0].sha256,visibility:1,
  obj:'gauge-slide-intel-compatible.obj',
}]} : JSON.parse(readFileSync(join(input,'static-fixtures.json'),'utf8'));
const standard='https://www.ecma-international.org/wp-content/uploads/ECMA-363_1st_edition_december_2004.pdf';
const adobe='https://pdfa.org/resource/pdf-specification-archive/';
const iso='https://pdfa.org/resource/iso-32000-2/';
const samples=profile==='external' ? [
  {filename:'pdf20-classic-u3d-external-stream.pdf',version:'2.0',style:'Embedded',
    model:provenance.fixtures[1],predictor:true,external:true},
] : profile==='inspection' ? [
  {filename:'pdf20-classic-u3d-inspection-node.pdf',version:'2.0',style:'Embedded',model:provenance.fixtures[0],
    lighting:'Headlamp',nodeOverride:{name:'GaugePyramid',visible:true,transform:[1,0,0,0,1,0,0,0,1,.625,.375,0]}},
  {filename:'pdf17-classic-u3d-suppressed-node.pdf',version:'1.7',style:'Embedded',model:provenance.fixtures[0],
    nodeOverride:{name:'GaugePyramid',visible:false}},
] : profile==='animation' ? [
  {filename:'pdf17-classic-u3d-linear-animation.pdf',version:'1.7',style:'Windowed',model:provenance.fixtures[0],
    animation:{mode:'Linear',playCount:2,speed:2}},
  {filename:'pdf20-classic-u3d-oscillating-animation.pdf',version:'2.0',style:'Windowed',model:provenance.fixtures[0],
    animation:{mode:'Oscillating',playCount:1,speed:1}},
] : profile==='review' ? [
  {filename:'pdf20-classic-u3d-georeference-review.pdf',version:'2.0',style:'Windowed',model:provenance.fixtures[0],
    review:{
      world:[[0,0,0],[4,0,0],[0,2,0],[.25,.4,3]],
      coordinates:[[31.19,121.49,12],[31.19,121.49004,12],[31.19002,121.49,12],[31.190004,121.4900025,15]],
      background:[.8,.68,.92],poster:[.4,.8,.6],alternate:[.7,.3,.55],
      attachment:'Synthetic 3D survey control points.',
    }},
] : [
  {filename:'pdf17-classic-u3d-windowed.pdf',version:'1.7',style:'Windowed',model:provenance.fixtures[0],predictor:false},
  {filename:'pdf20-classic-u3d-embedded.pdf',version:'2.0',style:'Embedded',model:provenance.fixtures[1],predictor:true},
];

function pdf({version,style,model,predictor,external,lighting,nodeOverride,animation,review},geometry) {
  const objects=[];
  function add(value) {
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  }
  const put=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const stream=(bytes,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(bytes)});
  const root=add(null), pages=add(null), page=add(null);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),
    FirstChar:32,LastChar:126,Widths:Array(95).fill(600),Encoding:name('WinAnsiEncoding'),
    FontDescriptor:dict({Type:name('FontDescriptor'),FontName:name('Courier'),Flags:33,
      FontBBox:[-23,-250,715,805],ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51})}));
  const view=add(dict({Type:name('3DView'),XN:'Gauge inspection',IN:'Gauge inspection',MS:name('M'),
    C2W:[1,0,0,0,1,0,0,0,1,2,0.6,-20],CO:20,
    P:dict({Subtype:name('O'),CS:name('XNF'),N:1,F:100,OS:30,OB:name('Absolute')}),
    ...(lighting ? {LS:dict({Type:name('3DLightingScheme'),Subtype:name(lighting)})} : {}),
    ...(nodeOverride ? {NA:[dict({Type:name('3DNode'),N:nodeOverride.name,V:nodeOverride.visible,
      ...(nodeOverride.transform ? {M:nodeOverride.transform} : {})})]} : {}),
    BG:dict({Type:name('3DBG'),Subtype:name('SC'),CS:name('DeviceRGB'),C:[.93,.96,.98],EA:false})}));
  let encoded=geometry;
  if (predictor) {
    const columns=12;
    assert.equal(geometry.length%columns,0);
    encoded=Buffer.concat(Array.from({length:geometry.length/columns},(_,row)=>{
      const encoded=Buffer.alloc(columns+1,2);
      for (let column=0;column<columns;column++) {
        const offset=row*columns+column;
        encoded[column+1]=geometry[offset]-(row ? geometry[offset-columns] : 0);
      }
      return encoded;
    }));
  }
  const parameters=dict({Predictor:12,Colors:1,BitsPerComponent:8,Columns:12});
  const stored=deflateSync(encoded);
  let modelStream;
  const modelEntries={Type:name('3D'),Subtype:name('U3D'),VA:[view],DV:name('F'),
    ...(animation ? {AN:dict({Type:name('3DAnimationStyle'),Subtype:name(animation.mode),PC:animation.playCount,TM:animation.speed})} : {})};
  if (external) {
    const payload=stream(stored,{Type:name('EmbeddedFile'),Subtype:name('application/octet-stream'),Params:dict({Size:stored.length})});
    const file=add(dict({Type:name('Filespec'),F:'gauge-compressed.bin',UF:'gauge-compressed.bin',EF:dict({F:payload,UF:payload})}));
    modelStream=stream('Inactive inline byte sequence',{...modelEntries,F:file,FFilter:name('FlateDecode'),
      FDecodeParms:parameters,DL:geometry.length});
  } else {
    const streamOptions=predictor ? {DecodeParms:parameters,DL:geometry.length} : {};
    modelStream=stream(stored,{...modelEntries,Filter:name('FlateDecode'),...streamOptions});
  }
  const window=dict({Type:name('RichMediaWindow'),Width:dict({Default:300,Min:220,Max:360}),
    Height:dict({Default:210,Min:180,Max:270}),Position:dict({Type:name('RichMediaPosition'),
      HAlign:name('Near'),VAlign:name('Far'),HOffset:27,VOffset:21})});
  const activation=add(dict({A:name('XA'),AIS:name('L'),D:name('XD'),DIS:name('U'),TB:false,NP:false,
    Style:name(style),Window:window}));
  const appearance=art=>stream(art,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,264,158],Resources:dict({})});
  const poster=review
    ? dict({Poster:appearance(review.poster.join(' ')+' rg 0 0 264 158 re f'),
      Alternate:appearance(review.alternate.join(' ')+' rg 0 0 264 158 re f')})
    : appearance('.86 .91 .94 rg 0 0 264 158 re f .16 .30 .42 RG 2 w 42 37 m 220 37 l 124 127 l h S');
  const layer=review && add(dict({Type:name('OCG'),Name:'Survey control gauge'}));
  const reviewFile=review && (() => {
    const payload=stream(review.attachment,{Type:name('EmbeddedFile'),Subtype:name('text/plain'),
      Params:dict({Size:Buffer.byteLength(review.attachment),ModDate:'D:20261203090000Z'})});
    return add(dict({Type:name('Filespec'),F:'survey-notes.txt',UF:'survey-notes.txt',
      AFRelationship:name('Supplement'),EF:dict({F:payload,UF:payload})}));
  })();
  const annotation=add(dict({Type:name('Annot'),Subtype:name('3D'),P:page,F:4,NM:model.file,M:'D:20261203090000Z',
    Rect:[36,60,300,218],Contents:'Gauge inspection model',AP:dict({N:poster}),
    '3DD':modelStream,'3DV':view,'3DA':activation,'3DI':true,
    ...(review ? {AS:name('Poster'),Border:[2,1,6],C:[1,0,1],StructParent:0,OC:layer,AF:[reviewFile],ca:.21,CA:.46,BM:name('Multiply'),
      GEO:dict({Type:name('Measure'),Subtype:name('GEO'),GCS:dict({Type:name('GEOGCS'),EPSG:4326}),
        LPTS:review.world.flat(),GPTS:review.coordinates.flat(),PDU:[name('M'),name('SQM'),name('DEG')]})}
      : {'3DB':[42,65,294,213]}),
    ...(version==='2.0' ? {Lang:'en-US'} : {})}));
  const drawing=stream((review ? review.background.join(' ') : '.98 .99 1')+' rg 0 0 360 285 re f .17 .30 .39 rg BT /F1 18 Tf 36 249 Td (Gauge inspection) Tj ET\n'
    +'BT /F1 9 Tf 36 233 Td (Activate the model to examine the native geometry.) Tj ET');
  put(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,360,285],Resources:dict({Font:dict({F1:font})}),
    Contents:drawing,Annots:[annotation]}));
  put(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
  const reviewCatalog=review && (() => {
    const structure=add(null);
    const document=add(null);
    const figure=add(dict({Type:name('StructElem'),S:name('Figure'),P:document,Pg:page,
      Alt:'Georeferenced gauge model',K:dict({Type:name('OBJR'),Pg:page,Obj:annotation})}));
    put(document,dict({Type:name('StructElem'),S:name('Document'),P:structure,K:[figure]}));
    put(structure,dict({Type:name('StructTreeRoot'),K:[document],ParentTree:dict({Nums:[0,figure]}),ParentTreeNextKey:1}));
    return {StructTreeRoot:structure,MarkInfo:dict({Marked:true}),
      OCProperties:dict({OCGs:[layer],D:dict({BaseState:name('ON'),Order:[layer]})}),
      Requirements:[dict({Type:name('Requirement'),S:name('Geospatial3D')})]};
  })();
  put(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',...reviewCatalog,...(version==='1.7' ? {
    Extensions:dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})}),
  } : {})}));
  const info=add(dict({Title:'Gauge inspection',Creator:'mokrew test1'}));
  const id={kind:'hex-bytes',data:Buffer.from(hash(geometry).slice(0,32),'hex')};
  return writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[id,id]},version);
}

mkdirSync(output,{recursive:true});
for (const sample of samples) {
  const bytes=readFileSync(join(input,sample.model.file));
  assert.equal(hash(bytes),sample.model.sha256);
  const document=pdf(sample,bytes);
  sample.sha256=hash(document);
  writeFileSync(join(output,sample.filename),document);
}
const collateral=motion
  ? ['normalization.json','gauge-slide.idtf','normalize-animation.py','motion-render-proof.json',
    'gauge-slide-ecma-endpoints.ifx.json','gauge-slide-intel-compatible.ifx.json',
    provenance.fixtures[0].file,provenance.fixtures[0].obj]
  : ['static-fixtures.json','blender-proof.json',
    ...provenance.fixtures.flatMap(({file})=>[file,file.replace(/\.u3d$/u,'.ifx.obj'),file.replace(/\.u3d$/u,'-blender.png')])];
for (const filename of collateral) {
  const bytes=readFileSync(join(input,filename));
  writeFileSync(join(output,filename),bytes);
}
writeFileSync(join(output,'manifest.json'),JSON.stringify({standard,adobe,iso,samples},null,2)+'\n');
