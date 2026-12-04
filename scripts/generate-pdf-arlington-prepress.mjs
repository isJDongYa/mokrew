import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import UTIF from 'utif';
import { iccFixture } from './pdf-icc-intent-fixture.mjs';

const output = resolve(process.argv[2] ?? 'dist/test-results/pdf-arlington-prepress/input');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const { createPdfFile } = await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const { parsePdfDocumentModel } = await import(pathToFileURL(join(runtime,'document/pdfDocumentModel.js')).href);
const name = value => ({kind:'name',value});
const dict = entries => ({kind:'dict',entries});
const stream = (data,entries={}) => ({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const flate = (data,entries={},includeDL=true) => stream(deflateSync(data),{
  ...entries,Filter:name('FlateDecode'),DecodeParms:dict({Predictor:1}),...(includeDL ? {DL:data.length} : {}),
});
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const records=[];
const stamp='D:20261203122500Z';

function text(value,x,y,size,color='.15 .22 .30') {
  return `${color} rg BT /Caption ${size} Tf ${x} ${y} Td (${value}) Tj ET`;
}
function make(filename,title,version,describe) {
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const catalog=add(null),pages=add(null),page=add(null);
  const caption=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
  const design=describe({add,page});
  const content=add(stream([
    '1 g 0 0 504 276 re f',
    '.08 .15 .23 rg 0 213 504 63 re f',
    text(title,27,237,21,'1 1 1'),
    ...design.content,
    text('mokrew PDF conformance specimen',29,18,9),
  ].join('\n')+'\n'));
  set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,504,276],
    Resources:dict({Font:dict({Caption:caption,...design.fonts}),...design.resources}),Contents:content,...design.pageFields}));
  set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
  set(catalog,dict({Type:name('Catalog'),Pages:pages,...design.catalogFields}));
  const info=add(dict({Title:title,Producer:'mokrew authored PDF graphics specimen',CreationDate:stamp}));
  const bytes=createPdfFile(objects,catalog,info,version);
  writeFileSync(join(output,filename),bytes);
  records.push({filename,title,version,witnesses:design.witnesses,sha256:sha(bytes),companion:design.companion});
}

const palette=[[20,120,200],[227,104,37],[31,156,109],[166,46,104]];
function coloredProof(width,height,components) {
  const bytes=Buffer.alloc(width*height*components);
  for(let row=0;row<height;row++){
    for(let col=0;col<width;col++){
      const color=palette[(row>=height/2 ? 2 : 0)+(col>=width/2 ? 1 : 0)];
      const pixel=(row*width+col)*components;
      bytes.set(color,pixel);
      if(components===4) bytes[pixel+3]=255;
    }
  }
  return bytes;
}

mkdirSync(output,{recursive:true});
const hi='dockside-reference.tiff';
const hiWidth=240,hiHeight=160;
const highResolution=Buffer.from(UTIF.encodeImage(coloredProof(hiWidth,hiHeight,4),hiWidth,hiHeight,{
  t305:['mokrew authored proof TIFF'],t282:[300],t283:[300],t296:[2],
}));
writeFileSync(join(output,hi),highResolution);
const companion={filename:hi,sha256:sha(highResolution),width:hiWidth,height:hiHeight};
function opiArtwork(add,fields) {
  return add(stream(coloredProof(24,16,3),{Type:name('XObject'),Subtype:name('Image'),Width:24,Height:16,
    ColorSpace:name('DeviceRGB'),BitsPerComponent:8,...fields}));
}
const opiContent=[
  text('Four quadrants of the embedded screen proxy',40,183,12),
  'q 296 0 0 107 42 67 cm /Proxy Do Q',
  text('The companion TIFF is the source for a prepress workflow.',40,45,11),
];
make('pdf-opi13-image-proxy-v13.pdf','OPI 1.3 image proxy','1.3',({add})=>{
  const details=dict({Type:name('OPI'),Version:1.3,F:hi,ID:'Dockside panel 01',Comments:'Quadrant proof for plate alignment',
    Size:[hiWidth,hiHeight],CropRect:[0,0,hiWidth,hiHeight],CropFixed:[0,0,hiWidth,hiHeight],
    Position:[42,67,42,174,338,174,338,67],Resolution:[300,300],ColorType:name('Process'),
    Overprint:false,ImageType:[3,8],Transparency:false,Tags:[305,'mokrew authored proof TIFF']});
  const proxy=opiArtwork(add,{OPI:dict({'1.3':details}),Interpolate:false});
  return {resources:{XObject:dict({Proxy:proxy})},content:opiContent,companion,
    witnesses:['OPIVersion13','OPIVersion13Dict','XObjectImage']};
});

make('pdf-opi20-form-proxy-v13.pdf','OPI 2.0 form proxy','1.3',({add})=>{
  const details=dict({Type:name('OPI'),Version:2,F:dict({Type:name('Filespec'),F:hi}),MainImage:'Dockside panel 01',
    Size:[hiWidth,hiHeight],CropRect:[0,0,hiWidth,hiHeight],Overprint:false,Inks:name('full_color'),
    IncludedImageDimensions:[24,16],IncludedImageQuality:1,
    Tags:[305,'mokrew authored proof TIFF']});
  const image=opiArtwork(add,{Interpolate:false});
  const proxy=add(stream('q 1 0 0 1 0 0 cm /Preview Do Q\n',{Type:name('XObject'),Subtype:name('Form'),
    FormType:1,BBox:[0,0,1,1],Resources:dict({XObject:dict({Preview:image})}),OPI:dict({'2.0':details})}));
  return {resources:{XObject:dict({Proxy:proxy})},content:opiContent,companion,
    witnesses:['OPIVersion20','OPIVersion20Dict','XObjectFormType1']};
});

make('pdf-type3-latin-descriptor-v15.pdf','Type 3 letterpress font','1.5',({add})=>{
  const shape=add(stream('750 0 0 0 650 730 d1\n0 0 135 730 re f\n515 0 135 730 re f\n135 310 380 110 re f\n'));
  const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('DockLetterpress'),
    FontFamily:'Dock Letterpress',FontStretch:name('Normal'),FontWeight:700,Flags:4,
    FontBBox:[0,0,650,730],ItalicAngle:0,Ascent:730,Descent:0,Leading:90,CapHeight:730,
    XHeight:525,StemV:135,StemH:110,AvgWidth:750,MaxWidth:750,MissingWidth:0}));
  const unicode=add(stream(`/CIDInit /ProcSet findresource begin
12 dict begin
begincmap
/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def
/CMapName /DockLetterpress-UCS def
/CMapType 2 def
1 begincodespacerange
<48> <48>
endcodespacerange
1 beginbfchar
<48> <0048>
endbfchar
endcmap
CMapName currentdict /CMap defineresource pop
end
end
`));
  const font=add(dict({Type:name('Font'),Subtype:name('Type3'),Name:name('DockLetterpress'),FontBBox:[0,0,650,730],
    FontMatrix:[.001,0,0,.001,0,0],CharProcs:dict({H:shape}),Encoding:dict({Type:name('Encoding'),Differences:[72,name('H')]}),
    FirstChar:72,LastChar:72,Widths:[750],FontDescriptor:descriptor,Resources:dict({}),ToUnicode:unicode}));
  return {fonts:{Letterpress:font},content:[
    text('A vector letter H uses an authored Type 3 glyph and font descriptor.',42,182,12),
    '.13 .45 .71 rg BT /Letterpress 140 Tf 72 62 Td (H) Tj ET',
    text('Searchable with its Unicode mapping',217,103,12),
  ],witnesses:['FontType3','FontDescriptorType3','ToUnicodeCMapStream']};
});

make('pdf-trap-network-approval-v16.pdf','Trap network ink overlap','1.6',({add,page})=>{
  const normal=add(flate(Buffer.from('0.23 0.11 0.27 rg 0 0 8 94 re f\n'),{
    Type:name('XObject'),Subtype:name('Form'),FormType:1,Matrix:[1,0,0,1,0,0],BBox:[0,0,8,94],Resources:dict({}),
    PCM:name('DeviceRGB'),TrapStyles:'Neutral overlap along the carton colour boundary',
  }));
  const annot=add(dict({Type:name('Annot'),Subtype:name('TrapNet'),P:page,Rect:[224,65,232,159],
    F:68,AS:name('Neutral'),NM:'dock-ink-trap',M:stamp,
    Contents:'Neutral overlap between the two ink rectangles',LastModified:stamp,
    AP:dict({N:dict({Neutral:normal})})}));
  return {pageFields:{Annots:[annot],LastModified:stamp},content:[
    text('Print appearance adds a narrow trap along the shared edge.',42,183,12),
    '.12 .61 .67 rg 42 65 186 94 re f .90 .46 .16 rg 228 65 181 94 re f',
    text('Process colours and trap geometry remain separate in the file.',42,43,11),
  ],witnesses:['AnnotTrapNetwork','AppearanceTrapNet','XObjectFormTrapNet']};
});

make('pdf-mask-colors-and-filter-v17.pdf','Stencil and grayscale soft mask','1.7',({add})=>{
  const stencil=add(flate(Buffer.from([0x0f,0x0f,0xff,0xff]),{
    Type:name('XObject'),Subtype:name('Image'),Width:8,Height:4,ImageMask:true,BitsPerComponent:1,
    Decode:[0,1],Interpolate:false,Name:name('Stencil'),
  }));
  const mask=add(flate(Buffer.from([64,192,64,192]),{Type:name('XObject'),Subtype:name('Image'),
    Width:2,Height:2,ColorSpace:name('DeviceGray'),BitsPerComponent:8,Intent:name('RelativeColorimetric'),
    ImageMask:false,Name:name('AlphaWitness'),Interpolate:false}));
  const image=add(flate(Buffer.from([20,90,222,20,90,222,20,90,222,20,90,222]),{Type:name('XObject'),
    Subtype:name('Image'),Width:2,Height:2,ColorSpace:name('DeviceRGB'),BitsPerComponent:8,SMask:mask,Interpolate:false}));
  return {resources:{XObject:dict({Stencil:stencil,Soft:image})},content:[
    text('Stencil: left of upper half',42,183,12),text('Soft mask: alpha 25% and 75%',259,183,12),
    '.92 g 43 60 177 99 re f 260 60 177 99 re f',
    'q .07 .59 .46 rg 177 0 0 99 43 60 cm /Stencil Do Q',
    'q 177 0 0 99 260 60 cm /Soft Do Q',
  ],witnesses:['XObjectImageMask','XObjectImageSoftMask','XObjectImage']};
});

make('pdf-calibrated-and-sampled-colors-v15.pdf','Calibrated and sampled tints','1.5',({add})=>{
  const cal=[name('CalRGB'),dict({WhitePoint:[.9505,1,1.089],BlackPoint:[.012,.013,.014],Gamma:[1,1,1],
    Matrix:[.4124,.2126,.0193,.3576,.7152,.1192,.1805,.0722,.9505]})];
  const samples=Buffer.from([24,148,215,31,180,165,220,130,51,180,42,64]);
  const tint=add(flate(samples,{FunctionType:0,Domain:[0,1],Range:[0,1,0,1,0,1],Size:[4],BitsPerSample:8,
    Order:1,Encode:[0,3],Decode:[0,1,0,1,0,1]}));
  const shading=add(dict({ShadingType:2,ColorSpace:name('DeviceRGB'),Coords:[268,0,430,0],Function:tint,Extend:[true,true]}));
  const sampleForm=add(stream('q 268 67 162 87 re W n /Ramp sh Q\n',{Type:name('XObject'),Subtype:name('Form'),
    BBox:[268,67,430,154],Resources:dict({Shading:dict({Ramp:shading})})}));
  return {resources:{ColorSpace:dict({DefaultRGB:cal}),XObject:dict({Plot:sampleForm})},content:[
    text('Default RGB uses calibrated primaries',42,183,12),
    text('Sampled function with four colour knots',254,183,12),
    '.12 .55 .25 rg 42 67 170 87 re f /Plot Do',
    text('Two colour mechanisms with an independent visual check',42,45,11),
  ],witnesses:['CalRGBDict','ColorSpaceMap','FunctionType0']};
});

make('pdf-image-matte-comparison-v17.pdf','Undoing the image soft-mask matte','1.7',({add})=>{
  const versionTest=resolve(process.env.MOKREW_MATTE_ICC_DIR ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf',
    iccFixture);
  const icc=parsePdfDocumentModel(readFileSync(versionTest)).resolve({kind:'ref',objectNumber:7,generationNumber:0});
  const profile=add(flate(icc.data,{N:3,Alternate:name('DeviceRGB')}));
  const opacities=[0,64,192,255];
  const standardImage={Type:name('XObject'),Subtype:name('Image'),Width:4,Height:1,Interpolate:false};
  const rgb=[20,90,222], redMatte=[255,0,0], cmyk=[119,43,22,10], cmykMatte=[0,142,102,31];
  const colorSpaces=[
    {label:'DeviceRGB',space:name('DeviceRGB'),color:rgb,matte:redMatte},
    {label:'DeviceCMYK',space:name('DeviceCMYK'),color:cmyk,matte:cmykMatte,reversed:true},
    {label:'Matrix ICC profile',space:[name('ICCBased'),profile],color:rgb,matte:redMatte},
    {label:'Indexed gray palette',space:name('DeviceGray'),color:[70],matte:[225],palette:true},
  ];
  const xobjects={};
  const content=[];
  for(const [row,{label,space,color,matte,reversed,palette}] of colorSpaces.entries()) {
    const bottom=168-row*43;
    const maskData=Buffer.from(opacities.map(alpha=>reversed ? 255-alpha : alpha));
    for(const [column,preblended] of [false,true].entries()) {
      const samples=opacities.flatMap(alpha=>color.map((component,index)=>preblended
        ? Math.round(matte[index]+(component-matte[index])*alpha/255) : component));
      const softMask=add(flate(maskData,{...standardImage,ColorSpace:name('DeviceGray'),BitsPerComponent:8,
        ...(reversed ? {Decode:[1,0]} : {}),...(preblended ? {Matte:matte.map(component=>component/255)} : {})}));
      const imageSpace=palette ? [name('Indexed'),space,3,add(stream(Buffer.from(samples)))] : space;
      const resource=`Matte${row}${column}`;
      xobjects[resource]=add(flate(Buffer.from(palette ? [0,1,2,3] : samples),{
        ...standardImage,ColorSpace:imageSpace,BitsPerComponent:8,SMask:softMask,
      }));
      const x=42+224*column;
      content.push(text(`${label}: ${preblended ? 'stored with matte' : 'original colour'}`,x,bottom+24,10),
        `q .92 g ${x} ${bottom} 190 20 re f 190 0 0 20 ${x} ${bottom} cm /${resource} Do Q`);
    }
  }
  return {resources:{XObject:dict(xobjects)},content,witnesses:['ICCBasedColorSpace','XObjectImageSoftMask','XObjectImage']};
});

writeFileSync(join(output,'prepress-source.json'),JSON.stringify({records,standards:[
  'https://www.iso.org/standard/51502.html',
  'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=650',
  'https://pdf-issues.pdfa.org/32000-2-2020/clause08.html',
  'https://pdf-issues.pdfa.org/32000-2-2020/clause09.html',
]},null,2)+'\n');
