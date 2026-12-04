import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const root=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const engine=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(engine,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data,'latin1')});
const objects=[];
const reserve=()=>{
  const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
  objects.push({ref,value:null});
  return ref;
};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value; return ref};
const add=value=>set(reserve(),value);
const catalog=reserve(), pageTree=reserve();
const page1=reserve(), page2=reserve(), page3=reserve();
const helvetica=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
const courier=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding')}));
const deadFont=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Times-BoldItalic'),Encoding:name('WinAnsiEncoding')}));
const form=(data,BBox,Resources)=>add(stream(data,{Type:name('XObject'),Subtype:name('Form'),BBox,...(Resources ? {Resources} : {})}));
const glyphInk=form('0.88 0.18 0.15 rg 0 0 420 550 re f\n',[0,0,500,600],dict({}));
const char=add(stream('560 0 d0\n/GlyphInk Do\n'));
const type3=add(dict({
  Type:name('Font'),Subtype:name('Type3'),FontBBox:[0,0,550,650],FontMatrix:[.001,0,0,.001,0,0],
  CharProcs:dict({A:char}),Encoding:dict({Type:name('Encoding'),Differences:[65,name('A')]}),FirstChar:65,LastChar:65,Widths:[560],
}));
const child=form('0.68 0.8 0.96 rg 0 0 220 65 re f\nBT /LocalFont 16 Tf 1 0 0 1 12 28 Tm (Retained form type) Tj ET\n',[0,0,220,65],
  dict({Font:dict({LocalFont:courier,UnusedFormFont:deadFont})}));
const deadForm=form('q 1 0 0 rg 0 0 100 80 re f Q\n% SYNTHETIC DEAD FORM PROGRAM\n',[0,0,100,80],dict({}));
const sharedGs=add(dict({Type:name('ExtGState'),ca:.92}));
const deadGs=add(dict({Type:name('ExtGState'),CA:.57}));
const appearance=form('q /APLiveGS gs 0.98 0.55 0.14 rg 0 0 84 33 re f Q\n',[0,0,84,33],
  dict({ExtGState:dict({APLiveGS:sharedGs,UnusedAPGraphics:deadGs})}));
const note=add(dict({Type:name('Annot'),Subtype:name('Square'),Rect:[398,146,482,179],F:4,Contents:'Inspection mark',AP:dict({N:appearance})}));
const pattern=add(stream('0.1 0.27 0.58 rg 0 0 3 8 re f\n',{
  Type:name('Pattern'),PatternType:1,PaintType:1,TilingType:1,BBox:[0,0,8,8],XStep:8,YStep:8,Resources:dict({}),
}));
const deadPattern=add(stream('0 g 0 0 7 7 re f\n% SYNTHETIC DEAD PATTERN PROGRAM\n',{
  Type:name('Pattern'),PatternType:1,PaintType:1,TilingType:1,BBox:[0,0,8,8],XStep:8,YStep:8,Resources:dict({}),
}));
const grad=add(dict({ShadingType:2,ColorSpace:name('DeviceRGB'),Coords:[78,100,190,100],Extend:[true,true],
  Function:dict({FunctionType:2,Domain:[0,1],C0:[0.1,.55,.8],C1:[.15,.8,.88],N:1})}));
const deadShade=add(dict({ShadingType:2,ColorSpace:name('DeviceGray'),Coords:[0,0,40,40],
  Function:dict({FunctionType:2,Domain:[0,1],C0:[.2],C1:[.5],N:1})}));
const palette=[name('Indexed'),name('DeviceRGB'),1,String.fromCharCode(230,90,60,40,180,210)];
const resources=add(dict({
  Font:dict({Heading:helvetica,Text:courier,Glyph:type3,DeadFont:deadFont}),
  XObject:dict({Panel:child,GlyphInk:glyphInk,DeadForm:deadForm}),
  ExtGState:dict({PaperTone:sharedGs,DeadGraphics:deadGs}),
  ColorSpace:dict({TilePalette:palette,DeadSpace:name('DeviceCMYK')}),
  Pattern:dict({Stripes:pattern,DeadPattern:deadPattern}),
  Shading:dict({Ruler:grad,DeadShade:deadShade}),
  Properties:dict({Plate:dict({Lang:'en-US'}),DeadProps:dict({Lang:'xx'})}),
  ProcSet:[name('PDF'),name('Text'),name('ImageC')],
}));
const sharedOther=add(dict({Font:dict({Heading:helvetica,UnverifiedFont:deadFont})}));
const draw=(ref,body,attributes={})=>set(ref,dict({Type:name('Page'),Parent:pageTree,MediaBox:[0,0,612,792],
  Contents:add(stream(body)),...attributes}));
const title=(font,text)=>'0.1 0.21 0.36 rg 42 644 528 101 re f\n1 1 1 rg\nBT /'+font+' 27 Tf 1 0 0 1 65 692 Tm ('+text+') Tj ET\n';
draw(page1,title('Heading','Resource cleanup / shared scope')+'q /PaperTone gs 0.08 0.27 0.48 rg 78 420 460 140 re f Q\n'
  +'/Span /Plate BDC BT /Heading 14 Tf 1 0 0 1 78 362 Tm (Shared inherited page resources.) Tj ET EMC\n'
  +'q /Pattern cs /Stripes scn 78 259 460 32 re f Q\n'
  +'q 78 118 460 44 re W n /Ruler sh Q\n');
draw(page2,title('Text','Resource cleanup / nested scopes')+'q 1 0 0 1 78 450 cm /Panel Do Q\n'
  +'BT /Glyph 70 Tf 1 0 0 1 78 323 Tm (A) Tj ET\n'
  +'q 80 0 0 55 290 268 cm BI /W 2 /H 1 /BPC 8 /CS /TilePalette ID '+String.fromCharCode(0,1)+'\nEI Q\n',
  {Annots:[note]});
draw(page3,title('Heading','Resource cleanup / retained scope')+'0.07 0.2 0.3 rg BT /Heading 16 Tf 1 0 0 1 65 527 Tm (Shared with an unverified document consumer.) Tj ET\n',
  {Resources:sharedOther});
set(pageTree,dict({Type:name('Pages'),Resources:resources,Count:3,Kids:[page1,page2,page3]}));
set(catalog,dict({Type:name('Catalog'),Pages:pageTree,MokrewUnverifiedScope:sharedOther}));
mkdirSync(root,{recursive:true});
writeFileSync(join(root,'pdf-72-unused-resource-witness.pdf'),createPdfFile(objects,catalog,undefined,'1.7'));
