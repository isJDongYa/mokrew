import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const engine=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(engine,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const encoded=text=>'('+text.replaceAll('\\','\\\\').replaceAll('(','\\(').replaceAll(')','\\)')+')';
const rgb=(x,y,w,h,color)=>'q '+color+' rg '+[x,y,w,h].join(' ')+' re f Q';
const text=(x,y,size,copy)=>'BT /F1 '+size+' Tf 1 0 0 1 '+x+' '+y+' Tm '+encoded(copy)+' Tj ET';
const action=(type,values={})=>dict({Type:name('Action'),S:name(type),...values});
const form=(w,h,data)=>stream(data,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,w,h],Resources:dict({})});

function fixture(version,pagesCount) {
  const objects=[];
  const reserve=()=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value:null});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value; return ref};
  const add=value=>set(reserve(),value);
  const catalog=reserve(), pagesRoot=reserve();
  const pages=Array.from({length:pagesCount},reserve);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
  const page=(index,title,entries,rows)=>{
    const operations=[rgb(0,672,612,120,'0.18 0.32 0.5'),'1 1 1 rg',text(48,744,26,title),text(48,708,11,'Inspection atlas / Passive action declarations / PDF '+version)];
    rows.forEach((label,row)=>{
      const y=622-row*43;
      operations.push(rgb(48,y-6,510,31,row%2 ? '0.89 0.92 0.96' : '0.95 0.96 0.98'),'0.1 0.16 0.25 rg',text(64,y+4,14,label));
    });
    const contents=add(stream(operations.join('\n')+'\n'));
    set(pages[index],dict({Type:name('Page'),Parent:pagesRoot,Contents:contents,MediaBox:[0,0,612,792],
      Resources:dict({Font:dict({F1:font})}),...entries}));
  };
  const close=(entries)=>{
    set(catalog,dict({Type:name('Catalog'),Pages:pagesRoot,...entries}));
    set(pagesRoot,dict({Type:name('Pages'),Count:pages.length,Kids:pages}));
    return createPdfFile(objects,catalog,undefined,version);
  };
  return {page,close,reserve,add,set,pages};
}

const child=fixture('1.7',1);
child.page(0,'Embedded folio',{},['Local child PDF for a passive embedded-destination action']);
const embeddedPdf=child.close({});

// ISO 32000-2 and historical action declarations, with slots covering the actual activation contexts.
const {page,close,pages,add,reserve,set}=fixture('2.0',2);
const [first,last]=pages;
const partRoot=reserve(), part=reserve();
set(part,dict({Type:name('DPart'),Start:first,End:last,Parent:partRoot}));
set(partRoot,dict({Type:name('DPartRoot'),DPartRootNode:part,NodeNameList:['Packet']}));
const poster=add(form(60,28,rgb(0,0,60,28,'0.77 0.84 0.92')));
const startup=add(action('JavaScript',{JS:'/* passive document declaration */'}));
const embedded=add(stream(embeddedPdf,{Type:name('EmbeddedFile'),Subtype:name('application/pdf')}));
const childSpec=add(dict({Type:name('Filespec'),F:'folio-child.pdf',UF:'folio-child.pdf',EF:dict({F:embedded,UF:embedded})}));
const filespec=path=>dict({Type:name('Filespec'),F:path,UF:path});
const thread=reserve(), bead=reserve();
set(thread,dict({Type:name('Thread'),I:dict({Title:'Inspection route'}),F:bead}));
set(bead,dict({Type:name('Bead'),T:thread,N:bead,V:bead,P:first,R:[48,336,540,602]}));
const sound=add(stream(Uint8Array.from([128,138,145,138,128,118,111,118]),{Type:name('Sound'),R:8000,C:1,B:8,E:name('Raw')}));
const movie=add(dict({Type:name('Annot'),Subtype:name('Movie'),Rect:[484,112,554,149],T:'Dock video',
  Movie:dict({F:filespec('inspection-video.mov'),Aspect:[160,90],Poster:true}),AP:dict({N:poster}),A:dict({ShowControls:true})}));
const handler=add(dict({Type:name('Annot'),Subtype:name('Screen'),Rect:[484,152,554,179],AP:dict({N:poster})}));
const asset=add(stream('{"asset":{"version":"2.0"},"scene":0,"scenes":[{}]}',{Type:name('EmbeddedFile'),Subtype:name('model/gltf+json')}));
const assetSpec=add(dict({Type:name('Filespec'),F:'inspection-model.gltf',EF:dict({F:asset})}));
const instance=add(dict({Type:name('RichMediaInstance'),Subtype:name('3D'),Asset:assetSpec}));
const setup=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('3D'),Instances:[instance]}));
const defaultView=add(dict({Type:name('3DView'),XN:'Front',IN:'Measured front'}));
const richMedia=add(dict({Type:name('Annot'),Subtype:name('RichMedia'),Rect:[484,192,554,219],AP:dict({N:poster}),
  RichMediaContent:dict({Assets:dict({Names:['inspection-model.gltf',assetSpec]}),Configurations:[setup],Views:[defaultView]})}));
const ocg=add(dict({Type:name('OCG'),Name:'Reading layer'}));
const field=add(dict({Type:name('Annot'),Subtype:name('Widget'),FT:name('Tx'),T:'release.approval',Rect:[48,115,278,151],
  P:last,V:'Public review',AP:dict({N:poster}),AA:dict({Fo:action('Hide',{T:'advisory',H:false}),Bl:startup,K:startup,F:startup,V:startup,C:startup})}));
const synopsis=[
  ['GoToR',action('GoToR',{F:filespec('pdf-13-actions-and-annotation-properties.pdf'),D:[0,name('Fit')],NewWindow:true})],
  ['GoToE',action('GoToE',{D:[0,name('Fit')],T:dict({R:name('C'),N:'folio-child.pdf'})})],
  ['GoToDp',action('GoToDp',{Dp:part})],
  ['Launch',action('Launch',{F:filespec('nonexistent-fixture-file.pdf')})],
  ['Thread',action('Thread',{D:thread,B:bead})],
  ['URI',action('URI',{URI:'https://example.invalid/inspection'})],
  ['Sound',action('Sound',{Sound:sound,Volume:.5,Synchronous:true})],
  ['Movie',action('Movie',{Annotation:movie,Operation:name('Pause')})],
  ['Hide',action('Hide',{T:[field],H:true})],
  ['SubmitForm',action('SubmitForm',{F:dict({FS:name('URL'),F:'https://example.invalid/form'}),Fields:[field],Flags:4})],
  ['ResetForm',action('ResetForm',{Fields:['release.approval'],Flags:0})],
  ['ImportData',action('ImportData',{F:filespec('nonexistent-local-fixture.fdf')})],
  ['SetOCGState',action('SetOCGState',{State:[name('Toggle'),ocg],PreserveRB:false})],
  ['Rendition',action('Rendition',{R:dict({S:name('MR'),N:'Inspection audio only',C:dict({S:name('MCD'),CT:'audio/wav',D:filespec('inspection-clip.wav')})}),AN:handler,OP:3})],
  ['GoTo3DView',action('GoTo3DView',{TA:richMedia,V:defaultView})],
  ['RichMediaExecute',action('RichMediaExecute',{TA:richMedia,TI:instance,CMD:dict({C:'fixtureMeasure',A:[true,0.5,'sample']})})],
];
const link=(type,item,position)=>{
  const y=622-position*43;
  return add(dict({Type:name('Annot'),Subtype:name('Link'),Rect:[48,y-6,558,y+25],Border:[0,0,0],Contents:type,A:item,
    AA:dict({E:startup,X:startup,D:startup,U:startup,PO:startup,PC:startup,PV:startup,PI:startup})}));
};
const local=action('GoTo',{D:[first,name('Fit')],Next:[action('Named',{N:name('NextPage')}),startup]});
const trans=action('Trans',{Trans:dict({S:name('Wipe'),D:0.5,Di:90})});
const outline=reserve(), outlineItem=reserve();
set(outline,dict({Type:name('Outlines'),First:outlineItem,Last:outlineItem,Count:1}));
set(outlineItem,dict({Title:'Inspection report',Parent:outline,A:action('GoTo',{D:[last,name('Fit')]})}));
page(0,'PDF actions atlas',{Annots:synopsis.slice(0,8).map(([type,item],index)=>link(type,item,index)),
  AA:dict({O:startup,C:startup}),B:[bead],DPart:part},synopsis.slice(0,8).map(([type])=>type+' / link activation'));
page(1,'PDF actions atlas / continued',{Annots:[...synopsis.slice(8).map(([type,item],index)=>link(type,item,index)),movie,handler,richMedia,field],
  PresSteps:dict({Type:name('NavNode'),NA:trans,PA:action('Named',{N:name('PrevPage')})}),DPart:part},
  synopsis.slice(8).map(([type])=>type+' / link activation'));
const current=close({OpenAction:local,AA:dict({WC:startup,WS:startup,DS:startup,WP:startup,DP:startup}),
  Names:dict({JavaScript:dict({Names:['Inspection open',startup]}),EmbeddedFiles:dict({Names:['folio-child.pdf',childSpec]})}),
  Outlines:outline,Threads:[thread],DPartRoot:partRoot,AcroForm:dict({Fields:[field]}),
  OCProperties:dict({OCGs:[ocg],D:dict({Name:'Reading layers',Order:[ocg]})})});

const historic=fixture('1.2',1);
const legacyPoster=historic.add(form(24,24,rgb(0,0,24,24,'0.8 0.9 0.7')));
const target=historic.add(dict({Type:name('Annot'),Subtype:name('Text'),Rect:[484,548,510,573],AS:name('Shown'),
  AP:dict({N:dict({Shown:legacyPoster})}),Contents:'Legacy target'}));
const legacyLink=historic.add(dict({Type:name('Annot'),Subtype:name('Link'),Rect:[48,572,558,654],Border:[0,0,0],
  A:action('NOP',{Next:action('SetState',{T:[target],AS:name('Shown')})})}));
historic.page(0,'PDF actions / 1.2 history',{Annots:[legacyLink,target]},['NOP / link activation','SetState / chained appearance state selection']);
mkdirSync(output,{recursive:true});
writeFileSync(join(output,'pdf-64-passive-action-trigger-atlas.pdf'),current);
writeFileSync(join(output,'comparison-64-historical-pdf12-actions.pdf'),historic.close({}));

const early=fixture('1.1',2);
early.page(0,'Early PDF / harbor plan',{},['Legacy mast survey and placement key','Plans published before PDF linearization']);
early.page(1,'Early PDF / return route',{},['Retained survey notes and reference dimensions']);
writeFileSync(join(output,'comparison-64-legacy-pdf11-fast-web.pdf'),early.close({}));
