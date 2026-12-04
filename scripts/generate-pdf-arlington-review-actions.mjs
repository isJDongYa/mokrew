import { createHash } from 'node:crypto';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const output=resolve(process.argv[2]??'dist/test-results/pdf-arlington-review-actions/input');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const action=(subtype,values={})=>dict({Type:name('Action'),S:name(subtype),...values});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const stamp='D:20261203153500Z';
const records=[];
const helveticaWidths=[
  278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
  556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,
  1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,
  667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,
  333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,
  556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,
];

const escapeText=value=>value.replace(/[\\()]/gu,'\\$&');
function words(value,x,y,size=12,colour='.13 .25 .36'){
  return `${colour} rg BT /Body ${size} Tf ${x} ${y} Td (${escapeText(value)}) Tj ET`;
}
function build(filename,title,version,design){
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const catalog=add(null),tree=add(null);
  const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Helvetica'),Flags:32,FontBBox:[-166,-225,1000,931],
    ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88}));
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding'),
    FontDescriptor:descriptor,FirstChar:32,LastChar:126,Widths:helveticaWidths}));
  const filled=design({add,set,font});
  const pages=filled.pages;
  for(const [index,item] of pages.entries()){
    const poster=[
      '1 1 1 rg 0 0 528 338 re f',
      '.07 .16 .26 rg 0 277 528 61 re f',
      words(item.heading??title,26,303,22,'1 1 1'),
      ...item.body,
      words('Dockside inspection records',27,18,9),
      words('Page '+(index+1),457,18,9),
    ];
    set(item.page,dict({Type:name('Page'),Parent:tree,MediaBox:[0,0,528,338],
      Resources:dict({Font:dict({Body:font}),...item.resources}),Contents:add(stream(poster.join('\n')+'\n')),...item.fields}));
  }
  set(tree,dict({Type:name('Pages'),Count:pages.length,Kids:pages.map(page=>page.page)}));
  set(catalog,dict({Type:name('Catalog'),Pages:tree,...filled.catalog}));
  const info=add(dict({Title:title,Producer:'mokrew synthetic PDF conformance specimen',CreationDate:stamp}));
  const bytes=createPdfFile(objects,catalog,info,version);
  writeFileSync(join(output,filename),bytes);
  records.push({filename,title,version,sha256:sha(bytes),pages:pages.length,...filled.evidence});
  return bytes;
}

const section=(add,font,width,height,label,colour,inset=8)=>add(stream([
  `${colour} rg 0 0 ${width} ${height} re f`,
  ...(label ? [words(label,inset,Math.round(height/2)-4,12,'1 1 1')] : []),'',
].join('\n'),{Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,width,height],
  Resources:dict({Font:dict({Body:font})})}));
const control=(page,options)=>dict({Type:name('Annot'),Subtype:name('Widget'),P:page,F:4,...options});

mkdirSync(output,{recursive:true});

for(const direct of [false,true]) build(
  direct ? 'pdf-inspection-form-actions-direct-v17.pdf' : 'pdf-inspection-form-actions-v17.pdf',
  'Inspection form and review actions','1.7',({add,set,font})=>{
  const start=add(null),copy=add(null);
  const group=add(null),callSign=add(null),departure=add(null),verified=add(null),shift=add(null),resetField=add(null);
  const panel=add(null);
  const onFocus=action('Hide',{T:panel,H:false});
  const onClose=action('Hide',{T:panel,H:true});
  const onRestore=action('Hide',{T:panel,H:false,Next:onClose});
  const notePaint=section(add,font,197,30,'Use the vessel call sign','.20 .39 .57');
  set(panel,dict({Type:name('Annot'),Subtype:name('FreeText'),P:start,Rect:[286,208,483,238],
    F:4,NM:'inspector-control-help',Contents:'Use the vessel call sign',DA:'/Body 12 Tf 0 g',AP:dict({N:notePaint})}));
  const editable=(page,y)=>add(control(page,{Parent:callSign,Rect:[40,y,249,y+30],
    AP:dict({N:section(add,font,209,30,'UNSET-17','.35 .32 .48')}),MK:dict({BG:[.92,.94,.97],BC:[.43,.49,.61]}),
    BS:dict({W:1,S:name('S')})}));
  const textStart=editable(start,208),textCopy=editable(copy,198);
  set(callSign,dict({FT:name('Tx'),Parent:group,Kids:[textStart,textCopy],T:'CallSign',TU:'Vessel call sign',TM:'vesselCallSign',
    V:'UNSET-17',DV:'ECHO-52',DA:'/Body 12 Tf 0 g',MaxLen:18}));
  const choice=add(control(start,{Parent:departure,Rect:[40,145,249,175],
    AP:dict({N:section(add,font,209,30,'North gate','.13 .43 .54')})}));
  set(departure,dict({FT:name('Ch'),Parent:group,Kids:[choice],T:'Departure',TU:'Departing gate',TM:'departureGate',
    Ff:1<<17,V:'north',DV:'east',Opt:[['north','North gate'],['east','East gate']],DA:'/Body 12 Tf 0 g'}));
  const buttonOff=section(add,font,32,25,'','.36 .43 .49');
  const buttonYes=section(add,font,32,25,'X','.10 .54 .41');
  const yes=add(control(start,{Parent:verified,Rect:[40,84,72,109],AS:name('Yes'),
    AP:dict({N:dict({Off:buttonOff,Yes:buttonYes})})}));
  set(verified,dict({FT:name('Btn'),Parent:group,Kids:[yes],T:'Verified',TU:'Supervisor verified',TM:'supervisorVerified',
    V:name('Yes'),DV:name('Off')}));
  const morning=add(control(start,{Parent:shift,Rect:[291,146,323,171],AS:name('Day'),
    AP:dict({N:dict({Day:buttonYes,Off:buttonOff})})}));
  const overnight=add(control(start,{Parent:shift,Rect:[391,146,423,171],AS:name('Off'),
    AP:dict({N:dict({Night:buttonYes,Off:buttonOff})})}));
  set(shift,dict({FT:name('Btn'),Ff:1<<15,Parent:group,Kids:[morning,overnight],T:'Shift',TU:'Inspection watch',TM:'inspectionWatch',
    V:name('Day'),DV:name('Night')}));
  const resetPaint=section(add,font,197,33,'Reset vessel call sign','.10 .38 .69');
  const onHover=section(add,font,197,33,'Reset vessel call sign','.17 .55 .72');
  const mouseDown=section(add,font,197,33,'Reset vessel call sign','.60 .27 .16');
  const reset=add(control(start,{Parent:resetField,Rect:[286,75,483,108],NM:'inspection-reset',
    AP:dict({N:resetPaint,R:onHover,D:mouseDown}),MK:dict({CA:'Reset vessel call sign'}),
    A:action('ResetForm',{Fields:[callSign],Flags:0,Next:[onRestore,onClose]}),
    AA:dict({E:onFocus,X:onClose,D:onFocus,U:onClose,PO:onClose,PC:onClose,PV:onFocus}),
  }));
  set(resetField,dict({FT:name('Btn'),Ff:1<<16,Parent:group,Kids:[reset],T:'Reset',TU:'Reset vessel call sign',TM:'resetVesselCallSign'}));
  set(group,dict({T:'Inspection',TU:'Harbor inspection report',TM:'inspectionReport',Ff:0,
    Kids:[callSign,departure,verified,shift,resetField]}));
  const acroForm=dict({Fields:[group],DR:dict({Font:dict({Body:font})}),DA:'/Body 12 Tf 0 g'});
  return {catalog:{AcroForm:direct ? acroForm : add(acroForm),
    AA:dict({DC:action('JavaScript',{JS:'this.resetForm(["Inspection.CallSign"]);'})})},pages:[
    {page:start,fields:{Annots:[textStart,choice,yes,morning,overnight,panel,reset]},body:[
      words('Vessel call sign',40,249), words('Departing gate',40,183),words('Inspection watch',286,183),
      words('Day',328,152),words('Night',428,152),words('Supervisor verified',83,91),
      words('Reset changes the call sign on both pages.',40,48,12),
    ]},
    {page:copy,heading:'Second copy of the call sign',fields:{Annots:[textCopy]},body:[
      words('The same terminal field has a second widget on this page.',40,244),
      words('Vessel call sign',40,235),
    ]},
  ],evidence:{formStorage:direct?'dict':'ref',refs:{group:group.objectNumber,callSign:callSign.objectNumber,
    reset:reset.objectNumber,panel:panel.objectNumber},
    witnesses:['Field','FieldTx','FieldChoice','FieldBtnCheckbox','FieldBtnRadio','FieldBtnPush','AnnotWidget',
      'AddActionWidgetAnnotation','AddActionCatalog','ActionResetForm','ActionHide']}};
});

const annexName='pdf-pier-annex-v17.pdf';
const annex=build(annexName,'Pier annex','1.7',({add})=>{
  const page=add(null);
  return {pages:[{page,body:[words('Pier annex local destination',40,239),
    '.18 .56 .43 rg 40 91 448 96 re f']}],evidence:{witnesses:['ActionGoToR','ActionGoToE']}};
});
build('pdf-review-navigation-chain-v20.pdf','Review navigation chain','2.0',({add,set,font})=>{
  const start=add(null),destination=add(null),group=add(dict({Type:name('OCG'),Name:'Survey markings'}));
  const screen=add(null),tooltip=add(null);
  const hide=action('Hide',{T:tooltip,H:true});
  const reveal=action('Hide',{T:tooltip,H:false});
  const toggle=action('SetOCGState',{State:[name('Toggle'),group],Next:hide});
  const transition=action('Trans',{Trans:dict({S:name('Dissolve'),D:.30}),Next:toggle});
  const jump=action('GoTo',{D:[destination,name('Fit')],Next:[transition,reveal]});
  const remote=action('GoToR',{F:annexName,D:[0,name('Fit')],NewWindow:true,Next:hide});
  const embedded=action('GoToE',{F:annexName,D:[0,name('Fit')],NewWindow:true,Next:reveal});
  const button=(x,y,label,target)=>add(dict({Type:name('Annot'),Subtype:name('Link'),P:start,F:4,
    Contents:label,Rect:[x,y,x+199,y+32],A:target,Border:[0,0,0],
    AP:dict({N:section(add,font,199,32,label,'.16 .44 .64')})}));
  const inFile=button(36,194,'Activate review sequence',jump);
  const localFile=button(279,194,'Open the local pier annex',remote);
  const outerFile=button(279,144,'Resolve the annex document',embedded);
  set(tooltip,dict({Type:name('Annot'),Subtype:name('FreeText'),P:start,F:4,Rect:[36,88,235,117],
    Contents:'Review actions remain inspectable',DA:'/Body 12 Tf 0 g',
    AP:dict({N:section(add,font,199,29,'Review actions remain visible','.25 .43 .52')})}));
  const normal=section(add,font,199,32,'Review screen events','.23 .48 .42');
  const pressed=section(add,font,199,32,'Review screen events','.59 .30 .18');
  set(screen,dict({Type:name('Annot'),Subtype:name('Screen'),P:start,F:4,Rect:[36,144,235,176],NM:'review-trigger-screen',M:stamp,
    T:'Review screen events',AS:name('Idle'),C:[.23,.48,.42],Lang:'en',
    MK:dict({BC:[.23,.48,.42],BG:[.93,.95,.95]}),
    Border:[0,0,0],AP:dict({N:dict({Idle:normal}),R:dict({Idle:normal}),D:dict({Idle:pressed})}),
    A:action('GoTo',{D:[destination,name('Fit')]}),
    AA:dict({E:reveal,X:hide,D:reveal,U:hide,PO:hide,PC:hide,PI:hide})}));
  return {catalog:{OCProperties:dict({OCGs:[group],D:dict({Name:'Survey layers',BaseState:name('ON'),Order:[group]})})},
    pages:[
      {page:start,fields:{Annots:[inFile,localFile,outerFile,screen,tooltip]},body:[
        words('Local page jump, transitions and optional-content state',36,248),
        words('Peer document actions refer to the supplied annex.',36,55),
      ]},
      {page:destination,heading:'Review destination',resources:{Properties:dict({Survey:group})},body:[
        words('The navigation sequence points to this local page.',36,230),
        '.91 .95 .97 rg 36 72 438 115 re f',
        '/OC /Survey BDC .83 .29 .16 rg 54 92 402 72 re f EMC',
        words('Survey markings can be switched off independently.',36,53),
      ]},
    ],evidence:{refs:{inFile:inFile.objectNumber,localFile:localFile.objectNumber,outerFile:outerFile.objectNumber,
      screen:screen.objectNumber,group:group.objectNumber,destination:destination.objectNumber},
    companion:{filename:annexName,sha256:sha(annex)},
    witnesses:['ActionGoToR','ActionGoToE','ActionTransition','ActionSetOCGState','ActionHide','AnnotScreen','AddActionScreenAnnotation']}};
});

writeFileSync(join(output,'review-actions-source.json'),JSON.stringify({records,standards:[
  'https://www.iso.org/standard/51502.html',
  'https://www.iso.org/standard/75839.html',
  'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=422',
  'https://pdf-issues.pdfa.org/32000-2-2020/clause12.html',
]},null,2)+'\n');
