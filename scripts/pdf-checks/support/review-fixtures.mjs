/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { installed } from '../../document-check.mjs';
import { compile, engine, parse, sample, sha } from './runtime.mjs';
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { applyPdfDocumentAstMutation: apply } = await engine('document/pdfDocumentAst');
const { pdfRef: ref, pdfName: n, pdfDict: d, pdfStream, maxPdfObjectNumber } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const stream = (body, entries) => pdfStream(Buffer.from(body), entries);

function objectsFor(version) {
  const objects = [];
  const reserve = () => {
    const pointer = ref(objects.length + 1);
    objects.push({ ref: pointer, value: null });
    return pointer;
  };
  const set = (pointer, value) => {
    objects[pointer.objectNumber - 1].value = value;
    return pointer;
  };
  const add = value => set(reserve(), value);
  // Preserve the authored object numbers and the requested file header for the inputs.
  const finish = (root, info, permanentId) => createPdfFile(objects, root, info, version, permanentId);
  return { add, set, reserve, finish };
}

const date='D:20261203081200Z';
const header='0.09 .20 .33';
const stroke='0.12 0.31 0.55';
const fill='0.82 0.89 0.98';
const color=stroke.split(' ').map(Number);
const inkBox=[40,112,168,174];
const pathInBox=[[12,11],[29,59,83,2,112,48],[120,41]];
const shifted=(points,x,y)=>points.map((value,index)=>value+(index%2===0 ? x : y));
const sequence=points=>points.map((point,index)=>point.join(' ')+(index===0 ? ' m' : point.length===6 ? ' c' : ' l')).join(' ');
const words=(value,x,y,size=10)=>'BT /F '+size+' Tf '+x+' '+y+' Td ('+value.replace(/[\\()]/gu,'\\$&')+') Tj ET';


const layouts=[
  {title:'Platform repairs',samples:[
    ['Ink','Curved inspector mark'],['Polygon','Barricade outline'],['PolyLine','Cable diversion'],
    ['Square','Panel inspection'],['Circle','Bearing clearance'],['Line','Measured rail gap'],
  ]},
  {title:'Instruction review',samples:[
    ['Highlight','Use the blue isolation lever'],['Underline','Confirm busbar voltage'],['Squiggly','Check the units on this line'],
    ['StrikeOut','Old access instruction'],['Caret','Add the new bay number'],['FreeText','Call the control room'],
  ]},
  {title:'Approval and attachments',samples:[
    ['Stamp','Approved work order'],['Text','Crew handover note'],['FileAttachment','Original readings'],
    ['Redact','Proposed personnel redaction'],['Link','Back to the repair plan'],['Widget','Inspector acknowledgement'],
  ]},
];

export function createReview(version) {
  const sheets = version === '2.0' ? layouts : [layouts[0], layouts[2]];
  const modern=version==='2.0';
  const { reserve, add, set, finish } = objectsFor(version);
  const root=reserve(), pages=reserve(), structure=reserve(), documentTag=reserve();
  const pageRefs=sheets.map(reserve);
  const fd=add(d({Type:n('FontDescriptor'),FontName:n('Courier'),Flags:33,FontBBox:[-23,-250,715,805],
    ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51,MissingWidth:600}));
  const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Courier'),Encoding:n('WinAnsiEncoding'),
    FirstChar:32,LastChar:126,Widths:Array(95).fill(600),FontDescriptor:fd}));
  const colors=d({Type:n('ExtGState'),CA:.86,ca:.68});
  const res=d({Font:d({F:font}),ExtGState:d({G:colors})});
  const layer=add(d({Type:n('OCG'),Name:'Inspection overlays'}));
  const csv=Buffer.from('element,reading,unit\nbearing,3.2,mm\nrail-gap,8.4,mm\nbusbar,0,V\n');
  const payload=add(stream(csv,{Type:n('EmbeddedFile'),Subtype:n('text/csv'),Params:d({Size:csv.length,ModDate:date})}));
  const file=add(d({Type:n('Filespec'),F:'rail-inspection.csv',UF:'rail-inspection.csv',Desc:'Original field readings',
    EF:d({F:payload,UF:payload}),...(modern ? {AFRelationship:n('Data')} : {})}));
  const parentTree=[], sections=[], inventory=[], formFields=[];
  let annotated=0;

  function appearance(shape,variant) {
    const ink=variant==='active' ? stroke : '.48 .59 .74';
    const content='q /G gs '+ink+' RG '+fill+' rg 2 w 1 j 1 J '+shape+' Q\n';
    return add(stream(content,{Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,128,62],FormType:1,Resources:res}));
  }
  function tag(object,page,parent,entries,items) {
    const key=100+annotated++;
    const tag=add(d({Type:n('StructElem'),S:n(entries.Subtype.value==='Link' ? 'Link' : entries.Subtype.value==='Widget' ? 'Form' : 'Annot'),
      P:parent,Pg:page,K:d({Type:n('OBJR'),Pg:page,Obj:object}),Alt:entries.Contents}));
    parentTree.push([key,tag]); items.push(tag);
    return key;
  }
  function markup(page,reference,primary,label,subtype,rectangle,annotations) {
    const popup=add(d({Type:n('Annot'),Subtype:n('Popup'),P:page,
      Rect:[rectangle[0]+18,rectangle[1]-22,rectangle[2]+32,rectangle[3]+40],
      Parent:reference,Open:false,NM:subtype+'-review-popup'}));
    annotations.push(popup);
    return {T:'Rail operations',Subj:'Review '+label,Popup:popup,CreationDate:date,IRT:primary,RT:n('Group'),
      RC:'<body xmlns="http://www.w3.org/1999/xhtml"><p>'+label+'</p></body>'};
  }

  for (const [index,sheet] of sheets.entries()) {
    const page=pageRefs[index];
    const section=reserve();
    const textTag=add(d({Type:n('StructElem'),S:n('P'),P:section,Pg:page,K:0}));
    const children=[textTag];
    const annotations=[];
    parentTree.push([index,[textTag]]);
    const heading='1 g 0 0 612 792 re f '+header+' rg';
    const labels=[words(sheet.title,40,737,24),words('NIGHT SHIFT  /  EAST SIDING  /  ISSUE '+(index+1),40,713,11)];
    const primary=add(d({Type:n('Annot'),Subtype:n('Text'),P:page,Rect:[542,708,570,732],Name:n('Note'),
      F:4,NM:'root-'+index,Contents:'Night shift review record',T:'Rail operations',
      AP:d({N:appearance('6 7 112 47 re B 14 20 m 110 20 l S','active')})}));
    annotations.push(primary);
    for (const [slot,[subtype,label]] of sheet.samples.entries()) {
      const x=slot%2===0 ? 40 : 330;
      const y=slot===0 && index===0 ? inkBox[1] : 556-Math.floor(slot/2)*142;
      const rectangle=[x,y,x+128,y+62], right=x+120;
      labels.push(words(label,x,y+76),words(subtype.toUpperCase(),x,y-18,8));
      if (['Highlight','Squiggly','StrikeOut','Underline'].includes(subtype)) labels.push(words(label.slice(0,20),x+8,y+25,9));
      const object=reserve();
      const quad=[x+4,y+39,right,y+39,x+4,y+20,right,y+20];
      const path=pathInBox.map(segment=>shifted(segment,x,y));
      const vertices=[x+12,y+11,x+46,y+48,x+96,y+15,x+120,y+41];
      const board={Type:n('Annot'),Subtype:n(subtype),P:page,Rect:rectangle,Contents:label,NM:subtype+'-review',
        M:date,F:4,C:color,CA:.86,OC:layer,
        ...(modern ? {ca:.68,BM:n('Normal'),Lang:'en-GB',AF:[file]} : {})};
      if (!['Widget','Link'].includes(subtype)) Object.assign(board,markup(page,object,primary,label,subtype,rectangle,annotations));
      let visual;
      const border=d({Type:n('Border'),W:2,S:n('D'),D:[4,3]});
      switch (subtype) {
        case 'Ink':
          Object.assign(board,{InkList:[vertices],BS:border,...(modern ? {Path:slot===0 ? add(path.map(segment=>add(segment))) : path} : {})});
          visual=(modern ? sequence(pathInBox) : sequence([[12,11],[46,48],[96,15],[120,41]]))+' S'; break;
        case 'Polygon':
        case 'PolyLine': {
          const closed=subtype==='Polygon';
          Object.assign(board,{BS:border,IC:fill.split(' ').map(Number),Vertices:vertices,
            ...(modern ? {Path:path} : {}),...(!closed ? {LE:[n('None'),n('OpenArrow')]} : {})});
          visual=(modern ? sequence(pathInBox) : sequence([[12,11],[46,48],[96,15],[120,41]]))+
            (closed ? ' h B' : ' S 106 38 m 120 41 l 117 54 l S'); break;
        }
        case 'Square':
          Object.assign(board,{Border:[2,2,2],IC:[.82,.89,.98]}); visual='8 8 112 46 re B'; break;
        case 'Circle':
          Object.assign(board,{Border:[0,0,2],IC:[.82,.89,.98]}); visual='114 31 m 114 45 90 55 64 55 c 36 55 14 45 14 31 c 14 16 36 7 64 7 c 90 7 114 16 114 31 c h B'; break;
        case 'Line':
          Object.assign(board,{L:[x+16,y+24,right,y+24],LE:[n('OpenArrow'),n('OpenArrow')],Cap:true,CP:n('Top'),CO:[0,4],LL:8,LLE:3,LLO:2,IC:[.82,.89,.98]});
          visual='16 24 m 120 24 l 16 17 m 16 35 l 120 17 m 120 35 l S '+stroke+' rg '+words('8.4 mm',44,35,10); break;
        case 'Highlight':
          Object.assign(board,{QuadPoints:quad,Border:[0,0,0]}); visual='1 .78 .15 rg 4 20 116 19 re f'; break;
        case 'Underline':
        case 'StrikeOut':
        case 'Squiggly':
          Object.assign(board,{QuadPoints:quad,Border:[0,0,0]});
          visual=subtype==='Squiggly' ? '4 23 m 16 27 l 28 23 l 40 27 l 52 23 l 64 27 l 76 23 l 88 27 l 100 23 l 110 27 l 120 23 l S'
            : '4 '+(subtype==='Underline' ? 22 : 30)+' m 120 '+(subtype==='Underline' ? 22 : 30)+' l S'; break;
        case 'Caret':
          Object.assign(board,{Sy:n('P'),RD:[3,3,3,3],Border:[0,0,0]}); visual='8 20 m 22 45 l 34 20 l S'; break;
        case 'FreeText':
          Object.assign(board,{DA:'/F 10 Tf .12 .31 .55 rg',DS:'font: Courier 10pt; color: #1f4f8c',Q:0,IT:n('FreeTextCallout'),
            CL:[x+6,y+8,x+38,y+28],LE:n('OpenArrow'),BS:border,RD:[3,3,3,3]});
          visual='38 18 85 34 re B 6 8 m 38 28 l S '+stroke+' rg '+words('Call dispatch',43,35,8); break;
        case 'Stamp':
          Object.assign(board,{Name:n('Approved'),Border:[0,0,2]});
          visual='6 11 116 40 re B '+stroke+' rg '+words('APPROVED',22,25,17); break;
        case 'Text':
          Object.assign(board,{Name:n('Note'),Open:false,Border:[0,0,2]}); visual='8 7 104 46 re B 18 24 m 98 24 l 18 35 m 98 35 l S'; break;
        case 'FileAttachment':
          Object.assign(board,{Name:n('Paperclip'),FS:file,Border:[0,0,2]});
          visual='22 47 m 22 14 l 22 4 52 4 52 14 c 52 45 l 52 54 32 54 32 45 c 32 17 l S'; break;
        case 'Redact':
          Object.assign(board,{QuadPoints:quad,IC:[0,0,0],OverlayText:'REDACTED',Repeat:false,DA:'/F 10 Tf 1 g'});
          visual='[5 2] 0 d 4 20 116 19 re S'; break;
        case 'Link':
          Object.assign(board,{H:n('P'),Dest:[pageRefs[0],n('Fit')],Border:[2,2,1]});
          visual='8 19 110 27 re S '+stroke+' rg '+words('REPAIR PLAN',18,28,10); break;
        case 'Widget':
          Object.assign(board,{FT:n('Btn'),T:'Inspector sign-off',V:n('Yes'),H:n('P'),MK:d({CA:'Checked',BG:[.82,.89,.98]}),AS:n('Yes')});
          visual='14 13 38 37 re B 21 30 m 30 21 l 45 41 l S'; formFields.push(object); break;
        default: throw new Error('Missing annotation design '+subtype);
      }
      const active=appearance(visual,'active');
      const idle=appearance(visual,'idle');
      board.AP=d({N:subtype==='Widget' ? d({Yes:active,Off:idle}) : d({Selected:active,Idle:idle})});
      if (!board.AS) board.AS=n('Selected');
      board.StructParent=tag(object,page,section,board,children);
      set(object,d(board));
      annotations.push(object);
      inventory.push({subtype,label,page:index+1,rect:rectangle,object:object.objectNumber,
        ...(modern && board.Path ? {path} : {})});
    }
    set(section,d({Type:n('StructElem'),S:n('Sect'),P:documentTag,Pg:page,K:children}));
    sections.push(section);
    set(page,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,612,792],Resources:res,StructParents:index,Tabs:n('S'),
      Annots:annotations,Contents:add(stream(heading+' /P <</MCID 0>> BDC '+labels.join('\n')+' EMC'))}));
  }
  set(documentTag,d({Type:n('StructElem'),S:n('Document'),P:structure,K:sections}));
  set(structure,d({Type:n('StructTreeRoot'),K:documentTag,ParentTree:add(d({Nums:parentTree.sort((left,right)=>left[0]-right[0]).flat()})),ParentTreeNextKey:100+annotated}));
  set(pages,d({Type:n('Pages'),Count:pageRefs.length,Kids:pageRefs}));
  set(root,d({Type:n('Catalog'),Pages:pages,Lang:'en-GB',StructTreeRoot:structure,MarkInfo:d({Marked:true}),
    OCProperties:d({OCGs:[layer],D:d({Name:'Inspection view',Order:[layer],ON:[layer]})}),
    Names:d({EmbeddedFiles:d({Names:['rail-inspection.csv',file]})}),
    ...(formFields.length ? {AcroForm:d({Fields:formFields,DR:res,DA:'/F 10 Tf 0 g'})} : {})}));
  const info=add(d({Title:'East siding inspection  /  PDF '+version,CreationDate:date}));

  const original = finish(root, info);
  const fileId = Buffer.from(sha(original).slice(0, 32), 'hex').toString('latin1');
  // File identifiers belong to the writer, including when authoring the 1.7 fixture.
  const bytes = finish(root, info, fileId);
  return { bytes, annotations: inventory };
}

export function createButtons() {
  const { add, set, finish } = objectsFor('1.7');
  const root=add(null),pages=add(null),widgets=add(null),reference=add(null);
  const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}));
  const text=(value,x,y,size=12,color='.15 .22 .34')=>`${color} rg BT /Caption ${size} Tf ${x} ${y} Td (${value}) Tj ET`;
  const background='.89 .92 .95', border='.13 .21 .30';
  const width=520,height=290;
  const colors={normal:'.16 .55 .75',rollover:'.08 .62 .38',pressed:'.62 .24 .48',explicit:'.88 .54 .18'};
  const shape=(color,accent)=>[
    color+' rg 10 5 100 30 re f',...(accent?['.17 .30 .55 rg 10 5 15 30 re f']:[]),
  ].join('\n');
  function icon(color,accent=false) {
    return add(stream(shape(color,accent)+'\n',{Type:n('XObject'),Subtype:n('Form'),FormType:1,BBox:[10,5,110,35],
      Matrix:[1,0,0,1,2,3],Resources:d({})}));
  }
  const normal=icon(colors.normal,true),rollover=icon(colors.rollover),pressed=icon(colors.pressed);
  const exact=add(stream(colors.explicit+' rg 0 0 136 54 re f\n',{Type:n('XObject'),Subtype:n('Form'),FormType:1,BBox:[0,0,136,54],Resources:d({})}));
  const definitions=[
    {key:'ScaleAlways',label:'Proportional center',rect:[30,144,166,222],when:'A',scale:'P',align:[.5,.5]},
    {key:'NeverScale',label:'Unscaled top right',rect:[190,144,326,222],when:'N',scale:'P',align:[1,1]},
    {key:'FillBounds',label:'Anamorphic to bounds',rect:[350,144,486,222],when:'A',scale:'A',align:[.5,.5],full:true},
    {key:'ScaleBiggerOnly',label:'Reduce an oversized icon',rect:[30,54,92,108],when:'B',scale:'P',align:[0,0]},
    {key:'ScaleSmallerOnly',label:'Enlarge a smaller icon',rect:[190,54,326,108],when:'S',scale:'P',align:[.5,.5]},
    {key:'UseAuthoredAppearance',label:'Author appearance wins',rect:[350,54,486,108],when:'A',scale:'A',align:[.5,.5],author:true},
  ];
  const annotations=definitions.map(definition=>{
    const {key,rect,when,scale,align,full=false,author=false}=definition;
    const mk=d({TP:1,BC:[.13,.21,.30],BG:[.89,.92,.95],I:normal,RI:rollover,IX:pressed,
      IF:d({SW:n(when),S:n(scale),A:align,FB:full})});
    return add(d({Type:n('Annot'),Subtype:n('Widget'),FT:n('Btn'),Ff:1<<16,T:key,P:widgets,Rect:rect,F:4,
      BS:d({S:n('S'),W:4}),MK:mk,...(author?{AP:d({N:exact})}:{})}));
  });
  function base(title) {
    return ['1 g 0 0 520 290 re f','.07 .15 .25 rg 0 248 520 42 re f',text(title,26,263,19,'1 1 1'),
      ...definitions.map(({label,rect})=>text(label,rect[0],rect[3]+10,10))];
  }
  const authoredReference={
    ScaleAlways:[34,163.8,128,38.4],
    NeverScale:[222,188,100,30],
    FillBounds:[350,144,136,78],
    ScaleBiggerOnly:[34,58,54,16.2],
    ScaleSmallerOnly:[194,61.8,128,38.4],
  };
  function manualReference() {
    const artwork=base('Independent icon placement reference');
    for(const {key,rect,author} of definitions) {
      const [x,y,right,top]=rect;
      const w=right-x,h=top-y;
      if(author) {artwork.push(colors.explicit+` rg ${x} ${y} ${w} ${h} re f`);continue;}
      const [ix,iy,iw,ih]=authoredReference[key];
      artwork.push(background+` rg ${x} ${y} ${w} ${h} re f`,colors.normal+` rg ${ix} ${iy} ${iw} ${ih} re f`,
        `.17 .30 .55 rg ${ix} ${iy} ${iw*.15} ${ih} re f`,
        border+` RG 4 w ${x+2} ${y+2} ${w-4} ${h-4} re S`);
    }
    return artwork;
  }
  function page(body,extra={}) {
    return d({Type:n('Page'),Parent:pages,MediaBox:[0,0,width,height],Resources:d({Font:d({Caption:font})}),
      Contents:add(stream(body.join('\n')+'\n')),...extra});
  }
  set(widgets,page(base('Icon-only pushbutton fallback'),{Annots:annotations}));
  set(reference,page(manualReference()));
  set(pages,d({Type:n('Pages'),Count:2,Kids:[widgets,reference]}));
  set(root,d({Type:n('Catalog'),Pages:pages,AcroForm:d({Fields:annotations,DR:d({Font:d({Caption:font})}),DA:'/Caption 12 Tf 0 g'})}));
  const info=add(d({Title:'Icon-only pushbutton fit comparison',Producer:'mokrew synthetic PDF conformance specimen'}));
  return { bytes: finish(root, info),
    widgets: Object.fromEntries(definitions.map(({ key }, index) => [key, annotations[index].objectNumber])) };
}

export const evidenceDate='D:20261203202000Z';
export const appendixName='popup-inspection.txt';
export const appendixText='Inspection note attachment for the berth sign-off.\n';
export const visible=[
  {text:'Inspect the berth before sign-off.',title:'Harbor reviewer',color:[.1,.45,.75],language:'en-GB',rect:[72,106,278,193],key:11},
  {text:'Vérifier la seconde rampe.',title:'Contrôle est',color:[.2,.62,.4],language:'fr-FR',rect:[72,203,278,275]},
];
export function createPopup(malformed = false, Producer = 'mokrew PDF 2.0 synthetic review') {
  const { add, set, finish } = objectsFor('2.0');
  const root=add(), pages=add(), page=add(), structure=add(), document=add(), noteElement=add();
  const parent=add(), popup=add(), secondParent=add(), secondPopup=add();
  const layer=add(d({Type:n('OCG'),Name:'Berth comments',Intent:n('View')}));
  const attachment=add(stream(appendixText,{Type:n('EmbeddedFile'),Subtype:n('text/plain'),
    Params:d({Size:Buffer.byteLength(appendixText),ModDate:evidenceDate})}));
  const spec=add(d({Type:n('Filespec'),F:appendixName,UF:appendixName,Desc:'Local inspection details',
    AFRelationship:n('Supplement'),EF:d({F:attachment,UF:attachment})}));
  const appearance=(color,path='0 0 20 20 re f')=>add(stream(`${color.join(' ')} rg ${path}\n`,{
    Type:n('XObject'),Subtype:n('Form'),FormType:1,BBox:[0,0,20,20],Resources:d({}),
  }));
  const primaryShape=appearance(visible[0].color,'0 0 20 20 re f 1 1 1 rg 5 6 10 2 re f 5 11 10 2 re f');
  const secondaryShape=appearance(visible[1].color);
  set(parent,d({Type:n('Annot'),Subtype:n('Text'),P:page,Rect:[35,139,55,159],NM:'Berth-parent-note',
    Contents:visible[0].text,C:visible[0].color,T:visible[0].title,M:evidenceDate,Popup:popup,F:4,AP:d({N:primaryShape})}));
  set(popup,d({Type:n('Annot'),Subtype:n('Popup'),P:page,Parent:parent,Open:true,Rect:visible[0].rect,NM:'Berth-popup-note',
    Contents:'Archived alternate text.',T:'Archived alternate title',C:[.85,.1,.12],M:'D:20261201202000Z',
    OC:layer,AF:[spec],StructParent:11,Lang:visible[0].language,Border:[2,2,.75,[3,2]],ca:.3,CA:.5,BM:n('Multiply'),
    ...(malformed?{AP:d({N:d({Invalid:appearance([1,0,0])})}),AS:n('Invalid'),A:d({S:n('URI'),URI:'https://example.invalid/popup'})}:{}),
  }));
  set(secondParent,d({Type:n('Annot'),Subtype:n('Text'),P:page,Rect:[35,229,55,249],NM:'Ramp-parent-note',
    Contents:visible[1].text,Popup:secondPopup,F:4,AP:d({N:secondaryShape})}));
  set(secondPopup,d({Type:n('Annot'),Subtype:n('Popup'),P:page,Parent:secondParent,Open:false,Rect:visible[1].rect,
    Contents:'Autre texte.',T:visible[1].title,C:visible[1].color,Lang:visible[1].language}));
  set(noteElement,d({Type:n('StructElem'),S:n('Annot'),P:document,Pg:page,Lang:visible[0].language,
    Alt:visible[0].text,K:d({Type:n('OBJR'),Pg:page,Obj:popup})}));
  set(document,d({Type:n('StructElem'),S:n('Document'),P:structure,K:[noteElement]}));
  set(structure,d({Type:n('StructTreeRoot'),K:document,ParentTree:add(d({Nums:[11,noteElement]})),ParentTreeNextKey:12}));
  const body=add(stream('/Artifact BMC .94 .96 .98 rg 0 0 320 300 re f\n.15 .22 .30 rg 26 283 268 7 re f\nEMC\n'));
  set(page,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,320,300],Resources:d({}),Contents:body,
    Annots:[parent,popup,secondParent,secondPopup],Tabs:n('S')}));
  set(pages,d({Type:n('Pages'),Count:1,Kids:[page]}));
  set(root,d({Type:n('Catalog'),Pages:pages,Lang:'en-US',StructTreeRoot:structure,
    OCProperties:d({OCGs:[layer],D:d({Name:'Review window visibility',BaseState:n('ON'),Order:[layer]})})}));
  const info=add(d({Title:'Berth review popup annotation',CreationDate:evidenceDate,Producer}));
  return { bytes: finish(root, info), popup, secondPopup, layer, noteElement, spec };
}

export function createProjection() {
  const original = sample('arlington-authored-model-details/pdf20-model-sections-measurements-and-geo.pdf');
  const ast = parse(original), { model } = ast;
  const date = 'D:20261203102400Z', objects = [];
  let count = maxPdfObjectNumber(model);
  const add=value=>{const pointer=ref(++count); objects.push({ref:pointer,value}); return pointer;};
  const set=(pointer,entries)=>objects.push({ref:pointer,value:d(entries)});
  const page=ast.pages[1];
  const annotations=model.resolve(page.dict.entries.Annots);
  const target=annotations.find(pointer=>model.resolve(pointer).entries.Subtype.value==='Projection');
  const previous=model.resolve(target).entries;
  const projectionLayer=add(d({Type:n('OCG'),Name:'Survey angle review'}));
  const descriptor=add(d({Type:n('Filespec'),F:'bay-angle-reading.csv',UF:'bay-angle-reading.csv',
    Desc:'Angle at the surveyed deck corner',AFRelationship:n('Data')}));
  const csv='label,unit,quantity\nBay corner angle,degree,90\n';
  const attachment=add(stream(csv,{Type:n('EmbeddedFile'),Subtype:n('text/csv'),Params:d({Size:Buffer.byteLength(csv),ModDate:date})}));
  objects.find(item=>item.ref===descriptor).value.entries.EF=d({F:attachment,UF:attachment});
  const noteAppearance=add(stream('.85 .69 .26 rg 0 0 70 22 re f .21 .25 .31 RG 2 w 5 11 m 65 11 l S',
    {Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,70,22],Resources:d({})}));
  const note=add(d({Type:n('Annot'),Subtype:n('Text'),P:page.pageRef,Rect:[346,276,416,298],F:4,
    AP:d({N:noteAppearance}),NM:'review-angle-request',Contents:'Check the bay corner against the 90 degree drawing.',
    T:'Survey quality desk',Subj:'Geometry inspection',Name:n('Comment')}));
  const popup=add(d({Type:n('Annot'),Subtype:n('Popup'),P:page.pageRef,Rect:[490,180,675,220],Parent:target,Open:false}));
  set(target,{...previous,M:date,CreationDate:date,NM:'verified-bay-angle',AS:n('Green'),AP:d({N:d({Green:previous.AP.entries.N})}),
    OC:projectionLayer,AF:[descriptor],T:'Survey quality desk',Subj:'Bay corner verified',Contents:'Bay corner angle is 90 degrees.',
    Border:[0,0,0],CA:.79,ca:.84,BM:n('Normal'),Lang:'en-GB',IRT:note,RT:n('R'),Popup:popup,
    RC:'<body xmlns="http://www.w3.org/1999/xhtml"><p>Bay corner angle is <b>90 degrees</b>.</p></body>'});
  set(page.pageRef,{...page.dict.entries,Annots:[...annotations,note,popup]});
  set(model.trailer.entries.Root,{...model.catalog.entries,OCProperties:d({OCGs:[projectionLayer],
    D:d({Name:'Survey overlays',BaseState:n('ON'),Order:[projectionLayer]})})});
  return { bytes: compile(apply(ast, { objects })), upstream: sha(original),
    annotation: target.objectNumber, note: note.objectNumber, popup: popup.objectNumber, layer: projectionLayer.objectNumber };
}
