import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const n=value=>({kind:'name',value}), d=entries=>({kind:'dict',entries});
const stream=(body,entries={})=>({kind:'stream',dict:d(entries),data:Buffer.from(body)});
const objects=[];
const reserve=()=>{
  const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
  objects.push({ref,value:null});
  return ref;
};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;return ref};
const add=value=>set(reserve(),value);
const catalog=reserve(), pages=reserve();
const [p1,p2,p3]=Array.from({length:3},reserve);
const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}));
const resources=d({Font:d({F1:font})});
const text=(x,y,size,value)=>'BT /F1 '+size+' Tf 1 0 0 1 '+x+' '+y+' Tm ('+value.replace(/[()\\]/gu,'\\$&')+') Tj ET\n';
const shapes={
  Text:'5 6 19 20 re S 9 14 m 19 14 l 9 19 m 19 19 l S',
  Link:'3 11 m 32 11 l S',
  FreeText:'4 4 29 26 re S 8 20 m 27 20 l 8 13 m 27 13 l S',
  Line:'4 5 m 30 29 l S',
  Square:'7 6 22 24 re S',
  Circle:'31 17 m 31 24 25 30 18 30 c 11 30 5 24 5 17 c 5 10 11 4 18 4 c 25 4 31 10 31 17 c S',
  Polygon:'4 7 m 11 29 l 31 26 l 29 6 l h S',
  PolyLine:'4 6 m 11 27 l 20 14 l 30 29 l S',
  Highlight:'0.99 0.83 0.15 rg 4 12 28 10 re f',
  Underline:'4 10 m 32 10 l S',
  Squiggly:'4 10 m 8 14 l 12 10 l 16 14 l 20 10 l 24 14 l 28 10 l 32 14 l S',
  StrikeOut:'4 17 m 32 17 l S',
  Stamp:'4 6 28 23 re S 8 12 m 28 23 l S',
  Caret:'7 8 m 18 28 l 29 8 l S',
  Ink:'4 8 m 4 28 16 28 18 17 c 19 5 25 8 33 22 c S',
  FileAttachment:'8 29 m 8 11 11 4 18 4 c 28 4 30 9 30 24 c 30 32 16 32 16 24 c 16 18 16 12 21 12 c 24 12 24 19 24 24 c S',
  Widget:'5 6 26 24 re S 10 16 m 15 10 l 27 26 l S',
  Redact:'[2 2] 0 d 4 6 28 24 re S',
};
const color={N:[.18,.43,.72],R:[.19,.67,.37],D:[.66,.23,.55],Off:[.52,.53,.54]};
function appearance(type,phase='N') {
  const shape=shapes[type] ?? '6 6 24 24 re S';
  return add(stream('q 0.94 0.96 1 rg 0 0 108 34 re f 0.15 0.28 0.48 RG 2 w '+shape+'\n'
    +color[phase].join(' ')+' rg 46 7 54 20 re f Q\n',{Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,108,34],Resources:d({})}));
}
const sample=add(stream('Synthetic annotation witness\n',{Type:n('EmbeddedFile'),Subtype:n('text/plain')}));
const filespec=add(d({Type:n('Filespec'),F:'annotation-witness.txt',UF:'annotation-witness.txt',EF:d({F:sample,UF:sample})}));
const popup=reserve();
let widget;
const own=['Text','Link','FreeText','Line','Square','Circle','Polygon','PolyLine','Highlight','Underline','Squiggly','StrikeOut',
  'Stamp','Caret','Ink','Popup','FileAttachment','Widget','Redact'];
function page(target,heading,names,attrs={}) {
  const items=[];
  let body='0.13 0.24 0.42 rg 0 687 612 105 re f\n1 1 1 rg\n'+text(43,738,25,heading)
    +text(43,712,11,'Native PDF appearance and visibility witnesses');
  names.forEach((sample,index)=>{
    const [type,label,flags,explicit]=typeof sample==='string' ? [sample,sample,4,null] : sample;
    const x=index>=6 ? 331 : 45, y=605-(index%6)*82;
    const rect=[x,y,x+108,y+34];
    body+='0.14 0.22 0.37 rg\n'+text(x,y+45,13,label)+'0.94 0.95 0.97 rg '+[x,y,108,34].join(' ')+' re f\n';
    const quad=[x,y+34,x+108,y+34,x,y,x+108,y];
    const verts=[x+4,y+5,x+35,y+28,x+80,y+21];
    const common={Type:n('Annot'),Subtype:n(type),Rect:rect,F:flags,Contents:label,NM:label,P:target};
    if(type==='Popup') { items.push(popup); return }
    const extra={
      Text:{Name:n('Note')},
      Link:{Border:[0,0,1],H:n('P'),Dest:[p2,n('Fit')]},
      FreeText:{DA:'/F1 12 Tf 0 g'},Line:{L:verts.slice(0,4)},
      Polygon:{Vertices:[...verts,x+98,y+4]},PolyLine:{Vertices:verts},
      Highlight:{QuadPoints:quad},Underline:{QuadPoints:quad},Squiggly:{QuadPoints:quad},StrikeOut:{QuadPoints:quad},
      Stamp:{Name:n('Approved'),Popup:popup},Caret:{Sy:n('P')},Ink:{InkList:[verts]},
      FileAttachment:{FS:filespec,Name:n('Paperclip')},Widget:{FT:n('Btn'),T:'reviewed',V:n('Yes'),AS:n('Yes'),H:n('P')},
      Redact:{QuadPoints:quad},
    }[type] ?? {};
    const normal=appearance(type);
    const ap=type==='Widget' ? {
      N:d({Yes:normal,Off:appearance(type,'Off')}),R:d({Yes:appearance(type,'R'),Off:appearance(type,'Off')}),
      D:d({Yes:appearance(type,'D'),Off:appearance(type,'Off')}),
    } : {N:normal};
    const ref=add(d({...common,...extra,AP:d(ap),...(explicit ?? {})}));
    if(type==='Widget') widget=ref;
    if(type==='Stamp' && target===p2) {
      const px=45, py=359;
      set(popup,d({Type:n('Annot'),Subtype:n('Popup'),Parent:ref,Rect:[px,py,px+108,py+34],P:p2,Open:false,NM:'Popup'}));
    }
    items.push(ref);
  });
  set(target,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,612,792],Resources:resources,
    Annots:items,Contents:add(stream(body)),...attrs}));
}
page(p1,'Standard annotations / shapes',own.slice(0,12));
page(p2,'Standard annotations / state',own.slice(12));
page(p3,'Annotation visibility controls',[
  ['Text','Known Invisible flag',5],['HarborVendor','Unknown Visible fallback',4],
  ['HarborVendor','Unknown Invisible flag',5],['Square','Hidden',6],['Square','Print only',36],
  ['Square','Screen only',0],['Widget','Unresolved appearance state',4,{FT:n('Sig'),T:'unknown-state',V:null,AS:n('Missing')}],
]);
const validWidget=objects.find(object=>object.value?.entries?.T==='reviewed').ref;
set(pages,d({Type:n('Pages'),Count:3,Kids:[p1,p2,p3]}));
set(catalog,d({Type:n('Catalog'),Pages:pages,AcroForm:d({Fields:[validWidget,widget],DR:resources})}));
mkdirSync(fixtures,{recursive:true});
writeFileSync(join(fixtures,'pdf-74-standard-annotation-appearance-atlas.pdf'),createPdfFile(objects,catalog,undefined,'2.0'));
