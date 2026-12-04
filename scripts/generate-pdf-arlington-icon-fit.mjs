import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2]??'dist/test-results/pdf-arlington-icon-fit/input');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const file=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {createPdfFile}=await import(pathToFileURL(file).href);
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(data,keys={})=>({kind:'stream',dict:d(keys),data:Buffer.from(data)});
const objects=[];
const add=value=>{
  const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
  objects.push({ref,value});
  return ref;
};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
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
const version='1.7',filename='pdf-icon-fit-button-phases-v17.pdf';
const bytes=createPdfFile(objects,root,info,version);
mkdirSync(output,{recursive:true});
writeFileSync(join(output,filename),bytes);
writeFileSync(join(output,'icon-fit-source.json'),JSON.stringify({
  filename,version,sha256:createHash('sha256').update(bytes).digest('hex'),
  widgets:Object.fromEntries(definitions.map(({key},index)=>[key,annotations[index].objectNumber])),
  standard:'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=471',
},null,2)+'\n');
