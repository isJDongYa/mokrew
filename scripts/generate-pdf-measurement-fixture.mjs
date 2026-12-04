import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value}),dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const objects=[];
const reserve=()=>{
  const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
  objects.push({ref,value:null}); return ref;
};
const set=(ref,value)=>{ objects[ref.objectNumber-1].value=value; return ref };
const add=value=>set(reserve(),value);
const catalog=reserve(),pages=reserve(),first=reserve(),second=reserve();
const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
const res=dict({Font:dict({F1:font})});
const format=(unit,factor,values={})=>dict({Type:name('NumberFormat'),U:unit,C:factor,...values});
const metric=add(dict({Type:name('Measure'),Subtype:name('RL'),R:'X 1 pt = 0.05 m, Y 1 pt = 2 cm',
  X:[add(format('m',.05)),format('cm',100)],Y:[format('cm',2)],CYX:.01,O:[50,50],
  D:[format('m',1),add(format('cm',100,{F:name('D'),D:100,FD:true,RD:'.',RT:',',PS:' ',SS:''}))],
  A:[format('m^2',1)],T:[format('deg',1,{F:name('R')})],S:[format('ratio',1)]}));
const customary=add(dict({Type:name('Measure'),Subtype:name('RL'),R:'1 pt = 1/16 ft',
  X:[format('ft',.0625),format('in',12)],D:[format('ft',1),format('in',12,{F:name('F'),D:16})],
  A:[format('ft^2',1)]}));
const incomparable=add(dict({Type:name('Measure'),Subtype:name('RL'),R:'X 1 pt = 1 s, Y 1 pt = 1 degC',
  X:[format('s',1)],Y:[format('degC',1)],D:[format('s',1)],A:[format('s^2',1)]}));
const text=(x,y,size,value)=>'BT /F1 '+size+' Tf 1 0 0 1 '+x+' '+y+' Tm ('+value.replace(/[()\\]/gu,'\\$&')+') Tj ET\n';
function appearance(box,coordinates,closed,caption) {
  const translated=coordinates.map((value,index)=>value-box[index%2]);
  let body='q 0.15 0.38 0.66 RG 0.15 0.29 0.51 rg 3 w '+translated.slice(0,2).join(' ')+' m\n';
  for(let index=2;index<translated.length;index+=2) body+=translated.slice(index,index+2).join(' ')+' l\n';
  body+=(closed ? 'h S\n' : 'S\n')+text(5,Math.max(15,box[3]-box[1]-19),12,caption)+'Q\n';
  return add(stream(body,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,box[2]-box[0],box[3]-box[1]],Resources:res}));
}
const mark=(page,type,title,box,coordinates,measure,caption)=>add(dict({
  Type:name('Annot'),Subtype:name(type),P:page,Rect:box,NM:title,Contents:title,F:4,
  ...(type==='Line' ? {L:coordinates} : {Vertices:coordinates}),
  Measure:measure,IT:name(type+'Dimension'),AP:dict({N:appearance(box,coordinates,type==='Polygon',caption)}),
}));
const records=[
  mark(first,'Line','Metric distance',[86,445,376,586],[100,460,160,540],metric,'3 m 40.00 cm'),
  mark(first,'Polygon','Metric area',[86,205,376,399],[100,230,220,230,220,350,100,350],metric,'14.4 m^2'),
  mark(second,'PolyLine','Fractional units',[86,429,388,555],[100,450,115,450,122.5,450],customary,'1 ft 4 7/8 in'),
  mark(second,'Line','Unknown axis conversion',[86,210,388,337],[100,230,200,290],incomparable,'Independent variables'),
];
function page(ref,title,caption,items,scopes) {
  const content='0.1 0.20 0.36 rg 0 684 612 108 re f\n1 1 1 rg\n'+text(45,739,25,title)+text(45,709,11,caption);
  set(ref,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,612,792],Resources:res,Contents:add(stream(content)),Annots:items,
    VP:scopes.map(([label,measure])=>dict({Type:name('Viewport'),Name:label,BBox:[43,130,570,630],Measure:measure}))}));
}
page(first,'Rectilinear calibration','Independent horizontal and vertical scales combined through CYX',records.slice(0,2),[['Survey coordinates',metric]]);
page(second,'Formatting and independent units','Mixed lengths and an intentionally incomparable axis pair',records.slice(2),[['Fractional measurement',customary],['Independent pins',incomparable]]);
set(pages,dict({Type:name('Pages'),Count:2,Kids:[first,second]}));
set(catalog,dict({Type:name('Catalog'),Pages:pages}));
mkdirSync(output,{recursive:true});
writeFileSync(join(output,'pdf-77-calibrated-rectilinear-measurement.pdf'),createPdfFile(objects,catalog,undefined,'1.7'));
