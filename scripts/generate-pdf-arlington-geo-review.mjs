import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const out=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-geo-review');
const stage=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(stage,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {createPdfFile}=await import(pathToFileURL(native).href);
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:d(entries),data:Buffer.from(data)});
const sha=data=>createHash('sha256').update(data).digest('hex');
const date='D:20261203201200Z';
const spec='2.0';
const filename='pdf-harbor-geo-markup-and-review-v20.pdf';
const objects=[];
const add=value=>{
  const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
  objects.push({ref,value});
  return ref;
};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const root=add(null),pages=add(null);
const pageRefs=[add(null),add(null),add(null)];
const widths=[
  278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
  556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,
  1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,
  667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,
  333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,
  556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,
];
const fd=add(d({Type:n('FontDescriptor'),FontName:n('Helvetica'),Flags:32,FontBBox:[-166,-225,1000,931],
  ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88}));
const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding'),
  FirstChar:32,LastChar:126,Widths:widths,FontDescriptor:fd}));
const defaultResources=d({Font:d({Caption:font})});
const mapExtents=[30,40,547,393];
const pageSize=[580,476];
const geographic=d({Type:n('Measure'),Subtype:n('GEO'),Bounds:[0,0,0,1,1,1,1,0],LPTS:[0,0,0,1,1,1,1,0],
  GPTS:[60.167,24.936,60.171,24.936,60.171,24.944,60.167,24.944],GCS:d({Type:n('GEOGCS'),EPSG:4326})});
const text=(value,x,y,size=12,colour='.12 .24 .39')=>
  `${colour} rg BT /Caption ${size} Tf ${x} ${y} Td (${value.replace(/[()\\]/gu,'\\$&')}) Tj ET`;
const patch=(value,x,y,width,height)=>`${value} rg ${x} ${y} ${width} ${height} re f`;
const notes=[];
function appearance(body,box=[0,0,166,57]) {
  return add(stream('q\n'+body+'\nQ\n',{Type:n('XObject'),Subtype:n('Form'),FormType:1,
    BBox:box,Resources:defaultResources}));
}
function geoPoint(x,y) {
  const [x0,y0,x1,y1]=mapExtents;
  return [60.167+(y-y0)/(y1-y0)*.004,24.936+(x-x0)/(x1-x0)*.008];
}
function wrapRich(text) {
  return '<body xmlns="http://www.w3.org/1999/xhtml"><p><span style="font-weight:bold">'+text+'</span></p></body>';
}
function block(x,y) {return [x,y,x+166,y+57];}
function coordinates(x,y,local) {return local.map((value,index)=>value+(index%2?y:x));}
const css={blue:'.16 .46 .73',navy:'.10 .25 .44',teal:'.12 .50 .42',red:'.77 .24 .23',ochre:'.78 .53 .10'};
const swatch=css.blue+' RG '+'3 w 1 j 1 J ';
function cloudyEllipse() {
  const count=22;
  const point=(angle,enlarged=false)=>[83+(enlarged?56:50)*Math.cos(angle),28+(enlarged?27:23)*Math.sin(angle)]
    .map(value=>Number(value.toFixed(3))).join(' ');
  const step=2*Math.PI/count;
  const segments=[point(0)+' m'];
  for(let i=0;i<count;i++) {
    segments.push(`${point((i+.22)*step,true)} ${point((i+.78)*step,true)} ${point((i+1)*step)} c`);
  }
  return segments.join(' ')+' h';
}
const circle=cloudyEllipse();
const clippedSquare='30 9 106 42 re';
const curves='15 20 m 38 46 59 5 77 30 c 93 51 111 49 125 27 c 138 12 146 16 151 21 c';

const pagesDesign=[
  {heading:'Georeferenced geometry review',description:'Inspect the navigation and exclusion geometry.',rows:[
    {type:'Circle',label:'Buoy clearance circles',x:44,y:266,definition:()=>({BE:d({S:n('C'),I:1}),BS:d({W:3,S:n('S')}),IC:[.81,.89,.96]}),
      art:swatch+'.81 .89 .96 rg '+circle+' B',probe:[83,28,'.81 .89 .96'],generic:true},
    {type:'Square',label:'Loading zone boundaries',x:307,y:266,definition:()=>({Border:[0,0,3],IC:[.81,.89,.96]}),
      art:swatch+'.81 .89 .96 rg '+clippedSquare+' B',probe:[83,29,'.81 .89 .96'],generic:true},
    {type:'Polygon',label:'Restricted berth polygon',x:44,y:157,definition:(x,y)=>({Border:[0,0,3],IC:[.78,.92,.87],
      Vertices:coordinates(x,y,[20,12,112,8,145,34,93,49,28,39])}),
      art:css.teal+' RG .78 .92 .87 rg 3 w 20 12 m 112 8 l 145 34 l 93 49 l 28 39 l h B',probe:[83,27,'.78 .92 .87']},
    {type:'PolyLine',label:'Emergency service route',x:307,y:157,definition:(x,y)=>({Border:[0,0,4],LE:[n('None'),n('OpenArrow')],
      Vertices:coordinates(x,y,[17,16,49,31,108,31,150,40])}),
      art:css.teal+' RG 4 w 17 16 m 49 31 l 108 31 l 150 40 l S 139 28 m 150 40 l 135 45 l S',probe:[70,31,css.teal]},
    {type:'Ink',label:'Observed waterline trace',x:44,y:59,definition:(x,y)=>({Border:[0,0,3],
      InkList:[coordinates(x,y,[15,20,42,35,77,30,105,44,151,21])],
      Path: [[15,20],[38,46,59,5,77,30],[93,51,111,49,125,27],[138,12,146,16,151,21]].map(l=>coordinates(x,y,l))}),
      art:swatch+curves+' S',probe:[77,30,css.blue],generic:true},
    {type:'Line',label:'Proposed bearing line',x:307,y:59,definition:(x,y)=>({Border:[0,0,3],L:coordinates(x,y,[20,28,147,28]),LE:[n('None'),n('OpenArrow')],IT:n('LineArrow')}),
      art:swatch+'20 28 m 147 28 l S 135 19 m 147 28 l 135 37 l S',probe:[83,28,css.blue]},
  ]},
  {heading:'Geographic labels and corrections',description:'Apply markup to labels inside the same map viewport.',rows:[
    {type:'Highlight',label:'Retain navigation light',base:'Navigation light NR-1',x:44,y:266,quad:true,generic:true,art:patch('.96 .83 .27',15,22,136,18),
      probe:[147,32,'.96 .83 .27']},
    {type:'Underline',label:'Verify control point',base:'Control point CP-4',x:307,y:266,quad:true,generic:true,
      art:css.teal+' RG 3 w 15 23 m 151 23 l S',probe:[147,23,css.teal]},
    {type:'Squiggly',label:'Check preferred spelling',base:'Old pier East side',x:44,y:157,quad:true,generic:true,
      art:css.red+' RG 3 w 15 23 m 27 27 l 39 23 l 51 27 l 63 23 l 75 27 l 87 23 l 99 27 l 111 23 l 123 27 l 135 23 l 151 25 l S',
      probe:[87,23,css.red]},
    {type:'StrikeOut',label:'Remove mismatched alias',base:'Warehouse alley',x:307,y:157,quad:true,generic:true,
      art:css.red+' RG 3 w 15 31 m 151 31 l S',probe:[147,31,css.red]},
    {type:'Caret',label:'Insert the north marker',base:'Harbor access road',x:44,y:59,generic:true,definition:()=>({RD:[2,2,2,2],Sy:n('None')}),
      art:css.blue+' RG 3 w 39 17 m 48 36 l 59 17 l S',probe:[48,34,css.blue]},
    {type:'FreeText',label:'Permit desk callout',x:307,y:59,definition:(x,y)=>({DA:'/Caption 11 Tf 0 g',
      IT:n('FreeTextCallout'),CL:coordinates(x,y,[16,17,46,31]),LE:n('OpenArrow'),BE:d({S:n('S')}),
      Border:[0,0,2],Q:0,RD:[3,3,3,3]}),
      art:css.teal+' RG .81 .95 .89 rg 2 w 46 16 105 31 re B 16 17 m 46 31 l S '+text('Permit desk',61,26,11),
      probe:[138,25,'.81 .95 .89']},
  ]},
  {heading:'Survey review and supporting data',description:'Inspect approvals, discussion, survey files and a pending privacy mask.',rows:[
    {type:'Text',label:'Inspect the survey note',x:44,y:266,generic:true,discussion:true,definition:()=>({Open:false,Name:n('Note')}),
      art:css.navy+' RG .94 .87 .52 rg 2 w 20 7 47 41 re B 26 19 m 59 19 l 26 30 m 59 30 l S',probe:[42,10,'.94 .87 .52']},
    {type:'Stamp',label:'Approve landing survey',x:307,y:266,definition:()=>({Name:n('Approved'),IT:n('Stamp')}),
      art:css.teal+' RG .83 .94 .87 rg 3 w 14 9 137 39 re B '+text('APPROVED',30,21,18),
      probe:[140,30,'.83 .94 .87']},
    {type:'FileAttachment',label:'Attach original soundings',x:44,y:157,generic:true,
      definition:()=>({Name:n('Paperclip'),FS:attachment}),
      art:css.teal+' RG 4 w 32 13 m 32 39 l 32 49 58 49 58 39 c 58 16 l 58 7 37 7 37 16 c 37 33 l S',
      probe:[32,33,css.teal]},
    {type:'Redact',label:'Mask private survey label',base:'Private access code',x:307,y:157,quad:true,generic:true,
      definition:()=>({Border:[0,0,2],IC:[.18,.18,.18],OverlayText:'MASKED',Repeat:false,DA:'/Caption 11 Tf 1 g'}),
      art:css.red+' RG 3 w [5 3] 0 d 15 22 136 18 re S',probe:[15,30,css.red]},
  ]},
];
const csv=Buffer.from('feature,lat,lon,depth-m\nouter-berth,60.1684,24.941,3.5\n');
const embedded=add(stream(csv,{Type:n('EmbeddedFile'),Subtype:n('text/csv'),Params:d({Size:csv.length,ModDate:date})}));
const attachment=add(d({Type:n('Filespec'),F:'survey-soundings.csv',UF:'survey-soundings.csv',
  Desc:'Synthetic georeferenced sounding table',AFRelationship:n('Data'),EF:d({F:embedded,UF:embedded})}));
let popup,review,marked;
function mapBody(heading,description) {
  const commands=['1 g 0 0 580 476 re f','.08 .18 .31 rg 0 420 580 56 re f',text(heading,29,444,21,'1 1 1'),
    text(description,30,400,11),patch('.93 .96 .97',30,40,517,353),
  ];
  for(const y of [86,142,199,256,312,369]) commands.push(`.80 .87 .92 RG .8 w 31 ${y} m 546 ${y} l S`);
  for(const x of [97,171,245,319,393,467]) commands.push(`.80 .87 .92 RG .8 w ${x} 41 m ${x} 391 l S`);
  commands.push(text('WGS 84 - 60.167 to 60.171 N / 24.936 to 24.944 E',32,19,10));
  return commands;
}
for(const [index,{heading,description,rows}] of pagesDesign.entries()) {
  const page=pageRefs[index];
  const annots=[];
  const body=mapBody(heading,description);
  for(const item of rows) {
    const {type,label,x,y,generic,quad,base,discussion,art,probe,definition}=item;
    const rect=block(x,y);
    body.push(text(label,x,y+67,12));
    if(base) body.push(text(base,x+18,y+29,10));
    const annotation=add(null);
    const shape={
      Type:n('Annot'),Subtype:n(type),P:page,F:4,Rect:rect,Contents:label,NM:'geo-'+type,M:date,CreationDate:date,
      T:'Harbor review desk',Subj:'Hydrographic survey review',RC:wrapRich(label),
      C:quad?probe[2].split(' ').map(Number):[.16,.46,.73],ExData:d({Type:n('ExData'),Subtype:n('MarkupGeo')}),
      ...(generic?{IT:n(type)}:{}),...(type==='Highlight'?{BM:n('Multiply')}:{}),
      ...(quad?{QuadPoints:coordinates(x,y,[15,40,151,40,15,22,151,22])}:{}),
      ...(definition?.(x,y)??{}),AP:d({N:appearance(art)}),
    };
    if(discussion) {
      popup=add(d({Type:n('Annot'),Subtype:n('Popup'),P:page,Rect:[82,204,253,259],Parent:annotation,Open:false,
        NM:'harbor-survey-popup',M:date}));
      shape.Popup=popup;
      const state=(model,value,author)=>add(d({Type:n('Annot'),Subtype:n('Text'),P:page,Rect:[x+43,y+6,x+61,y+24],F:2,
        Contents:model+' '+value,T:author,M:date,CreationDate:date,IRT:annotation,RT:n('R'),
        StateModel:model,State:value,Name:n('Comment'),AP:d({N:appearance('0 0 1 rg 0 0 18 18 re f',[0,0,18,18])})}));
      review=state('Review','Accepted','Survey supervisor');
      marked=state('Marked','Marked','Harbor review desk');
      annots.push(popup,review,marked);
    }
    set(annotation,d(shape));
    annots.push(annotation);
    notes.push({type,page:index+1,object:annotation.objectNumber,rect,text:label,generic,
      point:geoPoint(x+83,y+28.5),probe:[x+probe[0],y+probe[1],probe[2]]});
  }
  const viewport=add(d({Type:n('Viewport'),BBox:mapExtents,Name:'Harbor synthetic survey frame',Measure:geographic}));
  set(page,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,...pageSize],Resources:defaultResources,
    VP:[viewport],Annots:annots,Contents:add(stream(body.join('\n')+'\n'))}));
}
set(pages,d({Type:n('Pages'),Count:pageRefs.length,Kids:pageRefs}));
set(root,d({Type:n('Catalog'),Pages:pages,Lang:'en-GB',Names:d({EmbeddedFiles:d({Names:['survey-soundings.csv',attachment]})})}));
const info=add(d({Title:'Harbor geographic markup and review atlas',CreationDate:date,
  Producer:'mokrew authored PDF annotation specimen'}));
const bytes=createPdfFile(objects,root,info,spec);
mkdirSync(out,{recursive:true});
writeFileSync(join(out,filename),bytes);
writeFileSync(join(out,'geo-review-source.json'),JSON.stringify({
  filename,version:spec,sha256:sha(bytes),pages:pageRefs.length,mapExtents,notes,
  review:{popup:popup.objectNumber,review:review.objectNumber,marked:marked.objectNumber,page:3},
  standards:[
    'https://www.iso.org/standard/75839.html','https://pdf-issues.pdfa.org/32000-2-2020/clause12.html',
    'https://pdfa.org/extensions/',
    'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=400',
  ],
},null,2)+'\n');
