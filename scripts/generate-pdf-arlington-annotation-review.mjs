import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const out=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-annotation-review');
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdfFile,createPdfIncrementalUpdate}=await load('document/pdfIncrementalUpdate.js');
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(body,entries={})=>({kind:'stream',dict:d(entries),data:Buffer.from(body)});
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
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
const records=[];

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

function createFixture(version,name,sheets) {
  const modern=version==='2.0';
  const objects=[];
  const reserve=()=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value:null}); return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value; return ref};
  const add=value=>set(reserve(),value);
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
      const rectangle=[x,y,x+128,y+62], right=x+120, top=y+52;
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
  const source=createPdfFile(objects,root,info,version);
  const fileId=Buffer.from(digest(source).slice(0,32),'hex').toString('latin1');
  const final=createPdfIncrementalUpdate(parsePdfDocumentModel(source),{objects:[],trailerEntries:{ID:[fileId,fileId]}});
  writeFileSync(join(out,name),final);
  records.push({name,version,sha256:digest(final),annotations:inventory});
}

mkdirSync(out,{recursive:true});
createFixture('2.0','pdf20-east-siding-review.pdf',layouts);
createFixture('1.7','pdf17-east-siding-review.pdf',[layouts[0],layouts[2]]);
writeFileSync(join(out,'manifest.json'),JSON.stringify(records,null,2)+'\n');
