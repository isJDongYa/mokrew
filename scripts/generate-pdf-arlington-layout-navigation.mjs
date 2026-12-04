import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
const out=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-layout-navigation');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(body,keys={})=>({kind:'stream',dict:d(keys),data:Buffer.from(body)});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const records=[];
const date='D:20261203193700Z';
const metrics=[
  278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
  556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,
  1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,
  667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,
  333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,
  556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,
];
const text=(value,x,y,size=12,color='.13 .25 .36')=>`${color} rg BT /F1 ${size} Tf ${x} ${y} Td (${value.replace(/[\\()]/gu,'\\$&')}) Tj ET`;
const bodyFont=(add,version)=>{
  const modern=version==='2.0';
  const descriptor=modern?add(d({Type:n('FontDescriptor'),FontName:n('Helvetica'),Flags:32,FontBBox:[-166,-225,1000,931],
    ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88})):null;
  return add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding'),
    ...(modern?{FirstChar:32,LastChar:126,Widths:metrics,FontDescriptor:descriptor}:{})}));
};
function build(filename,title,version,create){
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const catalog=add(null),pageTree=add(null),page=add(null),font=bodyFont(add,version);
  const spec=create({add,set,page,font});
  const artwork=spec.marked?spec.content:[
    '1 g 0 0 480 310 re f','.10 .19 .31 rg 0 252 480 58 re f',text(title,29,277,22,'1 1 1'),
    ...spec.content,text('Harbor surveying archive',28,19,9),
  ];
  set(page,d({Type:n('Page'),Parent:pageTree,MediaBox:[0,0,480,310],Resources:d({Font:d({F1:font}),...spec.resources}),
    Contents:add(stream(artwork.join('\n')+'\n')),...spec.page}));
  set(pageTree,d({Type:n('Pages'),Kids:[page],Count:1,...spec.tree}));
  set(catalog,d({Type:n('Catalog'),Pages:pageTree,...spec.catalog}));
  const info=add(d({Title:title,CreationDate:date,Producer:'mokrew authored PDF structure and page witness'}));
  const bytes=createPdfFile(objects,catalog,info,version);
  writeFileSync(join(out,filename),bytes);
  records.push({filename,title,version,sha256:sha(bytes),...spec.evidence});
}
mkdirSync(out,{recursive:true});

const attribute=(owner,values)=>d({O:n(owner),...values});
build('pdf-survey-qualified-layout-v20.pdf','Survey handover checklist','2.0',({add,set,page})=>{
  const root=add(null),head=add(null);
  const namespace=add(d({Type:n('Namespace'),NS:'http://iso.org/pdf2/ssn'}));
  const namedOwner=add(d({Type:n('Namespace'),NS:'https://example.invalid/harbor-survey/attributes'}));
  const elements=[],art=['/Artifact BMC 1 g 0 0 480 310 re f .10 .19 .31 rg 0 252 480 58 re f EMC'];
  const indirect=(ref)=>{elements.push(ref);return elements.length-1;};
  const records=new Map();
  const tag=(parent,type,attrs={},paint=undefined)=>{
    const entries={Type:n('StructElem'),S:n(type),NS:namespace,P:parent,Pg:page,...attrs};
    const ref=add(d(entries));
    records.set(ref.objectNumber,entries);
    if(paint!==undefined) {
      const mcid=indirect(ref);
      entries.K=mcid;
      art.push(`/${type} <</MCID ${mcid}>> BDC\n${paint}\nEMC`);
    }
    return ref;
  };
  const children=(parent,kids)=>{records.get(parent.objectNumber).K=kids;};
  const header=tag(head,'H1',{},text('Survey handover checklist',29,277,22,'1 1 1'));
  const table=tag(head,'Table');
  const row=tag(table,'TR');
  const style=attribute('Layout',{BackgroundColor:[.82,.91,.94],BorderColor:[.16,.49,.58],
    BorderStyle:n('Solid'),BorderThickness:2,Padding:[8,8,8,8],BlockAlign:n('Middle'),TBorderStyle:n('Solid'),TPadding:[8,8,8,8]});
  const cell=tag(row,'TH',{A:style},
    'q .82 .91 .94 rg .16 .49 .58 RG 2 w 34 195 310 42 re B Q\n'+text('North berth sounding register',46,211,13));
  const vertical=tag(head,'P',{A:attribute('Layout',{WritingMode:n('TbRl'),GlyphOrientationVertical:90})},
    'q 0 1 -1 0 420 164 cm '+text('North berth',0,0,15)+' Q');
  children(row,[cell]); children(table,[row]);
  const list=(first,rowY,previous)=>{
    const role=attribute('List',{ListNumbering:n('Decimal'),...(previous?{ContinuedList:true,ContinuedFrom:'survey-checks'}:{})});
    const listing=tag(head,'L',{ID:first?'survey-checks':'survey-continuation',A:role,...(previous?{Ref:[previous]}:{})});
    const li=tag(listing,'LI');
    const label=tag(li,'Lbl',{},text(first?'1.':'2.',40,rowY,13));
    const note=tag(li,'LBody',{},text(first?'Verify tide correction':'Archive depth checks',63,rowY,13));
    children(li,[label,note]); children(listing,[li]);
    return listing;
  };
  const first=list(true,151);
  const line=tag(head,'P',{A:attribute('NSO',{NS:namedOwner,SurveyDesk:'North berth'}),PhoneticAlphabet:n('ipa'),Phoneme:'nɔːθ bɜːθ'},
    text('North berth',40,113,12));
  const second=list(false,76,first);
  const data=Buffer.from('task,status\narchive depth checks,complete\n');
  const dataStream=add(stream(data,{Type:n('EmbeddedFile'),Subtype:n('text/csv'),Params:d({Size:data.length,ModDate:date})}));
  const file=add(d({Type:n('Filespec'),F:'survey-archive.csv',UF:'survey-archive.csv',Desc:'Supporting survey check',
    AFRelationship:n('Data'),EF:d({F:dataStream,UF:dataStream})}));
  records.get(second.objectNumber).AF=[file];
  set(head,d({Type:n('StructElem'),S:n('Document'),P:root,NS:namespace,Pg:page,
    K:[header,table,vertical,first,line,second]}));
  set(root,d({Type:n('StructTreeRoot'),K:head,Namespaces:[namespace,namedOwner],
    IDTree:add(d({Names:['survey-checks',first,'survey-continuation',second]})),
    ParentTree:add(d({Nums:[0,elements]})),ParentTreeNextKey:1}));
  return {marked:true,content:art,page:{StructParents:0,Tabs:n('S')},
    catalog:{StructTreeRoot:root,MarkInfo:d({Marked:true}),Lang:'en-GB'},
    evidence:{refs:{cell:cell.objectNumber,first:first.objectNumber,second:second.objectNumber,line:line.objectNumber}}};
});

build('pdf-survey-layer-membership-v17.pdf','Survey review layers','1.7',({add})=>{
  const baseline=add(d({Type:n('OCG'),Name:'Base depth survey',Intent:n('View')}));
  const details=add(d({Type:n('OCG'),Name:'Survey depth detail',Intent:n('View'),
    Usage:d({CreatorInfo:d({Creator:'mokrew survey archive',Subtype:n('Technical')})})}));
  const annotated=add(d({Type:n('OCG'),Name:'Correction warning',Intent:n('View')}));
  const any=add(d({Type:n('OCMD'),OCGs:[details,annotated],P:n('AnyOn')}));
  const ve=add(d({Type:n('OCMD'),OCGs:[details,annotated],P:n('AnyOn'),VE:[n('And'),details,[n('Not'),annotated]]}));
  const patch=(oc,colour)=>add(stream(colour+' rg 0 0 371 36 re f\n',
    {Type:n('XObject'),Subtype:n('Form'),FormType:1,BBox:[0,0,371,36],Resources:d({}),OC:oc}));
  const policyArt=patch(any,'.15 .51 .69'), expressionArt=patch(ve,'.13 .59 .34');
  return {catalog:{OCProperties:d({OCGs:[baseline,details,annotated],D:d({Name:'Original survey review',Creator:'mokrew survey archive',
    Intent:n('View'),BaseState:n('OFF'),ON:[baseline,details],Locked:[baseline],Order:[baseline,details,annotated]})})},
    resources:{Properties:d({Background:baseline}),XObject:d({AnyReview:policyArt,VerifiedReview:expressionArt})},content:[
      text('A locked base survey remains visible in both review states.',40,224),
      '/OC /Background BDC .89 .93 .96 rg 39 70 403 115 re f EMC',
      'q 1 0 0 1 54 128 cm /AnyReview Do Q',
      'q 1 0 0 1 54 81 cm /VerifiedReview Do Q',
      text('Blue: any review. Green: depth review without a warning.',40,49,11),
    ],evidence:{refs:{baseline:baseline.objectNumber,details:details.objectNumber,annotated:annotated.objectNumber,any:any.objectNumber,ve:ve.objectNumber}}};
});

const xmp=`<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:description><rdf:Alt><rdf:li xml:lang="x-default">Painted harbor inset used in print and view</rdf:li></rdf:Alt></dc:description></rdf:Description></rdf:RDF></x:xmpmeta>
<?xpacket end="w"?>`;
build('pdf-survey-rotated-layout-v17.pdf','Rotated chart and print boxes','1.7',({add,font})=>{
  const bytes=Buffer.from('.19 .56 .69 rg 0 0 176 79 re f\n'+text('Harbor chart inset',16,36,15,'1 1 1')+'\n');
  const piece=add(d({LastModified:date,Private:'Inset generated from the surveyed berth geometry'}));
  const form=add(stream(deflateSync(bytes),{Type:n('XObject'),Subtype:n('Form'),FormType:1,Matrix:[1,0,0,1,0,0],BBox:[0,0,176,79],
    Resources:d({Font:d({F1:font})}),Metadata:add(stream(xmp,{Type:n('Metadata'),Subtype:n('XML')})),
    PieceInfo:d({Echo_Survey:piece}),LastModified:date,Filter:n('FlateDecode'),DecodeParms:d({Predictor:1}),DL:bytes.length}));
  return {
    tree:{Rotate:90},page:{CropBox:[16,12,464,296],TrimBox:[26,22,454,286],BleedBox:[21,17,459,291],ArtBox:[31,27,449,281],
      Trans:d({S:n('Split'),D:0.4,Dm:n('V'),M:n('O')})},
    catalog:{ViewerPreferences:d({ViewArea:n('CropBox'),ViewClip:n('ArtBox'),PrintArea:n('TrimBox'),PrintClip:n('BleedBox')})},
    resources:{XObject:d({Harbor:form})},content:[
      text('The page inherits a quarter turn from its page tree.',38,228),
      'q 1 0 0 1 49 92 cm /Harbor Do Q',
      'q 1 0 0 1 251 92 cm /Harbor Do Q',
      text('Both instances call the same compressed form resource.',38,64,11),
    ],evidence:{refs:{form:form.objectNumber}}};
});

build('pdf-survey-legacy-form-identity-v12.pdf','Registered blueprint form','1.2',({add,font})=>{
  const form=add(stream('.18 .52 .65 rg 0 0 295 91 re f\n'+text('Original blueprint insert',11,40,14,'1 1 1')+'\n',
    {Type:n('XObject'),Subtype:n('Form'),Name:n('Blueprint'),FormType:1,Matrix:[1,0,0,1,0,0],BBox:[0,0,295,91],
      Resources:d({Font:d({F1:font})}),XUID:[1000000,1906,713]}));
  return {resources:{XObject:d({Blueprint:form})},content:[
    text('The reference form has an XUID in a historical PDF 1.2 file.',40,224),
    'q 1 0 0 1 57 97 cm /Blueprint Do Q',
    text('The archival form stream draws both colour and text.',40,69),
  ],evidence:{refs:{form:form.objectNumber}}};
});
writeFileSync(join(out,'layout-navigation-source.json'),JSON.stringify({records,standards:[
  'https://www.iso.org/standard/51502.html','https://www.iso.org/standard/75839.html',
  'https://pdf-issues.pdfa.org/32000-2-2020/clause14.html',
  'https://pdfa.org/download-area/cheat-sheets/StructureAttributes.pdf',
  'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=231',
  'https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=372',
]},null,2)+'\n');
