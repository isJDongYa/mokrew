import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2]);
const assemblyOnly=process.argv[3]==='--assembly';
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME);
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const {writePdfWithFullCrossReference}=await load('document/pdfIncrementalUpdate.js');
const {buildPdfEncodingMaps}=await load('font/pdfEncodingMaps.js');
const {pdfGlyphWidth}=await load('font/pdfFontMetrics.js');
const name=value=>({kind:'name',value});
const dictionary=entries=>({kind:'dict',entries});
const stream=text=>({kind:'stream',dict:dictionary({}),data:Buffer.from(text)});
const cip=(type,values={})=>dictionary({
  Type:name('CIP4_'+type),
  ...Object.fromEntries(Object.entries(values).map(([key,value])=>['CIP4_'+key,value])),
});
const date='D:20261203102500Z';
const width=420;
const height=595;
const books=[];
const sources=[
  'https://www.cip4.org/print-automation/pdf-print-production-metadata',
  'https://www.iso.org/standard/74407.html',
  'https://cdn.standards.iteh.ai/samples/74407/a51d075836904bf6aedccdf21a1bab2f/ISO-21812-1-2019.pdf',
];

function text(value,x,y,size=14,style='F1',color='.11 .17 .22') {
  const printable=value.replace(/[\\()]/gu,'\\$&');
  return `${color.includes(' ') ? color+' rg' : color+' g'} BT /${style} ${size} Tf ${x} ${y} Td (${printable}) Tj ET`;
}

function contact({first,last,id,company,unit,channel}) {
  return cip('Contact',{
    DescriptiveName:id,
    ContactTypes:[name(channel)],
    Company:cip('Company',{OrganizationName:company,OrganizationalUnit:unit}),
    Person:cip('Person',{FirstName:first,FamilyName:last,FullName:first+' '+last,JobTitle:unit}),
    Address:cip('Address',{AddressUsage:name('Business'),AddressLines:['14 Example Quay',unit],
      CivicNumber:'14',City:'Port Sample',Country:'United States',CountryCode:name('US'),PostalCode:'00000',
      Region:'Example state',Street:'14 Example Quay',StreetName:'Example Quay'}),
    ComChannel:[cip('ComChannel',{ChannelType:name('Email'),ChannelUsage:[name('Business')],
      DescriptiveName:unit+' desk',Locator:channel.toLowerCase()+'@example.invalid'})],
  });
}

function lineLayout(role,title,body,index,details,accent) {
  return [
    '1 g 0 0 420 595 re f',
    `${accent} rg 0 500 420 95 re f`,
    text(role.toUpperCase(),40,557,11,'F2','1'),
    text(title,40,519,23,'F2','1'),
    '.89 .92 .94 rg 40 478 340 2 re f',
    ...body.flatMap(([heading,line],row)=>[
      text(heading,40,438-row*63,15,'F2'),
      text(line,40,414-row*63,12),
    ]),
    ...details,
    '.89 .92 .94 rg 40 43 340 1 re f',
    text('mokrew production proof',40,27,9,'F1','.36'),
    text(String(index+1).padStart(2,'0'),366,27,9,'F2','.36'),
  ].join('\n');
}

function pressMarks(kind) {
  if (kind==='side') return ['.13 .22 .29 RG 1.4 w 17 95 m 17 455 l S 11 196 m 23 196 l S 11 340 m 23 340 l S'];
  if (kind==='punch') return [`.19 .35 .46 RG 1.4 w ${[183,410].map(y=>`10 ${y} 14 14 re S`).join(' ')}`];
  return ['.18 .49 .54 rg 40 107 340 53 re f',text('Edition A / dockside routes',56,129,15,'F2','1')];
}

function componentArtwork(page,pageWidth,pageHeight,accent) {
  const margin=pageWidth>=220 ? 21 : 13;
  const header=Math.min(68,Math.max(37,Math.round(pageHeight*.20)));
  const titleSize=Math.min(20,Math.floor((pageWidth-2*margin)/(page.title.length*.6)));
  const bodySize=pageHeight<150 ? 8 : 11;
  const lineLimit=Math.floor((pageWidth-2*margin)/(bodySize*.51));
  const blocks=pageHeight<150 ? page.body.slice(0,1) : page.body;
  const artwork=[
    `1 g 0 0 ${pageWidth} ${pageHeight} re f`,
    `${accent} rg 0 ${pageHeight-header} ${pageWidth} ${header} re f`,
    text(page.role.toUpperCase(),margin,pageHeight-13,7,'F2','1'),
    text(page.title,margin,pageHeight-header+11,titleSize,'F2','1'),
    `.89 .92 .94 rg ${margin} ${pageHeight-header-6} ${pageWidth-2*margin} 1 re f`,
  ];
  let y=pageHeight-header-21;
  for (const [heading,description] of blocks) {
    artwork.push(text(heading,margin,y,bodySize+1,'F2'));
    y-=bodySize+4;
    const lines=[''];
    for (const word of description.split(' ')) {
      const last=lines.length-1;
      if (lines[last] && lines[last].length+word.length+1>lineLimit) lines.push(word);
      else lines[last]=(lines[last]+' '+word).trim();
    }
    for (const line of lines) {
      artwork.push(text(line,margin,y,bodySize));
      y-=bodySize+3;
    }
    y-=9;
  }
  artwork.push(text('Harbour Visitor Centre',margin,8,7,'F1','.35'));
  return artwork.join('\n');
}

function build(caseData) {
  function add(value=null) {
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  }
  const objects=[];
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const catalog=add(),pagesRoot=add(),partRoot=add(),job=add(),recipient=add();
  const pages=caseData.pages.map(()=>add());
  const leaves=caseData.groups.map(()=>add());
  function font(displayName,bounds,ascent,descent,capHeight,stem) {
    const fontName=name(displayName);
    const descriptor=add(dictionary({Type:name('FontDescriptor'),FontName:fontName,Flags:displayName==='Courier-Bold' ? 33 : 32,
      FontBBox:bounds,ItalicAngle:0,Ascent:ascent,Descent:descent,CapHeight:capHeight,StemV:stem}));
    const entries={Type:name('Font'),Subtype:name('Type1'),BaseFont:fontName,Encoding:name('WinAnsiEncoding')};
    const encoding=buildPdfEncodingMaps(new Map(),dictionary(entries));
    const metrics={displayName,subtype:'Type1',encodingGlyphNames:encoding.glyphNames,firstChar:32,widths:[],
      cidWidths:new Map(),defaultWidth:0};
    const widths=Array.from({length:95},(_,index)=>pdfGlyphWidth(metrics,index+32,String.fromCharCode(index+32)));
    return add(dictionary({...entries,FirstChar:32,LastChar:126,Widths:widths,FontDescriptor:descriptor}));
  }
  const fonts=dictionary({
    F1:font('Helvetica',[-166,-225,1000,931],718,-207,718,88),
    F2:font('Courier-Bold',[-113,-250,749,801],629,-157,562,106),
  });
  const intentSummary={};
  function intent(type,values) {
    const pointer=add(cip(type,values));
    (intentSummary[type]??=[]).push(pointer);
    return pointer;
  }
  const layout=caseData.groups.some(group=>!group.dimensions) ? intent('LayoutIntent',{
    Sides:name(caseData.pages.length>1 ? 'TwoSidedHeadToHead' : 'OneSided'),
    FinishedDimensions:[width,height,.5],SpreadType:name('SinglePage'),
  }) : undefined;
  const media=intent('MediaIntent',{Coating:name('Matte'),MediaColor:name('White'),MediaQuality:'Woodfree',
    MediaTypeDetails:name('Paper'),MediaColorDetails:'Neutral white',Weight:caseData.paper});
  const cover=caseData.cover ? intent('MediaIntent',{Coating:name('None'),MediaColor:name('White'),Weight:caseData.cover}) : media;
  const groupLayouts=caseData.groups.map(group=>group.dimensions ? intent('LayoutIntent',{
    Sides:name('OneSided'),FinishedDimensions:[...group.dimensions,.5],SpreadType:name('SinglePage'),
  }) : layout);
  const recordIntents={
    ProductType:name(caseData.product),
    ProductionIntent:intent('ProductionIntent',{PrintPreference:name('HighestQuality'),PrintProcess:[name('OffsetLithography')]}),
  };
  if (caseData.bind) {
    const stitch=caseData.bind==='SaddleStitch' ? 'SaddleStitching' : 'SideStitching';
    recordIntents.BindingIntent=intent('BindingIntent',{BindingSide:name('Left'),BindingType:name(caseData.bind),
      [stitch]:cip(stitch,{StitchNumber:2})});
  }
  if (caseData.bind==='SaddleStitch') {
    recordIntents.FoldingIntent=intent('FoldingIntent',{FoldCatalog:name('F4-1'),Orientation:name('Rotate0')});
    recordIntents.ColorIntent=intent('ColorIntent',{Coatings:[name('Matte')]});
  }
  if (caseData.kind==='punch') {
    recordIntents.HoleMakingIntent=intent('HoleMakingIntent',{HolePattern:[cip('HolePattern',{
      HoleReferenceEdge:name('Left'),Pattern:name('R2-generic')})]});
  }
  if (caseData.assembly) {
    const operation=caseData.assembly.operation;
    recordIntents.AssemblingIntent=intent('AssemblingIntent',{
      Container:leaves[0],[operation]:[cip(operation,{Child:leaves[1]})],
    });
  }
  const publisher=contact({first:'Morgan',last:'Example',id:'Production contact',company:'Example Harbour Press',
    unit:'Production',channel:'Author'});
  const receiver=contact({first:'Robin',last:'Sample',id:'Receiving contact',company:'Sample Harbour Library',
    unit:'Receiving',channel:'Recipient'});
  const rootDetails=cip('Root',{
    Metadata:cip('Metadata',{Conformance:['CIP4_IntentBase_2.0'],Creator:'mokrew synthetic prepress specimens',
      ModificationDate:date,JobID:name(caseData.id),ProjectID:name('HarbourSeries'),Author:publisher}),
    IntentSummary:cip('Intent',intentSummary),
  });
  set(job,dictionary({Type:name('DPart'),Parent:partRoot,DParts:[[recipient]],DPM:dictionary({CIP4_Root:rootDetails})}));
  set(recipient,dictionary({Type:name('DPart'),Parent:job,DParts:[leaves],DPM:dictionary({CIP4_Root:cip('Root',{
    DescriptiveName:caseData.title,...(caseData.assembly ? {} : {ExternalID:name(caseData.id)}),
    Recipient:cip('Recipient',{ExternalID:name('Receiving001'),Contact:receiver}),
    Production:cip('Production',{CopyCount:caseData.copies,DescriptiveName:'Print and finish the proofed product'}),
    Intent:cip('Intent',recordIntents),
  })})}));
  caseData.groups.forEach(({from,to,stock,dimensions},index)=>{
    const [pageWidth,pageHeight]=dimensions ?? [width,height];
    const intentDetails={LayoutIntent:groupLayouts[index],MediaIntent:stock==='cover' ? cover : media};
    const metadata={Intent:cip('Intent',intentDetails)};
    if (caseData.assembly && index===0) metadata.ExternalID=name(caseData.id+'-container-static');
    set(leaves[index],dictionary({Type:name('DPart'),Parent:recipient,Start:pages[from],End:pages[to],
      DPM:dictionary({CIP4_Root:cip('Root',metadata)})}));
    for (let page=from;page<=to;page++) {
      const design=caseData.pages[page];
      const {role,title,body}=design;
      const marks=caseData.assembly ? [text('Harbour edition / '+role,40,99,10,'F2')] : pressMarks(caseData.kind);
      const content=dimensions && (pageWidth!==width || pageHeight!==height)
        ? componentArtwork(design,pageWidth,pageHeight,caseData.accent)
        : lineLayout(role,title,body,page,marks,caseData.accent);
      const contents=add(stream(content));
      set(pages[page],dictionary({Type:name('Page'),Parent:pagesRoot,MediaBox:[0,0,pageWidth,pageHeight],
        TrimBox:[0,0,pageWidth,pageHeight],DPart:leaves[index],Contents:contents,Resources:dictionary({Font:fonts})}));
    }
  });
  set(partRoot,dictionary({Type:name('DPartRoot'),DPartRootNode:job,RecordLevel:1}));
  set(pagesRoot,dictionary({Type:name('Pages'),Count:pages.length,Kids:pages}));
  set(catalog,dictionary({Type:name('Catalog'),Pages:pagesRoot,DPartRoot:partRoot,
    Extensions:dictionary({GTSm:dictionary({Type:name('DeveloperExtensions'),BaseVersion:name('1.7'),ExtensionLevel:1,
      URL:'https://www.iso.org/standard/74407.html'})})}));
  const info=add(dictionary({Title:caseData.title,CreationDate:date}));
  const id={kind:'hex-bytes',data:createHash('sha256').update(caseData.id).digest().subarray(0,16)};
  const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[id,id]},'2.0');
  const filename=caseData.id+'.pdf';
  writeFileSync(join(output,filename),bytes);
  books.push({filename,sha256:createHash('sha256').update(bytes).digest('hex'),title:caseData.title,
    version:'2.0',copies:caseData.copies,product:caseData.product,pageTitles:caseData.pages.map(page=>page.title),
    groups:caseData.groups.map(({from,to,stock,dimensions})=>({from:from+1,to:to+1,weight:stock==='cover' ? caseData.cover : caseData.paper,
      ...(dimensions ? {dimensions} : {})})),...(caseData.assembly ? {assembly:caseData.assembly.operation} : {}),
    recipient:'Receiving001',scope:'PDF 2.0 DPart links and explicit ISO 21812-1 developer declaration'});
}

mkdirSync(output,{recursive:true});
if (!assemblyOnly) {
build({id:'harbour-saddle-booklet',title:'Harbour walking booklet',kind:'booklet',product:'Booklet',
  bind:'SaddleStitch',copies:80,paper:120,cover:200,accent:'.10 .36 .38',
  groups:[{from:0,to:0,stock:'cover'},{from:1,to:2,stock:'body'},{from:3,to:3,stock:'cover'}],
  pages:[
    {role:'Front cover / 200 gsm',title:'Harbour walking booklet',body:[['Quayside edition','Four pages for the waterfront information point.'],['Finishing','Fold once and saddle stitch the centre spread.']]},
    {role:'Inside front / 120 gsm',title:'From the ferry landing',body:[['East Quay','Start at the public dock beside the ticket office.'],['Walking route','Follow the water to the first footbridge.']]},
    {role:'Inside back / 120 gsm',title:'Across the footbridge',body:[['Old basin','Turn left and stay beside the granite wall.'],['Return','Come back along the same marked harbour path.']]},
    {role:'Back cover / 200 gsm',title:'Visitor information',body:[['Receiving desk','Sample Harbour Library, attention Receiving.'],['Print quantity','80 folded and saddle-stitched booklets.']]},
  ]});
build({id:'harbour-side-stitched-field-guide',title:'Harbour inspection guide',kind:'side',product:'Brochure',
  bind:'SideStitch',copies:35,paper:140,accent:'.24 .30 .45',
  groups:[{from:0,to:1,stock:'body'}],
  pages:[
    {role:'Front / side stitched',title:'Harbour inspection guide',body:[['Before departure','Check the access gates at the west basin.'],['Binding margin','Allow two staples inside the marked left edge.']]},
    {role:'Back / side stitched',title:'Inspection notes',body:[['Record findings','Mark any loose panels along the walking route.'],['Distribution','Supply 35 finished duplex copies to Receiving.']]},
  ]});
build({id:'harbour-punched-reference',title:'Harbour desk reference',kind:'punch',product:'Letter',
  copies:24,paper:170,accent:'.29 .36 .25',groups:[{from:0,to:0,stock:'body'}],
  pages:[
    {role:'Single-sided / punched',title:'Harbour desk reference',body:[['Weather board','Check wind and tide notices before opening.'],['Finishing','Two left-edge holes for the desk ring binder.'],['Print quantity','24 sheets on 170 gsm neutral white stock.']]},
  ]});
}
if (assemblyOnly) {
  const assemblies=[
    {id:'slot-display',operation:'AssemblyItem',product:'Poster',title:'Harbour display panel',accessory:'Stand-up support',
      dimensions:[234,288],instruction:'Lock the printed support into the rear slots.',
      component:'Two fastening tabs at the bottom of the display support.'},
    {id:'glued-insert',operation:'BindIn',product:'Brochure',title:'Ferry timetable brochure',accessory:'Timetable insert',
      dimensions:[240,420],instruction:'Glue the insert inside the left-hand cover.',
      component:'Leave the left edge clear for the narrow glue strip.'},
    {id:'loose-insert',operation:'BlowIn',product:'Booklet',title:'Harbour event programme',accessory:'Programme update',
      dimensions:[250,350],instruction:'Slip the update card loosely inside the front cover.',
      component:'The evening harbour walk now leaves at 18:30.'},
    {id:'affixed-label',operation:'StickOn',product:'Box',title:'Harbour gift box panel',accessory:'Gift box label',
      dimensions:[170,110],instruction:'Affix the separately printed label in the front panel.',
      component:'A gift from the Harbour Visitor Centre.'},
  ];
  for (const item of assemblies) build({
    id:'harbour-'+item.id,title:item.title,product:item.product,copies:25,paper:180,cover:250,
    accent:'.15 .34 .44',assembly:{operation:item.operation},
    groups:[{from:0,to:0,stock:'cover',dimensions:[420,595]},{from:1,to:1,stock:'body',dimensions:item.dimensions}],
    pages:[
      {role:'Finished container face',title:item.title,body:[['Harbour Visitor Centre','Original printed face of the assembly container.'],
        ['Assembly instruction',item.instruction]]},
      {role:'Separate printed component',title:item.accessory,body:[['Printed face',item.component],
        ['Finishing instruction',item.instruction]]},
    ],
  });
}
writeFileSync(join(output,'fixture-source.json'),JSON.stringify({sources,books},null,2)+'\n');
