import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const test1=resolve(process.env.MOKREW_PDF_FIXTURES??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[2]??join(test1,'arlington-v002-media'));
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const {parsePdfDocumentModel}=await import(pathToFileURL(join(runtime,'document/pdfDocumentModel.js')).href);
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const unicode=value=>({kind:'hex-bytes',data:Buffer.concat([Buffer.from([254,255]),Buffer.from(value,'utf16le').swap16()])});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const text=(value,x,y,size=12)=>'.08 .18 .26 rg BT /Body '+size+' Tf '+x+' '+y+' Td ('+value.replace(/[\\()]/gu,'\\$&')+') Tj ET\n';
const rect=(color,x,y,width,height)=>color+' rg '+[x,y,width,height].join(' ')+' re f\n';
const version='2.0', width=560,height=388;
const headers=['Media playback profiles','Action continuation map','Embedded route and article',
  'Review and print','Independent composition targets'];

function author(title) {
  const objects=[];
  const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const stream=(bytes,entries={})=>add({kind:'stream',dict:d(entries),data:Buffer.from(bytes)});
  const root=add(null), pages=add(null);
  const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}));
  const resources=d({Font:d({Body:font})});
  const ap=(message,w,h,color)=>stream(rect(color,0,0,w,h)+(message?text(message,8,Math.round(h/2)-4,10):''),
    {Type:n('XObject'),Subtype:n('Form'),FormType:1,BBox:[0,0,w,h],Resources:resources});
  const attachment=(file,bytes,mime,relationship='Supplement')=>{
    const payload=stream(deflateSync(bytes),{Type:n('EmbeddedFile'),Subtype:n(mime),Filter:n('FlateDecode'),
      Params:d({Size:Buffer.byteLength(bytes),ModDate:'D:20261203090000Z'})});
    const childId=mime==='application/pdf' ? parsePdfDocumentModel(bytes).trailer.entries.ID : undefined;
    return add(d({Type:n('Filespec'),F:file,UF:file,EF:d({F:payload,UF:payload}),AFRelationship:n(relationship),
      ...(childId ? {ID:childId.map(value=>({kind:'hex-bytes',data:Buffer.from(value,'latin1')}))} : {})}));
  };
  const draw=(page,heading,body,fields={})=>{
    const background=rect('.96 .97 .99',0,0,width,height)+text(heading,32,346,23)+rect('.30 .61 .64',32,330,496,3);
    set(page,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,width,height],Resources:resources,
      Contents:stream(background+body),...fields}));
  };
  const template=(ref,heading,body)=>set(ref,d({Type:n('Template'),MediaBox:[0,0,width,height],
    Resources:resources,Contents:stream(text(heading,32,346,23)+body)}));
  const finish=(kids,catalog={})=>{
    set(pages,d({Type:n('Pages'),Kids:kids,Count:kids.length}));
    set(root,d({Type:n('Catalog'),Pages:pages,Lang:'en-US',...catalog}));
    return createPdfFile(objects,root,add(d({Title:title,Producer:'mokrew test1'})),version);
  };
  return {add,set,stream,ap,attachment,draw,template,finish,resources};
}

function child(title, bodyColor, parentPayload) {
  const builder=author(title);
  const page=builder.add(null), details=builder.add(null);
  const embedded=parentPayload ? builder.attachment('terminal.pdf',parentPayload,'application/pdf') : undefined;
  builder.draw(page,title,text('First page',32,282)+rect(bodyColor,32,130,136,100));
  builder.draw(details,title+' destination',text('Controlled final destination',32,282)+rect(bodyColor,32,130,136,100));
  return builder.finish([page,details],{...(embedded?{AF:[embedded]}:{}),Names:d({
    Dests:builder.add(d({Names:['destination',d({D:[details,n('Fit')]})]})),
    ...(embedded?{EmbeddedFiles:builder.add(d({Names:['terminal.pdf',embedded]}))}:{}),
  })});
}

mkdirSync(output,{recursive:true});
const ffmpeg=['-v','error','-y','-f','lavfi','-i','color=c=0xd56151:s=160x88:r=30:d=1.2',
  '-f','lavfi','-i','color=c=0x4ba783:s=160x88:r=30:d=1.2',
  '-filter_complex','[0:v][1:v]concat=n=2:v=1:a=0[v]','-map','[v]',
  '-c:v','libx264','-pix_fmt','yuv420p','-movflags','+frag_keyframe+empty_moov','-threads','1',
  '-f','mp4','pipe:1'];
const clip=execFileSync('ffmpeg',ffmpeg,{maxBuffer:4*1024*1024,timeout:30000});
const terminal=child('Inspection terminal','.13 .62 .38');
const branch=child('Inspection branch','.21 .38 .69',terminal);
const a=author('Marine inspection media and navigation');
const {add,set,stream,ap,attachment,draw,template,finish,resources}=a;
const [p1,p2,p3,p4,p5]=headers.map(()=>add(null));
const pages=[p1,p2,p3,p4,p5];
const action=(subtype,fields)=>add(d({Type:n('Action'),S:n(subtype),...fields}));
const annot=(subtype,page,rect,fields)=>add(d({Type:n('Annot'),Subtype:n(subtype),P:page,F:4,Rect:rect,...fields}));
const link=(page,x,y,label,act,extra={})=>annot('Link',page,[x,y,x+153,y+30],{Contents:label,A:act,
  AP:d({N:ap(label,153,30,'.60 .80 .85')}),...extra});
const file=attachment('inspection.mp4',clip,'video/mp4');
const follow=action('GoTo',{D:[p3,n('Fit')]});
const localScript='void 0;';
const timed=d({Type:n('MediaDuration'),S:n('T'),T:d({Type:n('Timespan'),S:n('S'),V:.62})});
const clipSource=(extra={})=>add(d({Type:n('MediaClip'),S:n('MCD'),N:'Inspection recording',
  D:file,CT:'video/mp4',P:d({TF:'TEMPNEVER'}),...extra}));
const baseClip=clipSource();
const requiresBase=clipSource({MH:d({BU:'https://example.invalid/legacy-media/'})});
const liveSpec=add(d({Type:n('Filespec'),FS:n('URL'),V:true,F:'https://example.invalid/live/inspection.mp4'}));
const liveClip=clipSource({D:liveSpec,N:'Live inspection feed'});
const player=d({Type:n('MediaPlayers'),MU:[d({Type:n('MediaPlayerInfo'),
  PID:d({Type:n('SoftwareIdentifier'),U:'vnd.adobe.swname:ADBE_QuickTime',L:[7,6],H:[7,8],HI:false})})]});
const floating=d({Type:n('MediaScreenParams'),MH:d({W:0,F:d({Type:n('FWParams'),D:[230,142],RT:1,P:4,T:true,UC:true,R:0,
  TT:['en-US','Inspection playback']})})});
const rendition=(name,source,params)=>add(d({Type:n('Rendition'),S:n('MR'),N:unicode(name),C:source,
  P:d({Type:n('MediaPlayParams'),...params}),SP:floating}));
const chosen=rendition('Inspection replay',baseClip,{BE:d({A:true,D:timed,RC:2.5}),MH:d({F:2})});
const paused=rendition('Initially paused',baseClip,{BE:d({A:false,RC:1})});
const requiredBase=rendition('Requires a base URL',requiresBase,{});
const requiredPlayer=rendition('Requires another player',baseClip,{PL:player});
const live=rendition('Volatile live feed',liveClip,{});
const selector=add(d({Type:n('Rendition'),S:n('SR'),N:unicode('Choose a playable profile'),R:[requiredBase,requiredPlayer,live,chosen]}));
const screenRefs={};
function screen(key,x,y,label,media,withScript=false) {
  const ref=add(null);
  const fields={AN:ref,R:media,OP:0,...(withScript?{JS:localScript,Next:follow}:{})};
  set(ref,d({Type:n('Annot'),Subtype:n('Screen'),P:p1,Rect:[x,y,x+230,y+39],F:4,T:label,
    NM:key,Contents:label,AP:d({N:ap(label,230,39,'.65 .85 .80')}),A:action('Rendition',fields)}));
  screenRefs[key]=ref;
  return ref;
}
const screens=[screen('selector',32,248,'Automatic from selected profile',selector,true),
  screen('paused',298,248,'Initially paused profile',paused)];
const branchSpec=attachment('branch.pdf',branch,'application/pdf');
const attach=annot('FileAttachment',p3,[34,152,62,180],{NM:'inspection-branch-file',Contents:'Inspection branch',
  FS:branchSpec,Name:n('Paperclip'),AP:d({N:ap('',28,28,'.22 .54 .68')})});
const targetTail=add(d({R:n('C'),N:'terminal.pdf'}));
const targetMiddle=add(d({R:n('C'),N:'terminal.pdf',T:add(d({R:n('P'),T:targetTail}))}));
const target=add(d({R:n('C'),P:'origin',A:'inspection-branch-file',T:targetMiddle}));
const goEmbedded=link(p3,72,151,'Open terminal page',action('GoToE',{D:'destination',T:target}));
const formerUri=action('URI',{URI:'https://example.invalid/old-inspection',Next:follow});
const goLocal=link(p3,257,151,'Open local action map',action('GoTo',{D:[p2,n('Fit')]}),{PA:formerUri});
const thread=add(null), bead1=add(null),bead2=add(null);
set(bead1,d({Type:n('Bead'),T:thread,N:bead2,V:bead2,P:p3,R:[32,252,500,302]}));
set(bead2,d({Type:n('Bead'),T:thread,N:bead1,V:bead1,P:p4,R:[32,248,500,307]}));
const xmp=`<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Inspection article</rdf:li></rdf:Alt></dc:title><dc:creator><rdf:Seq><rdf:li>Harbour laboratory</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta>
<?xpacket end="w"?>`;
const threadMetadata=stream(xmp,{Type:n('Metadata'),Subtype:n('XML')});
set(thread,d({Type:n('Thread'),F:bead1,I:d({Title:'Inspection article',Author:'Harbour laboratory'}),Metadata:threadMetadata}));

const volume=16000;
const raw=Buffer.alloc(volume*2);
for(let index=0;index<volume;index++) raw.writeInt16BE(Math.round(13000*Math.sin(index*2*Math.PI*440/volume)),index*2);
const sound=stream(deflateSync(raw),{Type:n('Sound'),R:volume,C:1,B:16,E:n('Signed'),Filter:n('FlateDecode')});
const soundAnnot=annot('Sound',p4,[266,161,414,193],{Name:n('Speaker'),Sound:sound,Contents:'Inspection tone',
  AP:d({N:ap('Inspection tone',148,32,'.68 .84 .93')})});
const movie=annot('Movie',p2,[350,42,515,78],{T:'Inspection playback',Contents:'Legacy movie by named target',
  Movie:d({F:file,Aspect:[160,88],Poster:true}),A:d({Start:[24,30],Duration:[27,30],Mode:n('Once'),ShowControls:true}),
  AP:d({N:ap('Legacy movie',165,36,'.68 .84 .93')})});
const richInstance=add(d({Type:n('RichMediaInstance'),Subtype:n('Video'),Asset:file}));
const richConfiguration=add(d({Type:n('RichMediaConfiguration'),Subtype:n('Video'),Name:'Inspection video',Instances:[richInstance]}));
const rich=annot('RichMedia',p2,[158,42,326,78],{Contents:'Rich media video review',
  RichMediaContent:add(d({Type:n('RichMediaContent'),Assets:add(d({Names:['inspection.mp4',file]})),Configurations:[richConfiguration]})),
  RichMediaSettings:d({Type:n('RichMediaSettings'),Activation:d({Condition:n('XA'),Configuration:richConfiguration,
    Presentation:d({Type:n('RichMediaPresentation'),Style:n('Embedded'),PassContextClick:false})}),
    Deactivation:d({Type:n('RichMediaDeactivation'),Condition:n('XD')})}),
  AP:d({N:ap('Rich video',168,36,'.68 .84 .93')})});
const geometry=readFileSync(join(test1,'arlington-classic-3d/gauge-pyramid-static.u3d'));
const view=add(d({Type:n('3DView'),XN:'Parallel inspection',IN:'parallel',MS:n('M'),C2W:[1,0,0,0,1,0,0,0,1,2,.6,-20],CO:20,
  P:d({Subtype:n('O'),CS:n('ANF'),OS:1,OB:n('Min')})}));
const model=stream(geometry,{Type:n('3D'),Subtype:n('U3D'),VA:[view],DV:view});
const modelAnnot=annot('3D',p2,[32,42,135,78],{'3DD':model,'3DV':view,AP:d({N:ap('3D profile',103,36,'.68 .84 .93')})});
const partRoot=add(null), rootNode=add(null), part1=add(null), part2=add(null);
set(partRoot,d({Type:n('DPartRoot'),DPartRootNode:rootNode,NodeNameList:[n('Report'),n('Section')],RecordLevel:1}));
set(rootNode,d({Type:n('DPart'),Parent:partRoot,DParts:[[part1,part2]]}));
set(part1,d({Type:n('DPart'),Parent:rootNode,Start:p1,End:p2,DPM:d({Title:'Playback and actions'})}));
set(part2,d({Type:n('DPart'),Parent:rootNode,Start:p3,End:p5,DPM:d({Title:'Review material'})}));
const reviewFdf=Buffer.from('%FDF-1.2\n1 0 obj\n<< /FDF << /Fields [<< /T (InspectionStatus) /V (Reviewed) >>] >> >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n');
const reviewSpec=attachment('inspection-review.fdf',reviewFdf,'application/vnd.adobe.fdf','Data');
const widget=annot('Widget',p4,[32,161,225,193],{FT:n('Tx'),T:'InspectionStatus',TU:'Inspection status',V:'Pending',DV:'Pending',
  Ff:0,DA:'/Body 11 Tf 0 g',AP:d({N:ap('Pending',193,32,'.83 .91 .89')})});
const printMark=annot('Watermark',p4,[0,0,148,29],{F:36,Contents:'Printed review record',
  FixedPrint:d({Type:n('FixedPrint'),Matrix:[1,0,0,1,0,0],H:.62,V:.21}),
  AP:d({N:ap('Printed review record',148,29,'.86 .70 .43')})});
const actionCases=[
  ['Script',action('JavaScript',{JS:localScript,Next:follow})],
  ['3D view',action('GoTo3DView',{TA:modelAnnot,V:view,Next:follow})],
  ['Document part',action('GoToDp',{Dp:part2,Next:follow})],
  ['Import form data',action('ImportData',{F:reviewSpec,Next:follow})],
  ['Launch document',action('Launch',{F:'inspection-appendix.pdf',Next:follow})],
  ['Movie by title',action('Movie',{T:'Inspection playback',Operation:n('Play'),Next:follow})],
  ['Sound preferences',action('Sound',{Sound:sound,Repeat:true,Mix:true,Volume:.65,Next:follow})],
  ['Submit form data',action('SubmitForm',{F:d({Type:n('Filespec'),FS:n('URL'),F:'https://example.invalid/forms/'}),
    Fields:[widget],Flags:4,CharSet:'utf-8',Next:follow})],
  ['Article thread',action('Thread',{D:thread,B:bead2,Next:follow})],
  ['Media command',action('RichMediaExecute',{TA:rich,TI:richInstance,
    CMD:d({Type:n('RichMediaCommand'),C:'setInspectionCue',A:['review',2,true]}),Next:follow})],
  ['Website reference',action('URI',{URI:'https://example.invalid/inspection',Next:follow})],
];
const actionRefs=Object.fromEntries(actionCases.map(([label,value],index)=>[label,link(p2,32+index%3*166,276-Math.floor(index/3)*48,label,value)]));
const namedTemplate=add(null);
template(namedTemplate,'Detached inspection template',text('Invisible form template',32,262)+rect('.52 .76 .71',32,140,180,94));
draw(p1,headers[0],text('Each button represents a separately authored rendition.',32,305)+text('A file is read only after activation of its media control.',32,110),
  {Annots:screens,DPart:part1});
draw(p2,headers[1],text('Action entries have recorded continuations for inspection.',32,313),
  {Annots:[...Object.values(actionRefs),modelAnnot,rich,movie],DPart:part1});
draw(p3,headers[2],text('Article bead 1: navigation through the attached inspection branch.',32,282)+
  text('The destination is selected by name inside the terminal document.',32,262)+
  text('The old external URI remains archival data on the local link.',32,222)+rect('.13 .62 .38',32,68,98,50),
  {Annots:[attach,goEmbedded,goLocal],B:[bead1],DPart:part2});
draw(p4,headers[3],text('Article bead 2: the inspection ends at the verification desk.',32,282)+
  text('The status field is stored with this review record.',32,262)+text('Inspection status',32,202)+rect('.52 .39 .63',32,68,98,50),
  {Annots:[widget,soundAnnot,printMark],B:[bead2],DPart:part2});
draw(p5,headers[4],text('Reference swatches for independent rendered checks.',32,282)+rect('.13 .62 .38',32,68,98,50),
  {DPart:part2});
const acroForm=add(d({Fields:[widget],DR:resources,DA:'/Body 11 Tf 0 g'}));
const atlas=finish(pages,{DPartRoot:partRoot,Threads:add([thread]),AcroForm:acroForm,AF:[branchSpec,file,reviewSpec],Names:d({
  Dests:add(d({Names:['origin',d({D:[p3,n('Fit')]})]})),
  EmbeddedFiles:add(d({Names:['branch.pdf',branchSpec,'inspection-review.fdf',reviewSpec,'inspection.mp4',file]})),
  Pages:add(d({Names:['inspection-origin',p3]})),Templates:add(d({Names:['inspection-template',namedTemplate]})),
  Renditions:add(d({Names:[unicode('Inspection replay'),chosen]})),
})});
const filename='pdf20-inspection-media-navigation.pdf';
writeFileSync(join(output,filename),atlas);
writeFileSync(join(output,'navigation-media-source.json'),JSON.stringify({
  filename,version,pages:pages.length,sha256:sha(atlas),clipSha256:sha(clip),targetSha256:sha(terminal),
  geometrySha256:sha(geometry),reviewDataSha256:sha(reviewFdf),
  refs:{screenRefs,actionRefs,goEmbedded,goLocal,target,thread,bead1,bead2,threadMetadata,rich,movie,modelAnnot,model,view,namedTemplate,
    partRoot,rootNode,part1,part2,reviewSpec,widget,printMark,branchSpec,file,follow,requiredBase,requiredPlayer,chosen,paused,selector,sound,soundAnnot,liveSpec},
  sources:[
    'https://pdfa.org/resource/iso-32000-2/',
    'https://pdf-issues.pdfa.org/32000-2-2020/clause12.html',
    'https://pdf-issues.pdfa.org/32000-2-2020/clause13.html',
  ],
},null,2)+'\n');
