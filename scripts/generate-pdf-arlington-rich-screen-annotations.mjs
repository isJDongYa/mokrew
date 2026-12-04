import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {dirname,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const [videoArg,outArg]=process.argv.slice(2);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const output=resolve(outArg??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-rich-screen-annotations');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const color=(rgb,rectangle)=>rgb.map(channel=>(channel/255).toFixed(6)).join(' ')+' rg '+rectangle.join(' ')+' re f\n';
const date='D:20261203161000Z';
const footage=readFileSync(resolve(videoArg??join(dirname(output),'arlington-legacy-movie','harbor-signal.mp4')));
const filename='pdf20-companion-richmedia-screen.pdf';
const bg=[220,234,242];
const art={rich:[23,145,193],richStripe:[255,202,71],alternate:[204,52,102],screen:[115,68,217]};
const richRect=[32,70,172,148], screenRect=[205,70,345,148];
const richStripe=[18,32,104,14];
const dimensions=[0,0,390,196];
const objects=[];
const add=value=>{const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};objects.push({ref,value});return ref;};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const root=add(null), pages=add(null), page=add(null), proof=add(null);

function embed(file,mime,bytes,association) {
  const data=Buffer.from(bytes);
  const payload=add(stream(data,{Type:name('EmbeddedFile'),Subtype:name(mime),Params:dict({Size:data.length,ModDate:date})}));
  const spec=add(dict({Type:name('Filespec'),F:file,UF:file,EF:dict({F:payload,UF:payload}),
    ...(association?{AFRelationship:name(association)}:{})}));
  return {spec,payload,sha256:hash(data),file};
}

const richClip=embed('inspection-rich-video.mp4','video/mp4',footage);
const screenClip=embed('inspection-screen-video.mp4','video/mp4',footage);
const richCompanion=embed('inspection-scene-captions.vtt','text/vtt',
  'WEBVTT\n\n00:00:00.000 --> 00:00:03.000\nDock signal colors in the rich media presentation.\n','Supplement');
const screenCompanion=embed('inspection-screen-colors.csv','text/csv',
  'second,color\n0,red\n1,green\n2,blue\n','Data');

const instance=add(dict({Type:name('RichMediaInstance'),Subtype:name('Video'),Asset:richClip.spec}));
const configuration=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('Video'),Name:'Dock signal camera',Instances:[instance]}));
const content=add(dict({Type:name('RichMediaContent'),Configurations:[configuration],
  Assets:dict({Names:[richClip.file,richClip.spec]})}));
const dimension=def=>dict({Default:def,Min:72,Max:480});
const floating=add(dict({Type:name('RichMediaWindow'),Width:dimension(240),Height:dimension(132),
  Position:dict({Type:name('RichMediaPosition'),HAlign:name('Center'),VAlign:name('Center'),HOffset:0,VOffset:0})}));
const presentation=dict({Type:name('RichMediaPresentation'),Style:name('Windowed'),Toolbar:true,Window:floating});
const settings=add(dict({Type:name('RichMediaSettings'),
  Activation:dict({Type:name('RichMediaActivation'),Condition:name('XA'),Configuration:configuration,Presentation:presentation}),
  Deactivation:dict({Type:name('RichMediaDeactivation'),Condition:name('XD')})}));

const clip=add(dict({Type:name('MediaClip'),S:name('MCD'),N:'Measured signal colors',D:screenClip.spec,CT:'video/mp4'}));
const rendition=add(dict({Type:name('Rendition'),S:name('MR'),N:'Screen signal colors',C:clip,
  P:dict({Type:name('MediaPlayParams'),MH:dict({V:60,C:true})})}));
const screen=add(null);
const action=add(dict({Type:name('Action'),S:name('Rendition'),OP:0,AN:screen,R:rendition}));
function layer(label) { return add(dict({Type:name('OCG'),Name:label})); }
const richLayer=layer('Camera presentation overlay'), screenLayer=layer('Recorded signal overlay');
function appearance(base,details='') {
  return add(stream(color(base,[0,0,140,78])+details,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,140,78],
    Resources:dict({}),Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceRGB'),I:true,K:false})}));
}
const richShown=appearance(art.rich,color(art.richStripe,richStripe)), richOther=appearance(art.alternate);
const screenFace=appearance(art.screen);
function base(rect,kind,nm,label,oc,associated,structParent,blend) {
  return {Type:name('Annot'),Subtype:name(kind),P:page,Rect:rect,NM:nm,Contents:label,M:date,F:4,OC:oc,
    AF:[associated.spec],StructParent:structParent,Lang:'en-GB',Border:[3,2,11,[4,2]],C:[1,0,1],ca:.25,CA:.4,BM:name(blend)};
}
const rich=add(dict({...base(richRect,'RichMedia','rich-camera','Dock camera signal playback',richLayer,richCompanion,0,'Multiply'),
  RichMediaContent:content,RichMediaSettings:settings,AP:dict({N:dict({Poster:richShown,Alternate:richOther})}),AS:name('Poster')}));
set(screen,dict({...base(screenRect,'Screen','screen-signals','Recorded signal comparison',screenLayer,screenCompanion,1,'Screen'),
  T:'Recorded signal comparison',A:action,AP:dict({N:screenFace})}));

const st=add(null), parent=add(null);
const figures=[[rich,'Dock camera signal video'],[screen,'Recorded signal colors video']].map(([child,alt])=>
  add(dict({Type:name('StructElem'),S:name('Figure'),Pg:page,P:parent,Alt:alt,K:dict({Type:name('OBJR'),Pg:page,Obj:child})})));
set(parent,dict({Type:name('StructElem'),S:name('Document'),P:st,K:figures}));
set(st,dict({Type:name('StructTreeRoot'),K:[parent],ParentTree:add(dict({Nums:[0,figures[0],1,figures[1]]})),ParentTreeNextKey:2}));

const backdrop=color(bg,dimensions);
const applyBlend=(ink,mode)=>ink.map((value,index)=>Math.round(mode==='Multiply' ? value*bg[index]/255
  : 255-(255-value)*(255-bg[index])/255));
const proofContent=backdrop+color(applyBlend(art.rich,'Multiply'),[32,70,140,78])
  +color(applyBlend(art.richStripe,'Multiply'),[50,102,104,14])+color(applyBlend(art.screen,'Screen'),[205,70,140,78]);
const pageBase={Type:name('Page'),Parent:pages,MediaBox:dimensions,Resources:dict({})};
set(page,dict({...pageBase,Contents:add(stream('/Artifact BMC\n'+backdrop+'EMC\n')),Annots:[rich,screen]}));
set(proof,dict({...pageBase,Contents:add(stream('/Artifact BMC\n'+proofContent+'EMC\n'))}));
set(pages,dict({Type:name('Pages'),Count:2,Kids:[page,proof]}));
set(root,dict({Type:name('Catalog'),Pages:pages,StructTreeRoot:st,MarkInfo:dict({Marked:true}),
  OCProperties:dict({OCGs:[richLayer,screenLayer],D:dict({Name:'Inspection overlays',BaseState:name('ON'),Order:[richLayer,screenLayer]})})}));
const bytecode=Buffer.from(createPdfFile(objects,root,add(dict({Title:'Dock inspection media controls'})),'2.0'));
mkdirSync(output,{recursive:true});
writeFileSync(join(output,filename),bytecode);
writeFileSync(join(output,'rich-screen-source.json'),JSON.stringify({
  filename,version:'2.0',sha256:hash(bytecode),art,bg,richRect,screenRect,refs:{rich,screen,richLayer,screenLayer,configuration,instance,content,settings,action,
    rendition,richShown,richOther,screenFace},attachments:{richClip,screenClip,richCompanion,screenCompanion},
  materials:'Uses the original synthetic three-color H.264/AAC clip from the arlington-legacy-movie fixture.',
  standards:['ISO 32000-2 §12.5.2, §12.5.5 and §12.5.6.18','ISO 32000-2 §13.7.2 and approved corrections for Tables 341 and 343'],
},null,2)+'\n');
