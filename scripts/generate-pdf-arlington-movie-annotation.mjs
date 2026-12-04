import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const [videoArg,outArg]=process.argv.slice(2);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const output=resolve(outArg??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-legacy-movie');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const dict=entries=>({kind:'dict',entries}), name=value=>({kind:'name',value});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const rgb=(r,g,b)=>[r,g,b].map(channel=>(channel/255).toFixed(6)).join(' ');
const date='D:20261203144000Z';
const footage=readFileSync(videoArg);
const transcript=Buffer.from('WEBVTT\n\n00:00:00.000 --> 00:00:03.000\nHarbor signal demonstration in red, green, and blue.\n');

function fixture(version) {
  const modern=version==='2.0';
  const objects=[];
  const add=value=>{const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};objects.push({ref,value});return ref;};
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const root=add(null), pages=add(null), page=add(null);
  const bg=[221,231,242], cover=[28,178,204], coverAccent=[244,162,44], alternate=[214,57,128];
  const backdrop=rgb(...bg)+' rg 0 0 400 208 re f\n';
  const content=add(stream('/Artifact BMC\n'+backdrop+'EMC\n'));
  function embed(filename,mediaType,bytes,association) {
    const data=add(stream(bytes,{Type:name('EmbeddedFile'),Subtype:name(mediaType),Params:dict({Size:bytes.length,ModDate:date})}));
    const file=add(dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:data,UF:data}),
      ...(association?{AFRelationship:name(association)}:{})}));
    return {data,file};
  }
  const asset=embed('harbor-signal.mp4','video/mp4',footage);
  const note=modern?embed('harbor-signal.vtt','text/vtt',transcript,'Supplement'):undefined;
  const poster=add(stream(Buffer.from([...cover,...coverAccent]),{Type:name('XObject'),Subtype:name('Image'),
    ColorSpace:name('DeviceRGB'),BitsPerComponent:8,Width:2,Height:1,Interpolate:false}));
  const video=add(dict({F:asset.file,Aspect:[160,88],Rotate:0,Poster:poster}));
  const active=add(dict({Start:[1200,1000],Duration:[600,1000],Rate:1.25,Volume:.4,
    Mode:name('Once'),ShowControls:false,Synchronous:false,FWScale:[2,1],FWPosition:[.2,.8]}));
  const placement=[40,66,200,154];
  const layer=modern?add(dict({Type:name('OCG'),Name:'Signal video overlay'})):undefined;
  const chosen=modern?add(stream('q 160 0 0 88 0 0 cm /Cover Do Q\n',{Type:name('XObject'),Subtype:name('Form'),
    BBox:[0,0,160,88],Resources:dict({XObject:dict({Cover:poster})}),
    Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceRGB'),I:true,K:false})})):undefined;
  const unchosen=modern?add(stream(rgb(...alternate)+' rg 0 0 160 88 re f\n',{
    Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,160,88],Resources:dict({}),
    Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceRGB'),I:true,K:false})})):undefined;
  const annot=add(dict({Type:name('Annot'),Subtype:name('Movie'),P:page,Rect:placement,F:4,Movie:video,A:active,
    T:'Harbor signal overview',Contents:'Three colored harbor signal states',NM:'harbor-signal-video',M:date,
    C:[1,0,1],Border:[2,2,9,[3,2]],...(modern?{StructParent:0,OC:layer,AF:[note.file],
      AP:dict({N:dict({Signal:chosen,Alternate:unchosen})}),AS:name('Signal'),Lang:'en-GB',CA:.2,ca:.3,BM:name('Multiply')}:{}),
  }));
  const disabledAsset=embed('disabled-signal.mp4','video/mp4',footage);
  const disabledVideo=add(dict({F:disabledAsset.file,Aspect:[160,88],Rotate:0,Poster:poster}));
  const disabled=add(dict({Type:name('Annot'),Subtype:name('Movie'),P:page,Rect:[220,66,380,154],F:4,Movie:disabledVideo,A:false,
    T:'Disabled duplicate of the embedded video',...(modern?{AP:dict({N:unchosen})}:{}),
  }));
  const st=modern?add(null):undefined;
  if (modern) {
    const document=add(null);
    const figure=add(dict({Type:name('StructElem'),S:name('Figure'),Pg:page,P:document,Alt:'Harbor signal video with three states',
      K:dict({Type:name('OBJR'),Pg:page,Obj:annot})}));
    set(document,dict({Type:name('StructElem'),S:name('Document'),P:st,K:[figure]}));
    set(st,dict({Type:name('StructTreeRoot'),K:[document],ParentTree:add(dict({Nums:[0,figure]})),ParentTreeNextKey:1}));
  }
  set(root,dict({Type:name('Catalog'),Pages:pages,...(modern?{StructTreeRoot:st,MarkInfo:dict({Marked:true}),
    OCProperties:dict({OCGs:[layer],D:dict({Name:'Signal overlays',BaseState:name('ON'),Order:[layer]})})}:{}),
  }));
  set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
  set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,400,208],Resources:dict({}),Contents:content,Annots:[annot,disabled]}));
  const bytes=Buffer.from(createPdfFile(objects,root,add(dict({Title:'Embedded harbor signal witness'})),version));
  return {bytes,record:{version,filename:`harbor-movie-v${modern?'20':'17'}.pdf`,sha256:hash(bytes),
    refs:{main:annot,disabled,video,disabledVideo,active,poster,layer,transcript:note?.file,data:asset.data,
      disabledData:disabledAsset.data,chosen,unchosen},
    colors:{bg,cover,coverAccent,alternate},placement,transcriptHash:note?hash(transcript):undefined}};
}

mkdirSync(output,{recursive:true});
writeFileSync(join(output,'harbor-signal.mp4'),footage);
const files=['2.0','1.7'].map(version=>{
  const {bytes,record}=fixture(version);
  writeFileSync(join(output,record.filename),bytes);
  return record;
});
writeFileSync(join(output,'movie-source.json'),JSON.stringify({standard:'Adobe PDF Reference 1.7 §9.3, ISO 32000-2 Tables 166, 189, 306, 307',
  videoSha256:hash(footage),files},null,2)+'\n');
