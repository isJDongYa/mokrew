import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const test1=resolve('../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const output=resolve(process.argv[2]??join(test1,'arlington-sound-markup'));
const modelFile=resolve(process.argv[3]??join(test1,'arlington-classic-3d/gauge-pyramid-static.u3d'));
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const model=readFileSync(modelFile);
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const modelHash=hash(model);
if (modelHash!=='06527d005cb69c7f9aed8b2be4a6232044378e75d41d0c4afbc2849d10d844ac') throw new Error('Unexpected original U3D fixture');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const objects=[];
function add(value) {
  const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
  objects.push({ref,value});
  return ref;
}
const put=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const stream=(bytes,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(bytes)});
const root=add(null), pages=add(null), page=add(null), reference=add(null), modelAnnot=add(null);
const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
const resources=dict({Font:dict({Helvetica:font})});
const words=(str,x,y,size)=>'BT /Helvetica '+size+' Tf '+x+' '+y+' Td ('+str+') Tj ET\n';
const colour=rgb=>rgb.map(value=>(value/255).toFixed(8)).join(' ');
const rectangle=(rgb,x,y,w,h)=>colour(rgb)+' rg '+[x,y,w,h].join(' ')+' re f\n';
const background=[174,204,230], ink=[204,94,133], stripe=[140,210,147];
const size=[400,258], rect=[38,123,154,159], move=[12,-62];
const dims=[116,36];
const player=stream(rectangle(ink,0,0,...dims)+rectangle(stripe,91,0,25,36)+
  '1 g 11 10 m 24 18 l 11 26 l h f\n'+words('Valve tones',31,14,10),
  {Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,...dims],Resources:resources,
    Group:dict({Type:name('Group'),S:name('Transparency'),CS:name('DeviceRGB'),I:true})});
const modelPoster=stream('.24 .33 .45 rg 0 0 128 86 re f\n1 g 18 12 m 88 17 l 66 72 l h f\n',
  {Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,128,86],Resources:dict({})});
const view=(label,cameraX)=>add(dict({Type:name('3DView'),XN:label,IN:label,MS:name('M'),
  C2W:[1,0,0,0,1,0,0,0,1,cameraX,0.6,-20],CO:20,
  P:dict({Subtype:name('O'),CS:name('XNF'),N:1,F:100,OS:30,OB:name('Absolute')})}));
const closeup=view('Valve close-up',2), overview=view('Housing overview',7);
const artwork=stream(model,{Type:name('3D'),Subtype:name('U3D'),VA:[closeup,overview],DV:closeup});
put(modelAnnot,dict({Type:name('Annot'),Subtype:name('3D'),P:page,Rect:[222,107,350,193],F:4,
  NM:'valve-model',Contents:'Valve and housing model',AP:dict({N:modelPoster}),
  '3DD':artwork,'3DV':closeup,'3DA':dict({A:name('XA'),AIS:name('L'),D:name('XD'),DIS:name('U')})}));

const rate=8000, duration=2, pitches=[437,661];
const pcm=Buffer.alloc(rate*duration*2);
for (let sample=0;sample<pcm.length/2;sample++) {
  const pitch=pitches[Math.floor(sample/rate)];
  pcm.writeInt16BE(Math.round(12000*Math.sin(2*Math.PI*pitch*sample/rate)),sample*2);
}
const audio=stream(deflateSync(pcm),{Type:name('Sound'),R:rate,C:1,B:16,E:name('Signed'),Filter:name('FlateDecode')});
const transcript='Valve close-up recording. First, a 437 Hz pilot tone for one second. Next, a 661 Hz confirmation tone for one second.\n';
const attachment=stream(transcript,{Type:name('EmbeddedFile'),Subtype:name('text/plain'),
  Params:dict({Size:Buffer.byteLength(transcript),ModDate:'D:20261203174000Z'})});
const spec=add(dict({Type:name('Filespec'),F:'valve-tones-transcript.txt',UF:'valve-tones-transcript.txt',
  Desc:'Accessible description of the two recorded tones',AFRelationship:name('Supplement'),EF:dict({F:attachment,UF:attachment})}));
const context=add(dict({Type:name('ExData'),Subtype:name('Markup3D'),'3DA':modelAnnot,'3DV':closeup}));
const sound=add(dict({Type:name('Annot'),Subtype:name('Sound'),P:page,Rect:rect,F:4,
  NM:'valve-tone-recording',Name:name('Speaker'),T:'Valve inspection',
  Contents:'Two reference tones for the valve close-up.',Lang:'en-GB',IT:name('Sound'),
  AP:dict({N:player}),ca:.22,BM:name('Multiply'),AF:[spec],ExData:context,Sound:audio}));
const base=label=>rectangle(background,0,0,...size)+'.11 .15 .20 rg\n'+
  words(label,38,220,18)+words('Acoustic review of the valve and housing',38,198,10);
const p1=stream(base('Valve inspection recording')+words('Sound comment for the close-up view',38,180,10));
const multiplied=fg=>fg.map((item,index)=>Math.round(item*background[index]/255));
const p2=stream(base('Independent compositing reference')+
  rectangle(multiplied(ink),rect[0],rect[1],...dims)+rectangle(multiplied(stripe),rect[0]+91,rect[1],25,36));
put(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,...size],Resources:resources,Contents:p1,Annots:[modelAnnot,sound]}));
put(reference,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,...size],Resources:resources,Contents:p2}));
put(pages,dict({Type:name('Pages'),Kids:[page,reference],Count:2}));
put(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',Names:dict({EmbeddedFiles:dict({Names:['valve-tones-transcript.txt',spec]})})}));
const info=add(dict({Title:'Valve inspection recording',Creator:'mokrew test1'}));
const version='2.0';
const outputBytes=createPdfFile(objects,root,info,version);
const filename='pdf20-valve-sound-markup.pdf';
mkdirSync(output,{recursive:true});
writeFileSync(join(output,filename),outputBytes);
writeFileSync(join(output,'sound-markup-source.json'),JSON.stringify({
  filename,version,sha256:hash(outputBytes),refs:{sound,context,modelAnnot,closeup,overview,artwork,player,audio,spec,attachment},
  size,rect,move,background,ink,stripe,rate,duration,pitches,pcmSha256:hash(pcm),modelSha256:modelHash,
  transcript:{name:'valve-tones-transcript.txt',text:transcript,sha256:hash(transcript)},
  sourceNotes:{
    intent:'Adobe PDF 1.7 Table 8.21: a matching explicit intent has generic behaviour.',
    view:'Adobe PDF 1.7 section 9.5.5 and Table 9.48: a 3D comment uses the exact specified view.',
    appearance:'ISO 32000-2 Table 166 and clause 12.5.5 as corrected: AP wins over ca, annotation BM applies.',
    version:'Sound is deprecated in PDF 2.0. This fixture verifies legacy reading and preservation; Sound AF, ca, BM and Lang are PDF 2.0 entries.',
    associatedFile:'ISO 32000-2 §14.13: the embedded text describes the associated Sound recording.',
    u3d:'Original test1 arlington-classic-3d/gauge-pyramid-static.u3d; production model fixture provenance is in that folder.',
  },
  sources:[
    'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.7old.pdf#page=618',
    'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/pdfreference1.7old.pdf#page=835',
    'https://pdf-issues.pdfa.org/32000-2-2020/clause12.html',
    'https://pdf-issues.pdfa.org/32000-2-2020/clause13.html',
    'https://pdf-issues.pdfa.org/32000-2-2020/clause14.html',
  ],
},null,2)+'\n');
