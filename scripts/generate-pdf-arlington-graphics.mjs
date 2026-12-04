import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-graphics');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

function pageDocument(version,title,author) {
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const replace=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
    const stream=(content,keys={},compress=false)=>{
        const bytes=Buffer.from(content);
        return add({kind:'stream',dict:dict(compress?{...keys,Filter:name('FlateDecode')}:keys),
            data:compress?deflateSync(bytes):bytes});
    };
    const root=add(null), pages=add(null), page=add(null);
    const fontDescriptor=version==='2.0'?add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),Flags:33,
        FontBBox:[-23,-250,715,805],ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51})):undefined;
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name(fontDescriptor?'Courier':'Helvetica'),
        Encoding:name('WinAnsiEncoding'),...(fontDescriptor?{FontDescriptor:fontDescriptor,FirstChar:32,LastChar:126,
            Widths:Array(95).fill(600)}:{})}));
    const result=author({add,stream,page,font});
    replace(page,dict({Type:name('Page'),Parent:pages,MediaBox:result.mediaBox,Contents:result.drawing,
        Resources:dict({Font:dict({F1:font}),...result.resources}),...result.page}));
    replace(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
    replace(root,dict({Type:name('Catalog'),Pages:pages,...result.catalog}));
    const info=add(dict({Title:title,Creator:'mokrew test1',ModDate:'D:20261203000000Z'}));
    const identity=sha(Buffer.from(title+'\n'+(result.manifest?.assetSha256??'')));
    const id={kind:'hex-bytes',data:Buffer.from(identity.slice(0,32),'hex')};
    const pdf=writePdfWithFullCrossReference(objects,{Root:root,Info:info,...(version==='2.0'?{ID:[id,id]}:{})},version);
    return {pdf,...result.manifest};
}

function animatedGltf() {
    const position=[[-3,-3,0],[3,-3,0],[0,3,0]];
    const samples=[[0],[1],[2]];
    const leftClip=[[-10,0,0],[-4,0,0],[-2,0,0]];
    const rightClip=[[-10,0,0],[0,0,0],[10,0,0]];
    const scaleSamples=[
        [0,0,0],[1,1,1],[0,0,0],
        [0,0,0],[1.4,1.4,1.4],[0,0,0],
        [0,0,0],[1,1,1],[0,0,0],
    ];
    const rotationSamples=[[0,0,0,1],[0,0,Math.SQRT1_2,Math.SQRT1_2],[0,0,0,1]];
    const fields=[position,samples,leftClip,rightClip,scaleSamples,rotationSamples];
    const chunks=fields.map(tuples=>{
        const bytes=Buffer.alloc(tuples.length*tuples[0].length*4);
        tuples.flat().forEach((value,index)=>bytes.writeFloatLE(value,index*4));
        return bytes;
    });
    const binary=Buffer.concat(chunks);
    let offset=0;
    const bufferViews=chunks.map((bytes,index)=>{
        const view={buffer:0,byteOffset:offset,byteLength:bytes.length,...(index===0?{target:34962}:{})};
        offset+=bytes.length;
        return view;
    });
    const accessors=fields.map((tuples,index)=>({bufferView:index,componentType:5126,count:tuples.length,
        type:{1:'SCALAR',3:'VEC3',4:'VEC4'}[tuples[0].length],
        ...(index===0?{min:[-3,-3,0],max:[3,3,0]}:index===1?{min:[0],max:[2]}:{})}));
    const sampler=(output,interpolation)=>({input:1,output,interpolation});
    const channel=(number,node,path)=>({sampler:number,target:{node,path}});
    const data={asset:{version:'2.0',generator:'mokrew authored crane demonstration'},scene:0,scenes:[{nodes:[0,1]}],
        nodes:[{mesh:0,name:'Moving carrier',translation:[-10,0,0]},{mesh:1,name:'Gauge',translation:[0,-7,0]}],
        meshes:[0,1].map(material=>({primitives:[{attributes:{POSITION:0},material}]})),
        materials:[[.92,.04,.05,1],[.04,.18,.91,1]].map(baseColorFactor=>({doubleSided:true,
            pbrMetallicRoughness:{baseColorFactor,roughnessFactor:1}})),
        animations:[{
            name:'Alignment',samplers:[sampler(2,'LINEAR')],channels:[channel(0,0,'translation')],
        },{
            name:'Full travel',samplers:[sampler(3,'LINEAR'),sampler(4,'CUBICSPLINE'),sampler(5,'STEP')],
            channels:[channel(0,0,'translation'),channel(1,0,'scale'),channel(2,1,'rotation')],
        }],buffers:[{byteLength:binary.length}],bufferViews,accessors};
    const raw=Buffer.from(JSON.stringify(data));
    const json=Buffer.concat([raw,Buffer.alloc((4-raw.length%4)%4,32)]);
    const header=Buffer.alloc(28);
    header.write('glTF');
    header.writeUInt32LE(2,4);
    header.writeUInt32LE(28+json.length+binary.length,8);
    header.writeUInt32LE(json.length,12);
    header.writeUInt32LE(0x4e4f534a,16);
    header.writeUInt32LE(binary.length,20);
    header.writeUInt32LE(0x004e4942,24);
    return Buffer.concat([header.subarray(0,20),json,header.subarray(20),binary]);
}

const words=(text,x,y,size=12)=>`BT /F1 ${size} Tf ${x} ${y} Td (${text}) Tj ET\n`;

const model=pageDocument('2.0','Crane motion drawings',({add,stream,page})=>{
    const assetBytes=animatedGltf();
    const glb=stream(assetBytes,{Type:name('EmbeddedFile'),Subtype:name('model/gltf-binary'),
        Params:dict({Size:assetBytes.length})},true);
    const file=add(dict({Type:name('Filespec'),F:'inspection-crane.glb',UF:'inspection-crane.glb',EF:dict({F:glb,UF:glb})}));
    const config=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('3D'),Instances:[dict({
        Type:name('RichMediaInstance'),Subtype:name('3D'),Asset:file,Scene:0})]}));
    const view=add(dict({Type:name('3DView'),XN:'Crane inspection elevation',MS:name('M'),
        C2W:[1,0,0,0,1,0,0,0,1,0,0,-50],CO:50,P:dict({Subtype:name('O'),CS:name('XNF'),N:1,F:250,OS:6,OB:name('Absolute')})}));
    const content=add(dict({Type:name('RichMediaContent'),Assets:dict({Names:['inspection-crane.glb',file]}),Configurations:[config],Views:[view]}));
    const poster=stream('.92 .95 .97 rg 0 0 230 130 re f .91 .04 .05 rg 36 82 m 66 82 l 51 107 l h f .04 .18 .91 rg 103 29 m 133 29 l 118 54 l h f\n',{
        Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,230,130],Resources:dict({})});
    const annots=['Linear','Oscillating','None'].map((mode,index)=>{
        const animation=add(dict({Type:name('RichMediaAnimation'),Subtype:name(mode),AO:1,Speed:2,PlayCount:2}));
        const activation=add(dict({Type:name('RichMediaActivation'),Condition:name('XA'),View:view,Configuration:config,Animation:animation}));
        const settings=add(dict({Type:name('RichMediaSettings'),Activation:activation}));
        const x=20+250*index;
        return add(dict({Type:name('Annot'),Subtype:name('RichMedia'),P:page,Rect:[x,35,x+230,165],F:4,
            Contents:`Crane motion: ${mode}`,RichMediaContent:content,RichMediaSettings:settings,AP:dict({N:poster})}));
    });
    const drawing=stream('.97 .98 .99 rg 0 0 770 238 re f .1 .19 .26 rg '+words('Crane travel before inspection',20,200,22)+
        words('Two full sweeps',20,176)+words('Forward and return',270,176)+words('Static inspection',520,176));
    return {drawing,mediaBox:[0,0,770,238],page:{Annots:annots},catalog:{
        Extensions:dict({ISO_:[dict({Type:name('DeveloperExtensions'),BaseVersion:name('2.0'),ExtensionLevel:32007,
            ExtensionRevision:'1:2024',URL:'https://www.iso.org/standard/45880.html'})]}),
        Requirements:[dict({Type:name('Requirement'),S:name('glTF'),V:name('2.0')})]},
    manifest:{assetSha256:sha(assetBytes),sources:['https://www.iso.org/standard/45880.html',
        'https://registry.khronos.org/glTF/specs/2.0/glTF-2.0.html','https://pdfa.org/resource/pdf-specification-archive/']}};
});

const passthrough=pageDocument('1.2','Dual-output prepress routing card',({stream})=>{
    const pageTarget='gsave .75 .04 .12 setrgbcolor newpath 54 92 moveto 226 92 lineto 226 156 lineto 54 156 lineto closepath fill grestore\n';
    const ps=stream(pageTarget);
    const form=stream('',{Type:name('XObject'),Subtype:name('Form'),Subtype2:name('PS'),FormType:1,
        BBox:[0,0,0,0],Matrix:[1,0,0,1,0,0],PS:ps,Resources:dict({})});
    const drawing=stream('.98 .98 .96 rg 0 0 476 247 re f .10 .16 .20 rg '+words('Print routing card',24,206,20)+
        words('Separate PostScript plate payload is present.',24,182)+'q 1 0 0 1 0 0 cm /PlateRoute Do Q\n'+
        '.02 .48 .42 rg 252 92 170 64 re f 1 1 1 rg '+words('PDF companion artwork',265,121,13)+
        '.16 .25 .28 rg '+words('PDF viewers display the companion patch.',24,53));
    return {drawing,mediaBox:[0,0,476,247],resources:{XObject:dict({PlateRoute:form})},manifest:{assetSha256:sha(pageTarget),
        sources:['https://www.arcdev.hu/manuals/standard/pdfspec.pdf#page=182']}};
});

const quartz=pageDocument('1.2','Quartz preview graphics checks',({add,stream})=>{
    const shadow=dict({Type:name('Style'),Subtype:name('Shadow'),Offset:[12,-14],Radius:10,ColorSpace:name('DeviceRGB'),Color:[.04,.1,.33,.8]});
    const applied=add(dict({Type:name('ExtGState'),'AAPL:ST':shadow}));
    const cleared=add(dict({Type:name('ExtGState'),'AAPL:ST':name('None')}));
    const drawing=stream('1 g 0 0 360 196 re f .1 .2 .22 rg '+words('Quartz drop shadow samples',18,167,18)+
        'q /Applied gs .12 .69 .36 rg 18 89 75 36 re f q /Cleared gs 132 89 75 36 re f Q '+
        'q 2 0 0 1 0 0 cm 123 89 37.5 36 re f Q Q .12 .69 .36 rg 18 29 75 31 re f\n'+
        '.1 .2 .22 rg '+words('Inherited',20,7,10)+words('Clear in nested state',132,138,10)+words('Transformed',246,138,10));
    return {drawing,mediaBox:[0,0,360,196],resources:{ExtGState:dict({Applied:applied,Cleared:cleared})},manifest:{
        sources:['https://developer.apple.com/library/archive/documentation/GraphicsImaging/Conceptual/drawingwithquartz2d/dq_shadows/dq_shadows.html',
            'https://github.com/pdf-association/arlington-pdf-model/blob/master/tsv/latest/AAPL_ST.tsv'],
        provenance:'mokrew authored from the Arlington dictionary and verified with macOS CoreGraphics.'}};
});

const outputFiles=[['pdf20-crane-model-animation.pdf','2.0',model],['pdf12-print-passthrough.pdf','1.2',passthrough],
    ['pdf12-quartz-drop-shadow.pdf','1.2',quartz]];
mkdirSync(output,{recursive:true});
const manifest=outputFiles.map(([filename,version,{pdf,...details}])=>{
    writeFileSync(join(output,filename),pdf);
    return {filename,version,sha256:sha(pdf),...details};
});
writeFileSync(join(output,'manifest.json'),JSON.stringify(manifest,null,2)+'\n');
