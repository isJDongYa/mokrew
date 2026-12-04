import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const [fixturesArgument,outputArgument]=process.argv.slice(2);
const fixtures=resolve(fixturesArgument??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(outputArgument??join(fixtures,'arlington-authored-model-details'));
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const {writePdfWithFullCrossReference}=await load('document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {decodePdfStreamData}=await load('filters/pdfFilters.js');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sourceIso='https://pdf-issues.pdfa.org/32000-2-2020/clause13.html';
const sourceGeo='https://pdf-issues.pdfa.org/32000-2-2020/clause12.html';
const upstreamPath='comparison-53-verapdf-4e-annotation-pass.pdf';
const legacySource=readFileSync(join(fixtures,upstreamPath));
const originalU3dSha='67e773388fde68ec906a5eefc31bafe9cbceb183ec1b06c724e7ee8ae95a72f2';
assert.equal(sha(legacySource),originalU3dSha);
const legacy=parsePdfDocumentModel(legacySource);
const u3d=[...legacy.objects.values()].map(object=>object.value)
    .find(value=>value.kind==='stream' && value.dict.entries.Subtype?.value==='U3D');
assert.ok(u3d);
const legacyBytes=decodePdfStreamData(u3d.data,u3d.dict);
assert.equal(legacyBytes.toString('latin1',0,4),'U3D\0');

const objects=[];
function add(value) {
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
}
const replace=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const stream=(content,keys={},compress=false)=>{
    const bytes=Buffer.from(content);
    return add({kind:'stream',dict:dict(compress ? {...keys,Filter:name('FlateDecode')} : keys),
        data:compress ? deflateSync(bytes) : bytes});
};
const root=add(null),pages=add(null),sectionPage=add(null),measurementPage=add(null),markupPage=add(null);
const fontDescriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Helvetica'),Flags:32,FontBBox:[-166,-225,1000,931],
    ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88}));
const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding'),
    FontDescriptor:fontDescriptor,FirstChar:32,LastChar:126,Widths:[
        278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
        556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,
        1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,
        667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,
        333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,
        556,556,333,500,278,556,500,722,500,500,500,334,260,334,584]}));
const rgb=(r,g,b)=>[name('DeviceRGB'),r,g,b];
const projection=dict({Subtype:name('O'),CS:name('XNF'),N:1,F:250,OS:6,OB:name('Absolute')});
const camera=[1,0,0,0,1,0,0,0,1,0,0,-50];

function gltf() {
    const ring=Array.from({length:40},(_,index)=>{
        const radians=index*Math.PI/20;
        return [-8+3*Math.cos(radians),1+3*Math.sin(radians),0];
    });
    const fields=[
        {vertices:[[-14,-10,0],[-3,-10,0],[-14,8,0],[-3,-10,0],[-3,8,0],[-14,8,0]],color:[.04,.22,.88,1],mode:4},
        {vertices:[[3,-10,0],[14,-10,0],[3,8,0],[14,-10,0],[14,8,0],[3,8,0]],color:[.93,.03,.05,1],mode:4},
        {vertices:[[-5,-4,1],[5,-4,1],[0,9,1]],color:[.9,.52,.05,1],mode:4},
        {vertices:ring,color:[.4,.7,.72,1],mode:2},
        {vertices:[[-13,-7,0],[-4,-7,0],[-4,-2,0],[-10,-2,0]],color:[.17,.28,.34,1],mode:3},
    ];
    const buffers=fields.map(({vertices})=>{
        const values=vertices.flat();
        const bytes=Buffer.alloc(values.length*4);
        values.forEach((value,index)=>bytes.writeFloatLE(value,index*4));
        return bytes;
    });
    let offset=0;
    const binary=Buffer.concat(buffers);
    const data={asset:{version:'2.0',generator:'mokrew authored survey deck'}, scene:0, scenes:[{nodes:[0]}],
        nodes:[{name:'Survey deck',mesh:0}], buffers:[{byteLength:binary.length}],
        bufferViews:buffers.map(bytes=>{
            const view={buffer:0,byteOffset:offset,byteLength:bytes.length,target:34962};
            offset+=bytes.length; return view;
        }),
        accessors:fields.map(({vertices},index)=>({bufferView:index,componentType:5126,count:vertices.length,type:'VEC3',
            min:[0,1,2].map(axis=>Math.min(...vertices.map(point=>point[axis]))),
            max:[0,1,2].map(axis=>Math.max(...vertices.map(point=>point[axis])))})),
        materials:fields.map(({color})=>({pbrMetallicRoughness:{baseColorFactor:color,roughnessFactor:1},doubleSided:true})),
        meshes:[{primitives:fields.map(({mode},index)=>({mode,attributes:{POSITION:index},material:index}))}]};
    const raw=Buffer.from(JSON.stringify(data));
    const json=Buffer.concat([raw,Buffer.alloc((4-raw.length%4)%4,32)]);
    const glb=Buffer.alloc(28);
    glb.write('glTF'); glb.writeUInt32LE(2,4); glb.writeUInt32LE(28+json.length+binary.length,8);
    glb.writeUInt32LE(json.length,12); glb.writeUInt32LE(0x4e4f534a,16);
    glb.writeUInt32LE(binary.length,20); glb.writeUInt32LE(0x004e4942,24);
    return Buffer.concat([glb.subarray(0,20),json,glb.subarray(20),binary]);
}

const meshBytes=gltf();
const embedded=stream(meshBytes,{Type:name('EmbeddedFile'),Subtype:name('model/gltf-binary'),Params:dict({Size:meshBytes.length})},true);
const file=add(dict({Type:name('Filespec'),F:'survey-deck.glb',UF:'survey-deck.glb',EF:dict({F:embedded,UF:embedded})}));
const config=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('3D'),
    Instances:[dict({Type:name('RichMediaInstance'),Subtype:name('3D'),Asset:file,Scene:0})]}));
const cut=dict({Type:name('3DCrossSection'),C:[0,0,0],O:[null,0,0],PO:.45,PC:rgb(.1,.3,.6),PV:false,IV:true,IC:rgb(0,1,.18)});
const angledCut=dict({Type:name('3DCrossSection'),C:[0,0,0],O:[null,0,30],PO:.16,PC:rgb(.1,.5,.8),PV:true,IV:false});
const structureView=(title,options={})=>add(dict({Type:name('3DView'),XN:title,IN:title,MS:name('M'),C2W:camera,
    P:projection,CO:50,BG:dict({Type:name('3DBG'),Subtype:name('SC'),CS:name('DeviceRGB'),C:[.94,.96,.98],EA:false}),...options}));
const full=structureView('Complete deck');
const section=structureView('Cut at survey origin',{SA:[cut]});
const angled=structureView('Angled visible cut',{SA:[angledCut]});
const modelUnits=dict({TSm:1,TSn:1,TU:'m',USm:100,USn:1,UU:'cm',DSm:1,DSn:1,DU:'m'});
const geospatial=dict({Type:name('Measure'),Subtype:name('GEO'),GCS:dict({Type:name('PROJCS'),EPSG:32648}),
    DCS:dict({Type:name('GEOGCS'),EPSG:4326}),PDU:[name('M'),name('SQM'),name('DEG')],
    LPTS:[0,0,0,1,0,0,0,1,0,0,0,1],
    GPTS:[560000,3450000,12,560001,3450000,12,560000,3450001,12,560000,3450000,13],
    PCSM:[1,0,0,0,1,0,0,0,1,560000,3450000,12]});

const projectionAnnotation=add(null);
const commonMeasure={Type:name('3DMeasure'),AP:[0,0,1],TY:[0,1,0],P:1,TS:11};
const measureAngle=add(dict({...commonMeasure,Subtype:name('AD3'),TRL:'Bay corner angle',A1:[7,-6,0],A2:[4,-3,0],
    D1:[1,0,0],D2:[0,1,0],N1:'Survey deck',N2:'Survey deck',TP:[9,-1,0],TX:[1,0,0],
    V:90,DR:true,UT:'bay',S:projectionAnnotation,C:[.18,.03,.72]}));
const measurePerpendicular=add(dict({...commonMeasure,Subtype:name('PD3'),TRL:'Perpendicular clearance',A1:[-12,-7,0],
    A2:[-4,-2,0],N2:'Survey deck',D1:[1,0,0],TP:[-2,-6,0],V:5,U:'m',UT:'clear',C:[.75,.02,.65]}));
const measureRadial=add(dict({...commonMeasure,Subtype:name('RD3'),TRL:'Ring radius',A1:[-8,1,0],A2:[-5,1,0],N2:'Survey deck',
    A3:[-8,-2,0],A4:[-8,4,0],TP:[-4,5,0],TX:[1,0,0],EL:5,V:3,U:'m',UT:'ring',SC:true,R:true,C:[.02,.55,.14]}));
const measured=structureView('Deck clearances',{MA:[measureAngle,measurePerpendicular,measureRadial]});
const mediaContent=add(dict({Type:name('RichMediaContent'),Assets:dict({Names:['survey-deck.glb',file]}),
    Configurations:[config],Views:[full,section,angled,measured]}));

function words(value,x,y,size=10) {
    return `BT /F1 ${size} Tf ${x} ${y} Td (${value.replace(/[()\\]/gu,'\\$&')}) Tj ET\n`;
}

function panel(body,width=154,height=115) {
    return stream('.94 .96 .98 rg 0 0 '+width+' '+height+' re f\n'+body,{
        Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,width,height],Resources:dict({Font:dict({F1:font})})});
}
const blueprint='.16 .34 .65 rg 12 25 55 60 re f .85 .23 .20 rg 86 25 55 60 re f\n';
const filledPanel=panel(blueprint+'.12 .21 .28 rg '+words('Complete model',10,98,9));
const cutPanel=panel('.16 .34 .65 rg 12 25 55 60 re f 0 .7 .22 rg 72 25 3 60 re f .12 .21 .28 rg '+words('Cross-section',10,98,9));
const tiltedPanel=panel('.16 .34 .65 rg 12 25 55 60 re f .12 .58 .64 rg 68 23 m 110 90 l 116 86 l 75 20 l h f\n.12 .21 .28 rg '+words('Angled plane',10,98,9));
const measuredPanel=panel(blueprint+'.9 .92 .98 rg 20 42 105 26 re f .16 .25 .33 rg '+words('90 deg  /  5 m  /  R 3 m',24,52,8));

function annotation(page,subtype,rect,appearance,options) {
    return dict({Type:name('Annot'),Subtype:name(subtype),P:page,Rect:rect,F:4,AP:dict({N:appearance}),...options});
}

function rich(page,view,position,appearance,metadata={}) {
    return add(annotation(page,'RichMedia',position,appearance,{Contents:'Embedded survey deck model',RichMediaContent:mediaContent,
        RichMediaSettings:dict({Type:name('RichMediaSettings'),Activation:dict({Type:name('RichMediaActivation'),
            Condition:name('XA'),View:view,Configuration:config})}),...metadata}));
}
const mediaSections=[rich(sectionPage,full,[18,65,172,180],filledPanel),
    rich(sectionPage,section,[182,65,336,180],cutPanel),rich(sectionPage,angled,[346,65,500,180],tiltedPanel)];
const mediaMeasurement=rich(measurementPage,measured,[18,56,326,286],measuredPanel,{GEO:geospatial,'3DU':modelUnits});
const projectionLabel=panel('.16 .62 .48 rg 0 0 154 30 re f 1 1 1 rg '+words('Bay corner angle: 90 degrees',8,11,9),154,30);
replace(projectionAnnotation,annotation(measurementPage,'Projection',[346,238,500,268],projectionLabel,{NM:'survey-angle-projection',
    Contents:'Bay corner angle',ExData:dict({Type:name('ExData'),Subtype:name('3DM'),M3DREF:measureAngle})}));

const classicActive=structureView('Inspection view');
const classicAlternate=structureView('Alternate inspection view');
const legacyArtwork=stream(legacyBytes,{Type:name('3D'),Subtype:name('U3D'),VA:[classicActive,classicAlternate],DV:name('F')},true);
const classicPoster=panel('.42 .52 .60 rg 25 25 m 87 88 l 128 29 l h f .1 .22 .32 rg '+words('U3D inspection artwork',8,99,9));
const classic=add(annotation(markupPage,'3D',[18,70,172,185],classicPoster,{
    NM:'survey-classic-artwork','3DD':legacyArtwork,'3DV':classicActive,'3DI':true}));
const classicHash=createHash('md5').update(legacyBytes).digest().toString('latin1');
const comments=[
    ['Inspection note visible',classicActive,[188,135,342,165],'.02 .63 .24',['direct',classic]],
    ['Other view note hidden',classicAlternate,[188,84,342,114],'.88 .04 .12',['named','survey-classic-artwork']],
].map(([label,view,rect,color,[key,target]])=>{
    const appearance=panel(color+' rg 0 0 154 30 re f 1 1 1 rg '+words(label,8,11,9),154,30);
    return add(annotation(markupPage,'FreeText',rect,appearance,{NM:key+'-survey-note',Contents:label,DA:'/F1 9 Tf 0 g',
        ExData:dict({Type:name('ExData'),Subtype:name('Markup3D'),'3DA':target,'3DV':view,MD5:classicHash})}));
});

function sheet(page,title,subtitle,annots,height) {
    const drawing=stream('.98 .985 .99 rg 0 0 518 '+height+' re f .09 .19 .24 rg '+
        words(title,18,height-36,21)+'.22 .36 .41 rg '+words(subtitle,18,height-54,9)+'.65 .75 .78 RG 18 42 m 500 42 l S');
    replace(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,518,height],
        Resources:dict({Font:dict({F1:font})}),Contents:drawing,Annots:annots}));
}
sheet(sectionPage,'Harbour survey deck','Complete, sectioned and rotated views of the same embedded artwork.',mediaSections,260);
sheet(measurementPage,'Deck clearances and stations','Georeferenced deck with authored angular, perpendicular and radial dimensions.',
    [mediaMeasurement,projectionAnnotation],365);
sheet(markupPage,'Classic artwork inspection','Inspection markup is linked to the selected 3D view; the alternate note is saved separately.',
    [classic,...comments],270);
replace(pages,dict({Type:name('Pages'),Kids:[sectionPage,measurementPage,markupPage],Count:3}));
replace(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',
    Extensions:dict({ISO_:dict({Type:name('DeveloperExtensions'),BaseVersion:name('2.0'),ExtensionLevel:32007,
        ExtensionRevision:'1:2024',URL:'https://www.iso.org/standard/45880.html'})}),
    Requirements:[dict({Type:name('Requirement'),S:name('Geospatial3D'),V:name('2.0'),
        Penalty:75,RH:[dict({Type:name('ReqHandler'),S:name('NoOp')})]})]}));
const info=add(dict({Title:'Harbour survey deck',Creator:'mokrew test1',ModDate:'D:20261203000000Z'}));
const id=createHash('md5').update(meshBytes).update(legacyBytes).digest().toString('latin1');
const pdf=writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[id,id]},'2.0');
mkdirSync(output,{recursive:true});
const filename='pdf20-model-sections-measurements-and-geo.pdf';
writeFileSync(join(output,filename),pdf);
writeFileSync(join(output,'manifest.json'),JSON.stringify({filename,sha256:sha(pdf),version:'2.0',pages:3,
    gltfSha256:sha(meshBytes),u3dSha256:sha(legacyBytes),sources:[sourceIso,sourceGeo],
    u3dSource:{path:upstreamPath,pdfSha256:originalU3dSha,license:'CC BY 4.0',credit:'veraPDF corpus contributors',
        url:'https://github.com/veraPDF/veraPDF-corpus/tree/bb75f4f0073d9350dfd058c0162a367e6fadf25e/PDF_A-4'}},null,2)+'\n');
