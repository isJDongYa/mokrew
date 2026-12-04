import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const out=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-model-window');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(join(native,'document/pdfIncrementalUpdate.js')).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const objects=[];
const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
};
const replace=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const stream=(data,entries={},compressed=false)=>add({kind:'stream',dict:dict(compressed?{...entries,Filter:name('FlateDecode')}:entries),
    data:compressed?deflateSync(data):Buffer.from(data)});
const step=Buffer.from(`ISO-10303-21;
HEADER;
FILE_DESCRIPTION(('Maintenance rail wireframe'),'2;1');
FILE_NAME('maintenance-rail.stp','2026-12-03T00:00:00',('mokrew'),('mokrew'),'mokrew CAD fixture','mokrew','');
FILE_SCHEMA(('AP242_MANAGED_MODEL_BASED_3D_ENGINEERING_MIM_LF { 1 0 10303 442 3 1 4 }'));
ENDSEC;
DATA;
#1=APPLICATION_PROTOCOL_DEFINITION('international standard','ap242_managed_model_based_3d_engineering',2020,#2);
#2=APPLICATION_CONTEXT('managed model based 3d engineering');
#3=PRODUCT_CONTEXT('',#2,'mechanical');
#4=PRODUCT('Maintenance rail','Maintenance rail','Inspection wireframe',(#3));
#5=PRODUCT_DEFINITION_FORMATION('1','',#4);
#6=PRODUCT_DEFINITION_CONTEXT('part definition',#2,'design');
#7=PRODUCT_DEFINITION('design','Inspection rail',#5,#6);
#8=PRODUCT_DEFINITION_SHAPE('','',#7);
#9=SHAPE_DEFINITION_REPRESENTATION(#8,#17);
#10=(LENGTH_UNIT() NAMED_UNIT(*) SI_UNIT(.MILLI.,.METRE.));
#11=(NAMED_UNIT(*) PLANE_ANGLE_UNIT() SI_UNIT($,.RADIAN.));
#12=(NAMED_UNIT(*) SI_UNIT($,.STERADIAN.) SOLID_ANGLE_UNIT());
#13=UNCERTAINTY_MEASURE_WITH_UNIT(LENGTH_MEASURE(1.E-06),#10,'distance_accuracy_value','');
#14=(GEOMETRIC_REPRESENTATION_CONTEXT(3) GLOBAL_UNCERTAINTY_ASSIGNED_CONTEXT((#13)) GLOBAL_UNIT_ASSIGNED_CONTEXT((#10,#11,#12)) REPRESENTATION_CONTEXT('Inspection rail model','3D'));
#15=GEOMETRIC_CURVE_SET('Rail wireframe',(#30,#31,#32));
#16=AXIS2_PLACEMENT_3D('',#20,$,$);
#17=GEOMETRICALLY_BOUNDED_WIREFRAME_SHAPE_REPRESENTATION('Inspection rail',(#15,#16),#14);
#18=PRODUCT_RELATED_PRODUCT_CATEGORY('part','',(#4));
#20=CARTESIAN_POINT('',(0.0,0.0,0.0));
#21=CARTESIAN_POINT('',(-13.0,-5.0,0.0));
#22=CARTESIAN_POINT('',(13.0,-5.0,0.0));
#23=CARTESIAN_POINT('',(13.0,5.0,2.0));
#24=CARTESIAN_POINT('',(-13.0,5.0,2.0));
#25=CARTESIAN_POINT('',(-9.0,-2.0,0.0));
#26=CARTESIAN_POINT('',(8.0,-2.0,0.0));
#27=CARTESIAN_POINT('',(9.0,1.0,2.0));
#28=CARTESIAN_POINT('',(2.0,3.0,7.0));
#29=CARTESIAN_POINT('',(-6.0,3.0,4.0));
#30=POLYLINE('Rail footprint',(#21,#22,#23,#24,#21));
#31=POLYLINE('Mount slot',(#25,#26,#27));
#32=POLYLINE('Raised inspection flange',(#24,#29,#28,#23));
ENDSEC;
END-ISO-10303-21;
`);
const root=add(null),pages=add(null),page=add(null);
const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),Flags:33,
    FontBBox:[-23,-250,715,805],ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),FirstChar:32,
    LastChar:126,Widths:Array(95).fill(600),Encoding:name('WinAnsiEncoding'),FontDescriptor:descriptor}));
const embedded=stream(step,{Type:name('EmbeddedFile'),Subtype:name('model/step'),Params:dict({Size:step.length})},true);
const file=add(dict({Type:name('Filespec'),F:'maintenance-rail.stp',UF:'maintenance-rail.stp',EF:dict({F:embedded,UF:embedded})}));
const instance=add(dict({Type:name('RichMediaInstance'),Subtype:name('3D'),Asset:file}));
const configuration=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('3D'),Instances:[instance]}));
const camera=[1,0,0,0,1,0,0,0,1,0,0,-40],angle=.6;
const signedView=(title,background,matrix)=>add(dict({Type:name('3DView'),XN:title,IN:title,MS:name('M'),C2W:matrix,CO:40,
    BG:dict({Type:name('3DBG'),Subtype:name('SC'),CS:name('DeviceRGB'),C:background,EA:false}),
    P:dict({Subtype:name('O'),CS:name('XNF'),N:1,F:200,OS:4,OB:name('Absolute')}),
    RM:dict({Type:name('3DRenderMode'),Subtype:name('Wireframe')})}));
const initial=signedView('Top inspection',[.92,.96,.98],camera);
const alternate=signedView('Oblique mounting view',[.99,.95,.87],
    [Math.cos(angle),Math.sin(angle),0,-Math.sin(angle),Math.cos(angle),0,0,0,1,0,0,-40]);
const content=add(dict({Type:name('RichMediaContent'),Assets:dict({Names:['maintenance-rail.stp',file]}),
    Configurations:[configuration],Views:[initial,alternate]}));
const window=dict({Type:name('RichMediaWindow'),Width:dict({Default:300,Min:220,Max:360}),Height:dict({Default:210,Min:180,Max:270}),
    Position:dict({Type:name('RichMediaPosition'),HAlign:name('Near'),VAlign:name('Far'),HOffset:27,VOffset:21})});
const presentation=add(dict({Type:name('RichMediaPresentation'),Style:name('Windowed'),Window:window,Transparent:false,Toolbar:false,NavigationPane:false}));
const settings=add(dict({Type:name('RichMediaSettings'),Activation:dict({Type:name('RichMediaActivation'),Condition:name('XA'),
    Configuration:configuration,View:initial,Presentation:presentation}),Deactivation:dict({Type:name('RichMediaDeactivation'),Condition:name('XD')})}));
const poster=stream('.88 .93 .95 rg 0 0 288 155 re f .11 .32 .46 RG 3 w 24 42 m 262 42 l 245 129 l 40 120 l h S 64 56 m 183 56 l 210 79 l S 40 120 m 88 105 l 159 136 l 245 129 l S',
    {Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,288,155],Resources:dict({})});
const annotation=add(dict({Type:name('Annot'),Subtype:name('RichMedia'),P:page,F:4,Rect:[28,64,316,219],
    Contents:'Maintenance rail model and its inspection opening position',RichMediaContent:content,RichMediaSettings:settings,AP:dict({N:poster})}));
const drawing=stream('.98 .99 1 rg 0 0 390 308 re f .17 .30 .39 rg BT /F1 20 Tf 28 267 Td (Maintenance rail inspection) Tj ET\n'
    +'BT /F1 10 Tf 28 242 Td (Two reference views for checking mount alignment.) Tj ET');
replace(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,390,308],Resources:dict({Font:dict({F1:font})}),
    Contents:drawing,Annots:[annotation]}));
replace(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
const source='https://www.iso.org/standard/77686.html';
replace(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',Extensions:dict({ISO_:[dict({
    Type:name('DeveloperExtensions'),BaseVersion:name('2.0'),ExtensionLevel:24064,ExtensionRevision:'1:2023',URL:source})]}),
    Requirements:[dict({Type:name('Requirement'),S:name('STEP'),V:name('2020.0')})]}));
const info=add(dict({Title:'Maintenance rail inspection',Creator:'mokrew test1'}));
const id={kind:'hex-bytes',data:Buffer.from(sha(step).slice(0,32),'hex')};
const pdf=writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[id,id]},'2.0');
mkdirSync(out,{recursive:true});
const filename='pdf20-step-model-window.pdf';
writeFileSync(join(out,filename),pdf);
writeFileSync(join(out,'maintenance-rail.stp'),step);
writeFileSync(join(out,'manifest.json'),JSON.stringify({filename,version:'2.0',source,sha256:sha(pdf),assetSha256:sha(step),
    provenance:'Original AP242 wireframe authored for mokrew test1, no third-party geometry.'},null,2)+'\n');
