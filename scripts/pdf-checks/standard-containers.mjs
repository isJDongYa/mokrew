/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {ref, obj, name, dict} from './support/standard-session.mjs';
// Minimal independently typed containers. The audit has to opt in explicitly,
// and is restricted to the recorded digest of each local test PDF.
import {join} from 'node:path';
import {readFileSync, writeFileSync, mkdirSync} from 'node:fs';
import {sample, out, engine, compile, sha, parse} from './support/runtime.mjs';
import assert from 'node:assert/strict';
const {createAuthoredPdfAst}=await engine('document/pdfDocumentAst');
const stream=(text,entries={})=>({kind:'stream',data:Buffer.from(text,'ascii'),dict:dict(entries)});
const rgb=[0.25,0.5,0.75],white=[0.95,1,1.09];
const font=dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica')});
const fn=dict({FunctionType:2,Domain:[0,1],C0:[1,1,1],C1:[0,0,0],N:1});
const url='https://example.invalid/sample';
const bx=[10,20,30,40];
// Only the public recipient envelope and the validation key of the supplied
// signed test files are reused. No secret material is read by this generator.
const seedFiles=['comparison-38-cms-recipient-certificate.pdf','comparison-32-indexed-dss.pdf'];
const inputs=seedFiles.map(f=>sample(f));
const [encrypted,signed]=inputs.map(bytes=>parse(bytes).model);
const encryption=encrypted.resolve(encrypted.trailer.entries.Encrypt);
const cf=encrypted.resolve(encrypted.resolve(encryption.entries.CF).entries.DefaultCryptFilter).entries;
const vriKey=Object.keys(signed.resolve(signed.resolve(signed.catalog.entries.DSS).entries.VRI).entries)[0];
assert.match(vriKey,/^[A-F0-9]{40}$/u);
assert.equal(cf.CFM.value,'AESV3');
assert.equal(cf.Length,256);
assert.equal(typeof cf.Recipients[0],'string');

const regular={
    CryptFilterMap:dict({LocalCF:dict({Type:name('CryptFilter'),CFM:name('AESV2'),AuthEvent:name('DocOpen'),Length:16})}),
    ArrayOf3DNode:[dict({N:'Shape',V:true})],ArrayOf3DView:[ref(20)],
    ArrayOfCIDGlyphMetricsW:[1,[500,600]],ArrayOfCIDGlyphMetricsW2:[2,[-1000,500,880]],
    ArrayOfDifferences:[65,name('A')],ArrayOfImageAlternates:[dict({Image:ref(9),DefaultForPrinting:true})],
    ArrayOfNumberFormats:[dict({U:'cm',C:2.54})],
    ArrayOfOCConfig:[dict({Name:'First',Order:[ref(11)]})],
    ArrayOfOCUsage:[dict({Event:name('View'),Category:[name('View')],OCGs:[ref(11)]})],
    ArrayOfSoftwareIdentifiers:[dict({U:'urn:example:viewer'})],ArrayOfSubjectDN:[dict({'2.5.4.3':'Sample'})],
    ArrayOfURLs:[dict({Type:name('Filespec'),FS:name('URL'),F:url})],
    ArrayOfUserProperty:[dict({N:'Font',V:'Roman'})],ArrayOfViewports:[dict({Type:name('Viewport'),BBox:bx})],
    ArrayOfWebCaptureCommands:[ref(22)],ArrayOfWebCaptureImages:[ref(9)],ArrayOfWebCapturePages:[ref(3)],
    ArrayOfTrapNetVersionObjects:[ref(9)],ArrayOfXFA:['datasets',ref(23)],RelatedFilesArray:['more.txt',ref(24)],
    ArrayOfAttributeObjects:[dict({O:name('Layout')})],ArrayOfAttributeRevisions:[dict({O:name('Layout')}),1],
    ClassMap:dict({Note:dict({O:name('Layout')})}),DictionaryOfDictionaries:dict({Entry:dict({Label:'Label'})}),
    ColorantsDict:dict({Ink:[name('Separation'),name('Ink'),name('DeviceRGB'),fn]}),
    ShadingMap:dict({Sh1:dict({ShadingType:2,ColorSpace:name('DeviceRGB'),Coords:bx,Function:fn})}),
    SubjectDN:dict({'2.5.4.3':'Sample'}),
    CharProcMap:dict({A:ref(8)}), FontMap:dict({F1:ref(7)}),XObjectMap:dict({Im1:ref(9)}),
    URTransformParamAnnotsArray:[name('Create')],URTransformParamDocumentArray:[name('FullSave')],
    URTransformParamEFArray:[name('Import')],URTransformParamFormArray:[name('FillIn')],
    URTransformParamSignatureArray:[name('Modify')],
    ArrayOf3DTransMatrix:[1,0,0,0,1,0,0,0,1,15,30,12],
    ArrayOf_2Booleans:[true,false],ArrayOf_2DashNumbers:[4,2],ArrayOf_2Integers:[2,4],
    ArrayOf_2LineEndingsNames:[name('None'),name('OpenArrow')],ArrayOf_2NonNegativeIntegers:[0,6],
    ArrayOf_2Numbers:[2,0.5],ArrayOf_2StringsByte:['a','b'],ArrayOf_2StringsText:['e','display'],
    ArrayOf_3CenterOfRotationNumbers:[1,2,3],ArrayOf_3NonNegativeIntegers:[0,1,2],
    ArrayOf_3OrientationNumbers:[30,60,90],ArrayOf_3RGBNumbers:rgb,ArrayOf_3or4CalloutLineNumbers:[10,10,40,20,55,20],
    ArrayOf_4AnnotBorderCharacteristics:[0,0,1,[4,2]],ArrayOf_4BorderColorArrays:[rgb,[0,0,1],[1,0,0],[0,1,0]],
    ArrayOf_4BorderStyleNames:['Solid','Dashed','Double','Inset'].map(name),
    ArrayOf_4BorderThicknessNumbers:[1,2,3,4],ArrayOf_4ColourSpaceEntries:[name('DeviceRGB'),...rgb],
    ArrayOf_4Integers:bx,ArrayOf_4Numbers:bx,ArrayOf_4NumbersColorAnnotation:[0.25,0.5,0.75,0],
    ArrayOf_6Numbers:[1,0,0,1,12,45],ArrayOf_8Numbers:[10,12,15,30,25,47,52,82],
    ArrayOf_9Numbers:[1,0,0,0,1,0,0,0,1],ArrayOf_ArrayOfNumbers:[[0,1]],
    ArrayOfArraysInkList:[[10,20,12,23]],ArrayOfArraysURLStrings:[[url]],ArrayOfBooleansGeneral:[true],
    ArrayOfBlendModes:[name('Multiply')],ArrayOfClassNamesRevisions:[name('Caption'),1],
    ArrayOfCompressionFilterNames:[name('FlateDecode')],ArrayOfDashPatterns:[3,2],
    ArrayOfDigestMethod:[name('SHA256')],ArrayOfDuration:[20,1],ArrayOfFieldChoiceOpt:[['a','Visible']],
    ArrayOfFilterNames:[name('ASCII85Decode')],ArrayOfFontAndSize:[ref(7),12],
    ArrayOfGSPDashPatterns:[[3,2],0],ArrayOfIntegersGeneral:[-5],ArrayOfIntegersGreaterThanZero:[3],
    ArrayOfNamesForPrintingOrder:[name('Black')],ArrayOfNamesForProcSet:[name('PDF')],ArrayOfNamesGeneral:[name('Title')],
    ArrayOfNonNegativeIntegersGeneral:[0],ArrayOfNumbersGeneral:[1.25],ArrayOfOPI13Color:[0,0,0,1,'Black'],
    ArrayOfOPI2Inks:[name('monochrome'),'Black',0.75],ArrayOfQuadPoints:[10,30,40,30,10,20,40,20],
    ArrayOfSignatureSubFilterNames:[name('adbe.pkcs7.detached')],ArrayOfSoftwareVersions:[2],
    ArrayOfStringsASCII:['abc'],ArrayOfStringsByte:['xyz'],ArrayOfStringsText:['Text'],
    ArrayOfStringsTextOrNames:['Latin'],ArrayOfTags:[270,'Label'],ArrayOfURLStrings:[url],
    ArrayOfXRefIndexIntegers:[0,10],ArrayOfXRefWIntegers:[1,4,2],BlackpointArray:[0.1,0.2,0.3],
    CalGrayColorSpace:[name('CalGray'),dict({WhitePoint:white})],CalRGBColorSpace:[name('CalRGB'),dict({WhitePoint:white})],
    DeviceCMYKColorSpace:[name('DeviceCMYK')],DeviceGrayColorSpace:[name('DeviceGray')],DeviceRGBColorSpace:[name('DeviceRGB')],
    GammaArray:[2.2,2.1,2.4],LabRangeArray:[-80,80,-90,90],WhitepointArray:white,
    LabColorSpace:[name('Lab'),dict({WhitePoint:white})],PatternColorSpace:[name('Pattern'),name('DeviceRGB')],
    IndexedColorSpace:[name('Indexed'),name('DeviceRGB'),1,'\x00\x00\x00\x7f\x7f\x7f'],
    SeparationColorSpace:[name('Separation'),name('Ink'),name('DeviceRGB'),fn],
    DeviceNColorSpace:[name('DeviceN'),[name('Ink')],name('DeviceRGB'),fn],
    ArrayOf4Functions:Array.from({length:4},()=>dict({FunctionType:2,Domain:[0,1],C0:[0],C1:[1],N:1})),ArrayOfFunctions:[fn],
    ArrayOfActions:[dict({S:name('GoTo'),D:[ref(3),name('Fit')]})],
    ArrayOfFileSpecifications:[dict({Type:name('Filespec'),F:'local.txt',UF:'local.txt'})],
    ArrayOfAnnots:[ref(10)],ArrayOfActionHideAnnots:[ref(10)],ArrayOfPages:[ref(3)],
    ArrayOfPageTreeNodeKids:[ref(3)],ArrayOfStreamsGeneral:[ref(8)],ArrayOfStructElem:[ref(5)],
    ArrayOfStructElemKids:[ref(6)],ArrayOfStructElemParentTree:[ref(6)],ArrayOfAnnotStates:[name('On')],
    ArrayOfFonts:[ref(7)],ArrayOfOCG:[ref(11)],ArrayOfOCGindirect:[ref(11)],ArrayOfOptContentGroups:[ref(11)],
    ArrayOfOptContentOrderElements:[ref(11)],ArrayOfOptContentOrders:[ref(11)],ArrayOfOCGState:[name('ON'),ref(11)],
    ArrayOfArraysRBGroups:[[ref(11)]],VisibilityExpressionArray:[name('Not'),ref(11)],
    ColorSpaceMap:dict({CS1:name('DeviceRGB')}),GraphicsStateParameterMap:dict({G1:dict({Type:name('ExtGState'),LW:1})}),
    DictionaryOfFunctions:dict({Ink:fn}),DestsMap:dict({Landing:[ref(3),name('Fit')]}),
    RoleMap:dict({Headline:name('H1')}),AppearanceSubDict:dict({Normal:ref(12)}),
    RichMediaCommandArray:[true],
};
const modern={
    CryptFilterPublicKeyMap:dict({PublicCF:dict({Type:name('CryptFilter'),...cf})}),
    VRIMap:dict({[vriKey]:dict({Type:name('VRI'),TU:'D:20260912093000Z'})}),
    RoleMapNS:dict({Heading:name('H1')}),ArrayOf_RoleMapNS:[name('P'),ref(27)],
    ArrayOf3PDUNames:['M','SQM','DEG'].map(name),ArrayOf_3Numbers:[-1,0,1],
    ArrayOfNamesInPtData:[name('LAT')],ArrayOfPaths:[0,1,2,3,4,5],
    ArrayOfArraysPaths:[[1,2]],ArrayOfXPTSValues:[1.25],
    ArrayOfNamespace:[dict({Type:name('Namespace'),NS:'https://example.invalid/ns'})],
};
for(const [key,v] of Object.entries({0:[name('Fit')],1:[name('FitH'),141],4:[name('FitR'),...bx],XYZ:[name('XYZ'),12,50,1.5]})){
    regular['Dest'+key+'Array']=[ref(3),...v];
    modern['Dest'+key+'StructArray']=[ref(6),...v];
}

for (const key of ['ArrayOfFileSpecifications','ArrayOfURLs','RichMediaCommandArray']) {
    modern[key]=regular[key];
    delete regular[key];
}
const secondFile=dict({Type:name('Filespec'),F:'second.txt',UF:'second.txt'});
modern.ArrayOfAFFileSpecifications=[dict({Type:name('Filespec'),F:'more.txt',UF:'more.txt',
    AFRelationship:name('Data'),EF:dict({F:ref(24),UF:ref(24)})})];
function build(rows,version){
    const cases=rows.map(([key,value],i)=>obj(28+i,dict({XXSchema:name(key),XXValue:value})));
    const objects=[
        obj(1,dict({Type:name('Catalog'),Pages:ref(2),StructTreeRoot:ref(4),MarkInfo:dict({UserProperties:true}),
            OCProperties:dict({OCGs:[ref(11),ref(15)],D:dict({Order:[ref(11),ref(15)]})}),
            ...(version==='2.0'?{Version:name(version)}:{}),XXPeers:dict(Object.fromEntries([7,13,14,15,16,17,18,19,25,26].map(i=>['Peer'+i,ref(i)]))),
            XXContainers:cases.map(x=>x.ref)})),
        obj(2,dict({Type:name('Pages'),Kids:[ref(3),ref(14)],Count:2})),
        obj(3,dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,120,180],Resources:dict({}),SeparationInfo:dict({Pages:[ref(3),ref(14)],DeviceColorant:name('Black')}),Annots:[ref(10),ref(13)]})),
        obj(4,dict({Type:name('StructTreeRoot'),K:ref(5)})),
        obj(5,dict({Type:name('StructElem'),S:name('Document'),P:ref(4),K:[ref(6),ref(16)]})),
        obj(6,dict({Type:name('StructElem'),S:name('P'),P:ref(5),Pg:ref(3)})),
        obj(7,font),obj(8,stream('500 0 d0\n')),
        obj(9,stream('X',{Type:name('XObject'),Subtype:name('Image'),Width:1,Height:1,ColorSpace:name('DeviceGray'),BitsPerComponent:8})),
        obj(10,dict({Type:name('Annot'),Subtype:name('Text'),P:ref(3),Rect:bx,Contents:'Note',AP:dict({N:ref(12)})})),
        obj(11,dict({Type:name('OCG'),Name:'Group'})),obj(12,stream('0 0 4 4 re f\n',{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,4,4],Resources:dict({})})),
        obj(13,dict({Type:name('Annot'),Subtype:name('Text'),P:ref(3),Rect:[50,20,70,40],Contents:'Next',AP:dict({N:ref(12)})})),
        obj(14,dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,120,180],Resources:dict({}),
            SeparationInfo:dict({Pages:[ref(3),ref(14)],DeviceColorant:name('Cyan')})})),
        obj(15,dict({Type:name('OCG'),Name:'Group B'})),
        obj(16,dict({Type:name('StructElem'),S:name('P'),P:ref(5),Pg:ref(14)})),
        obj(17,dict({...font.entries,BaseFont:name('Courier')})),obj(18,stream('q Q\n')),
        obj(19,dict({Type:name('3DView'),XN:'View B'})),obj(20,dict({Type:name('3DView'),XN:'View A'})),
        obj(21,dict({Type:name('Filespec'),F:'readme.txt',UF:'readme.txt'})),obj(22,dict({URL:url})),
        obj(23,stream('<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"/>')),
        obj(24,stream('Text\n',{Type:name('EmbeddedFile'),Subtype:name('text/plain'),Params:dict({Size:5,ModDate:'D:20260912093000Z'})})),
        obj(25,stream('Z',{Type:name('XObject'),Subtype:name('Image'),Width:1,Height:1,ColorSpace:name('DeviceGray'),BitsPerComponent:8})),
        obj(26,dict({URL:url+'/next'})),obj(27,dict({Type:name('Namespace'),NS:'http://iso.org/pdf2/ssn'})),
        ...cases,
    ];
    const bytes=compile(createAuthoredPdfAst(objects,ref(1)));
    const check=parse(bytes,{strictSyntax:true,strictPageTree:true,repairPageTree:false});
    assert.equal(check.source.effectiveVersion,version);
    return bytes;
}
const manifest={};
for(const [rows,version] of [[regular,'1.7'],[modern,'2.0']]){
    // Test required positions with the optional tail absent, then use
    // a second complete tuple for the permitted optional positions.
    const optional={ArrayOfPaths:2,ArrayOf_3or4CalloutLineNumbers:4,ArrayOf_4AnnotBorderCharacteristics:3,
        PatternColorSpace:1,ArrayOfClassNamesRevisions:1,ArrayOfAttributeRevisions:1};
    const cases=Object.entries(rows).flatMap(([k,v])=>optional[k] ? [[k,v.slice(0,optional[k])],[k,v]] : k==='ArrayOfFileSpecifications' ? [[k,v],[k,[...v,secondFile]]] : [[k,v]]);
    const bytes=build(cases,version);
    const digest=sha(bytes);
    const file='pdf-containers-'+version+'-'+digest.slice(0,14)+'.pdf';
    const folder=join(out,'fixtures');
    mkdirSync(folder,{recursive:true});
    writeFileSync(join(folder,file),bytes);
    assert.equal(sha(readFileSync(join(folder,file))),digest);
    manifest[digest]={version,file,cases:cases.map(([k])=>k),seeds:seedFiles.map((file,i)=>({file,sha:sha(inputs[i])}))};
}
writeFileSync(join(out,'containers.json'),JSON.stringify(manifest,null,2));
