import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-popup');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-popup102/package');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdfFile}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {inspectPdfAnnotationAppearances}=await load(runtime,'document/pdfAnnotationAppearanceRegistry.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {readPdfDocumentBuffer,createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const pdftoppm=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(body,entries={})=>({kind:'stream',dict:d(entries),data:Buffer.from(body)});
const filename='pdf-popup-review-window-v20.pdf';
const evidenceDate='D:20261203202000Z';
const appendixName='popup-inspection.txt';
const appendixText='Inspection note attachment for the berth sign-off.\n';
const declared=['Contents','C','OC','AF','StructParent','Lang'];
const retained=['Border','ca','CA','BM'];
const received=['AP','AS'];
const visible=[
  {text:'Inspect the berth before sign-off.',title:'Harbor reviewer',color:[.1,.45,.75],language:'en-GB',rect:[72,106,278,193],key:11},
  {text:'Vérifier la seconde rampe.',title:'Contrôle est',color:[.2,.62,.4],language:'fr-FR',rect:[72,203,278,275]},
];
function authorCorpus(malformed=false,producer='mokrew') {
  const objects=[];
  const add=(value=null)=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const set=(ref,value)=>{objects[ref.objectNumber-1].value=value};
  const root=add(), pages=add(), page=add(), structure=add(), document=add(), noteElement=add();
  const parent=add(), popup=add(), secondParent=add(), secondPopup=add();
  const layer=add(d({Type:n('OCG'),Name:'Berth comments',Intent:n('View')}));
  const attachment=add(stream(appendixText,{Type:n('EmbeddedFile'),Subtype:n('text/plain'),
    Params:d({Size:Buffer.byteLength(appendixText),ModDate:evidenceDate})}));
  const spec=add(d({Type:n('Filespec'),F:appendixName,UF:appendixName,Desc:'Local inspection details',
    AFRelationship:n('Supplement'),EF:d({F:attachment,UF:attachment})}));
  const appearance=(color,path='0 0 20 20 re f')=>add(stream(`${color.join(' ')} rg ${path}\n`,{
    Type:n('XObject'),Subtype:n('Form'),FormType:1,BBox:[0,0,20,20],Resources:d({}),
  }));
  const primaryShape=appearance(visible[0].color,'0 0 20 20 re f 1 1 1 rg 5 6 10 2 re f 5 11 10 2 re f');
  const secondaryShape=appearance(visible[1].color);
  set(parent,d({Type:n('Annot'),Subtype:n('Text'),P:page,Rect:[35,139,55,159],NM:'Berth-parent-note',
    Contents:visible[0].text,C:visible[0].color,T:visible[0].title,M:evidenceDate,Popup:popup,F:4,AP:d({N:primaryShape})}));
  set(popup,d({Type:n('Annot'),Subtype:n('Popup'),P:page,Parent:parent,Open:true,Rect:visible[0].rect,NM:'Berth-popup-note',
    Contents:'Archived alternate text.',T:'Archived alternate title',C:[.85,.1,.12],M:'D:20261201202000Z',
    OC:layer,AF:[spec],StructParent:11,Lang:visible[0].language,Border:[2,2,.75,[3,2]],ca:.3,CA:.5,BM:n('Multiply'),
    ...(malformed?{AP:d({N:d({Invalid:appearance([1,0,0])})}),AS:n('Invalid'),A:d({S:n('URI'),URI:'https://example.invalid/popup'})}:{}),
  }));
  set(secondParent,d({Type:n('Annot'),Subtype:n('Text'),P:page,Rect:[35,229,55,249],NM:'Ramp-parent-note',
    Contents:visible[1].text,Popup:secondPopup,F:4,AP:d({N:secondaryShape})}));
  set(secondPopup,d({Type:n('Annot'),Subtype:n('Popup'),P:page,Parent:secondParent,Open:false,Rect:visible[1].rect,
    Contents:'Autre texte.',T:visible[1].title,C:visible[1].color,Lang:visible[1].language}));
  set(noteElement,d({Type:n('StructElem'),S:n('Annot'),P:document,Pg:page,Lang:visible[0].language,
    Alt:visible[0].text,K:d({Type:n('OBJR'),Pg:page,Obj:popup})}));
  set(document,d({Type:n('StructElem'),S:n('Document'),P:structure,K:[noteElement]}));
  set(structure,d({Type:n('StructTreeRoot'),K:document,ParentTree:add(d({Nums:[11,noteElement]})),ParentTreeNextKey:12}));
  const body=add(stream('/Artifact BMC .94 .96 .98 rg 0 0 320 300 re f\n.15 .22 .30 rg 26 283 268 7 re f\nEMC\n'));
  set(page,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,320,300],Resources:d({}),Contents:body,
    Annots:[parent,popup,secondParent,secondPopup],Tabs:n('S')}));
  set(pages,d({Type:n('Pages'),Count:1,Kids:[page]}));
  set(root,d({Type:n('Catalog'),Pages:pages,Lang:'en-US',StructTreeRoot:structure,
    OCProperties:d({OCGs:[layer],D:d({Name:'Review window visibility',BaseState:n('ON'),Order:[layer]})})}));
  const info=add(d({Title:'Berth review popup annotation',CreationDate:evidenceDate,Producer:producer+' PDF 2.0 synthetic review'}));
  return {bytes:createPdfFile(objects,root,info,'2.0'),popup,secondPopup,layer,noteElement,spec};
}

const authored=authorCorpus();
const refKey=ref=>ref.objectNumber+':'+ref.generationNumber;
const annot=ref=>'annot:'+refKey(ref);
const popupId=annot(authored.popup);
const updateRect=[78,92,280,176];
function inspect(model,snapshot,edited=false) {
  assert.equal(model.header.version,'2.0');
  const popup=snapshot.pages[0].annotations.find(item=>item.id===popupId);
  const secondary=snapshot.pages[0].annotations.find(item=>item.id===annot(authored.secondPopup));
  const raw=model.resolve(authored.popup).entries;
  assert.deepEqual(popup.popupPresentation,{contents:visible[0].text,title:visible[0].title,color:visible[0].color,
    modifiedAt:evidenceDate,language:visible[0].language});
  assert.deepEqual(secondary.popupPresentation,{contents:visible[1].text,title:visible[1].title,color:visible[1].color,
    modifiedAt:undefined,language:visible[1].language});
  assert.notEqual(raw.Contents,popup.popupPresentation.contents);
  assert.notDeepEqual(raw.C,popup.popupPresentation.color);
  assert.deepEqual(popup.rect,edited?updateRect:visible[0].rect);
  assert.equal(popup.open,!edited);
  assert.equal(popup.structParent,visible[0].key);
  assert.equal(popup.optionalContentRef,refKey(authored.layer));
  assert.equal(raw.AP,undefined);
  assert.equal(raw.AS,undefined);
  const attachment=snapshot.attachments.find(item=>item.filename===appendixName);
  assert.equal(attachment.association,'Supplement');
  assert.deepEqual(attachment.associations,[{scope:'object',ownerRef:refKey(authored.popup),ownerType:'Annot',ownerSubtype:'Popup'}]);
  const attached=model.resolve(model.resolve(authored.spec).entries.EF.entries.F);
  assert.equal(Buffer.from(attached.data).toString('utf8'),appendixText);
  const logical=snapshot.logicalStructure;
  const structure=logical.elements.find(item=>item.ref===refKey(authored.noteElement));
  assert.deepEqual(structure.kids,[{kind:'object',ref:refKey(authored.popup),pageRef:'3:0'}]);
  assert.ok(logical.parentTree.entries.some(item=>item.key===visible[0].key && item.elementRefs.includes(refKey(authored.noteElement))),
    JSON.stringify(logical.parentTree));
  assert.equal(inspectPdfAnnotationAppearances(model).entries.find(item=>item.id===popupId).use,'interactive-popup');
  return raw;
}
async function render(path,bytes) {
  const source=createPdfPreviewDocumentSource(path,bytes,options);
  const snapshot=await source.createPreviewSnapshot(()=>'',{pageOffset:0,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],renderResources:snapshot.renderResources,browserRuntime,scale:1});
  const pixels=canvas.getContext('2d').getImageData(36,142,1,1).data;
  assert.deepEqual([...pixels].slice(0,3),visible[0].color.map(channel=>Math.round(channel*255)));
  return canvas.toBuffer('image/png');
}
const source=join(input,filename);
if (process.env.MOKREW_GENERATE_FIXTURE==='1') {
  mkdirSync(input,{recursive:true});
  writeFileSync(source,authored.bytes);
  writeFileSync(join(input,'popup-source.json'),JSON.stringify({filename,version:'2.0',sha256:hash(authored.bytes),
    popup:refKey(authored.popup),secondary:refKey(authored.secondPopup),activeLayer:refKey(authored.layer),
    declared,retained,noAppearanceState:received,source:'Authored using mokrew native PDF AST',
    standards:['ISO 32000-2:2020 Table 166, Table 186, §14.7.5.3–4, §14.13.9','https://www.iso.org/standard/75839.html',
      'https://pdf-issues.pdfa.org/32000-2-2020/clause12.html#1252-annotation-dictionaries'],
  },null,2)+'\n');
}
mkdirSync(output,{recursive:true});
const original=readFileSync(source);
assert.equal(hash(original),JSON.parse(readFileSync(join(input,'popup-source.json'),'utf8')).sha256);
const originalPopup=hash(original)==='8e6b9331947c437865f316432070ad6b2df1d443829fb60bb9361262dbdebc30';
assert.deepEqual(original,originalPopup?authorCorpus(false,'Echo Ink').bytes:authored.bytes);
execFileSync(qpdf,['--check',source]);
const model=parsePdfDocumentModel(original);
const sourceSnapshot=await readPdfDocumentBuffer(source,original,options);
const before=inspect(model,sourceSnapshot);
const hidden=await readPdfDocumentBuffer(source,original,{...options,layers:{visibility:{['ocg:'+refKey(authored.layer)]:false}}});
assert.ok(hidden.pages[0].annotations.some(item=>item.id===annot(authored.secondPopup)));
assert.ok(!hidden.pages[0].annotations.some(item=>item.id===popupId));
const session=createPdf2DocumentSession(source,original,options);
assert.equal(session.apply({kind:'pdf.updatePopupAnnotation',annotationId:popupId,pageNumber:1,x:updateRect[0],y:updateRect[1],
  width:updateRect[2]-updateRect[0],height:updateRect[3]-updateRect[1],open:false}).changed,true);
const saved=Buffer.from(session.save());
session.close();
assert.deepEqual(saved.subarray(0,original.length),original);
const target=join(output,filename.replace('.pdf','-native-reopened.pdf'));
writeFileSync(target,saved);
execFileSync(qpdf,['--check',target]);
const savedModel=parsePdfDocumentModel(saved);
const savedSnapshot=await readPdfDocumentBuffer(target,saved,options);
const reopened=inspect(savedModel,savedSnapshot,true);
for (const key of [...declared,...retained]) assert.deepEqual(reopened[key],before[key],key);

const invalid=authorCorpus(true).bytes;
const invalidFile=join(output,'rejected-popup-appearance.pdf');
writeFileSync(invalidFile,invalid);
const observed=inspectPdfAnnotationAppearances(parsePdfDocumentModel(invalid)).entries.find(item=>item.id===popupId);
assert.deepEqual(observed.appearances,{});
assert.equal(observed.state,undefined);
const rejected=(await readPdfDocumentBuffer(invalidFile,invalid,options)).pages[0].annotations.find(item=>item.id===popupId);
assert.equal(rejected.appearance,undefined);
assert.equal(rejected.appearanceState,undefined);
assert.equal(rejected.action,undefined);
const originalPng=await render(source,original);
const updatedPng=await render(target,saved);
assert.deepEqual(originalPng,updatedPng);
assert.deepEqual(await render(invalidFile,invalid),originalPng);
const independent=path=>execFileSync(pdftoppm,['-r','72','-singlefile','-png',path]);
const independentPng=independent(source);
assert.deepEqual(independent(target),independentPng);
for (const [name,png] of [['echo',originalPng],['independent',independentPng]]) writeFileSync(join(output,name+'-page.png'),png);
const evidence={source:hash(original),saved:hash(saved),validatedVersion:'2.0',annotation:popupId,declared,
  retainedWithoutPainting:retained,invalidAppearanceIgnored:received,
  raster:{echo:hash(originalPng),poppler:hash(independentPng)},attachment:hash(appendixText),
  nativeAstIncremental:true,readOriginalAndReopened:true,independentPdfSyntaxCheck:true};
writeFileSync(join(output,'popup-roundtrip.json'),JSON.stringify(evidence,null,2)+'\n');
const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
assert.match(treeLock,/^[a-f0-9]{64}$/u);
const pages=model.getPages().length;
assert.equal(savedModel.getPages().length,pages);
const version=sourceSnapshot.metadata.PDFFormatVersion;
assert.equal(version,'2.0');
assert.equal(savedSnapshot.metadata.PDFFormatVersion,version);
const rendered={echo:hash(originalPng),poppler:hash(independentPng)};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock,files:1,verified:1,unverified:0},
  results:[{status:'verified',source,sourceSha256:hash(original),reopened:target,reopenedSha256:hash(saved),
    version,pages,edit:'pdf.updatePopupAnnotation',renderers:['echo','poppler'],
    sourceRender:rendered,reopenedRender:rendered}],
},null,2)+'\n');
console.log(JSON.stringify(evidence));
