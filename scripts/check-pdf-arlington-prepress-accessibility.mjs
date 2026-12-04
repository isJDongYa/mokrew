import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [mode, input, output] = process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && input && output);
const fixtures = resolve(input);
const proof = resolve(output);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const qpdf = process.env.MOKREW_QPDF ?? join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const pdf = join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load = file => import(pathToFileURL(join(pdf,file)).href);
const runtime = file => load('engine/pdfRuntime/'+file);
const { create } = await load('format.js');
const { parsePdfDocumentModel } = await runtime('document/pdfDocumentModel.js');
const { createPdfIncrementalUpdate } = await runtime('document/pdfIncrementalUpdate.js');
const { effectivePdfVersion } = await runtime('document/pdfDocumentHeader.js');
const { pdfDocumentPartIndex } = await runtime('document/pdfDocumentPartStructure.js');
const { readPdfAttachmentResource } = await runtime('document/pdfAttachmentStructure.js');
const { decodePdfEmbeddedStreamData } = await runtime('filters/pdfEmbeddedStreamData.js');
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const name = value => ({kind:'name',value});
const dict = entries => ({kind:'dict',entries});
const stream = (data, entries={}) => ({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const ref = (objectNumber,generationNumber=0) => ({kind:'ref',objectNumber,generationNumber});
const key = value => value.objectNumber+':'+value.generationNumber;
const source = join(fixtures,'pdf20-harbour-prepress-accessibility.pdf');
const manifestPath = join(fixtures,'manifest.json');
const uri = 'https://example.invalid/harbour-booklet';
const schemaName = 'harbour-structure.xsd';
const lexiconName = 'harbour-en.pls';
const schema = `<?xml version="1.0" encoding="UTF-8"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="${uri}">
  <xs:element name="BookletHeading" type="xs:string"/>
</xs:schema>`;
const lexicon = `<?xml version="1.0" encoding="UTF-8"?>
<lexicon xmlns="http://www.w3.org/2005/01/pronunciation-lexicon" version="1.0" alphabet="ipa" xml:lang="en">
  <lexeme><grapheme>Quayside</grapheme><phoneme>ˈkiːsaɪd</phoneme></lexeme>
</lexicon>`;
const stock = {CIP4_BackCoating:name('Matte'),CIP4_ISOPaperSubstrate:name('PS1'),CIP4_LABColorValue:[96,0.5,-2.5]};
const mailbox = '214';
const company = 'Booklet prepress department';
const finishing = 'matte back for booklet covers';

function generate() {
  const donor = readFileSync(join(dirname(fixtures),'arlington-cip4-contact-roles/pdf20-harbour-cip4-contact-roles.pdf'));
  const model = parsePdfDocumentModel(donor);
  const objects = [];
  let next = model.trailer.entries.Size;
  const put = (ref,value) => objects.push({ref,value});
  const add = value => {
    const newRef = ref(next++);
    if (value !== undefined) put(newRef,value);
    return newRef;
  };
  const attach = (filename,type,relationship,content) => {
    const embedded = add(stream(content,{Type:name('EmbeddedFile'),Subtype:name(type),
      Params:dict({Size:Buffer.byteLength(content),ModDate:'D:20261203102500Z'})}));
    return add(dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:embedded,UF:embedded}),
      AFRelationship:name(relationship)}));
  };
  const xsd = attach(schemaName,'application/xml','Schema',schema);
  const pls = attach(lexiconName,'application/pls+xml','Supplement',lexicon);
  const namespace = add(dict({Type:name('Namespace'),NS:uri,Schema:xsd,RoleMapNS:dict({BookletHeading:name('H1')})}));
  const structure = add();
  const document = add();
  const parentEntries = [];
  const kids = [];
  const redactions = [];
  const redactionBox = [42,62,182,85];
  for (const [index,page] of model.getPages().entries()) {
    const pageDict = model.resolve(page.pageRef);
    const body = decodePdfEmbeddedStreamData(model.objects,model.resolve(pageDict.entries.Contents)).toString('latin1');
    const section = add();
    const pageItems = [];
    const pageContent = body.split('\n').map(line => {
      if (!/\bBT\b.+\bET\b/u.test(line)) return '/Artifact BMC\n'+line+'\nEMC';
      const mcid = pageItems.length;
      const title = mcid === 1 && index === 0;
      const role = name(title ? 'BookletHeading' : 'P');
      const element = add(dict({Type:name('StructElem'),S:role,P:section,Pg:page.pageRef,K:mcid,
        ...(title ? {NS:namespace,T:'Harbour walking booklet'} : {})}));
      pageItems.push(element);
      return '/'+role.value+' <</MCID '+mcid+'>> BDC\n'+line+'\nEMC';
    }).join('\n');
    put(section,dict({Type:name('StructElem'),S:name('Sect'),P:document,K:pageItems}));
    kids.push(section);
    parentEntries.push(index,pageItems);
    const additions = {};
    if (index < 2) {
      const form = (program,resources={}) => add(stream(program,{Type:name('XObject'),Subtype:name('Form'),
        BBox:[0,0,140,23],Resources:dict(resources)}));
      const normal = form('1 .35 .16 RG 1 w 0.5 0.5 139 22 re S\n');
      const overlay = index === 0 ? form('.35 .06 .45 rg 0 0 140 23 re f 1 1 1 rg 10 9 120 5 re f\n') : undefined;
      const annotation = add(dict({Type:name('Annot'),Subtype:name('Redact'),Rect:redactionBox,P:page.pageRef,
        Contents:index===0 ? 'Remove the internal inventory code' : 'Remove the internal dispatch code',
        F:4,AP:dict({N:normal}),...(overlay ? {RO:overlay} :
          {OverlayText:'PUBLIC COPY',DA:'/F1 10 Tf 1 1 1 rg',Q:2,IC:[0.1,0.15,0.2]})}));
      redactions.push(key(annotation));
      additions.Annots = [annotation];
    }
    const draftCode = index<2 ? '\n/Artifact BMC\n0 g BT /F1 10 Tf 52 70 Td (INTERNAL CODE) Tj ET\nEMC' : '';
    put(page.pageRef,dict({...pageDict.entries,...additions,StructParents:index,Tabs:name('S'),
      Contents:add(stream(Buffer.from(pageContent+draftCode,'latin1')))}));
  }
  put(document,dict({Type:name('StructElem'),S:name('Document'),P:structure,K:kids}));
  put(structure,dict({Type:name('StructTreeRoot'),K:document,Namespaces:[namespace],
    AF:[xsd,pls],PronunciationLexicon:[pls],ParentTreeNextKey:kids.length,ParentTree:add(dict({Nums:parentEntries}))}));
  const root = model.trailer.entries.Root;
  put(root,dict({...model.catalog.entries,StructTreeRoot:structure,MarkInfo:dict({Marked:true}),Lang:'en'}));

  const job = pdfDocumentPartIndex(model).nodes.find(item => item.metadata?.CIP4_Root?.CIP4_Metadata);
  const jobRef = ref(...job.ref.split(':').map(Number));
  const jobEntries = model.resolve(jobRef).entries;
  const dpm = jobEntries.DPM.entries;
  const cip = dpm.CIP4_Root.entries;
  const metadata = cip.CIP4_Metadata.entries;
  const author = metadata.CIP4_Author.entries;
  const mediaRef = cip.CIP4_IntentSummary.entries.CIP4_MediaIntent[0];
  put(mediaRef,dict({...model.resolve(mediaRef).entries,...stock}));
  put(jobRef,dict({...jobEntries,DPM:dict({...dpm,CIP4_Root:dict({...cip,
    CIP4_Production:dict({Type:name('CIP4_Production'),CIP4_Resource:[dict({Mokrew_CoverFinish:finishing})]}),
    CIP4_Metadata:dict({...metadata,CIP4_Author:dict({...author,
      CIP4_Address:dict({...author.CIP4_Address.entries,CIP4_PostBox:mailbox}),
      CIP4_Company:dict({...author.CIP4_Company.entries,CIP4_DescriptiveName:company}),
    })}),
  })})}));
  const bytes = Buffer.from(createPdfIncrementalUpdate(model,{objects}));
  writeFileSync(source,bytes);
  writeFileSync(manifestPath,JSON.stringify({file:source.split('/').at(-1),sha256:hash(bytes),
    donor:hash(donor),jobRef:job.ref,structure:key(structure),schema:key(xsd),lexicon:key(pls),redactions},null,2)+'\n');
}

const driver = create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const signal = new AbortController().signal;
const alt = 'The front cover for the harbour walking booklet';

async function redactionPixels(imageBytes) {
  const image = await loadImage(imageBytes);
  const source = createCanvas(image.width,image.height);
  const context = source.getContext('2d');
  context.drawImage(image,0,0);
  const unitX = image.width/420, unitY = image.height/595;
  const count = ([x,y,width,height],predicate) => {
    const data = context.getImageData(Math.ceil(x*unitX),Math.ceil((595-y-height)*unitY),
      Math.floor(width*unitX),Math.floor(height*unitY)).data;
    let points = 0;
    for (let i=0; i<data.length; i+=4) if (predicate(data[i],data[i+1],data[i+2])) points++;
    return points;
  };
  return {purple:count([46,65,130,17],(r,g,b)=>r>70&&r<110&&g<50&&b>100&&b<140),
    leftLabel:count([48,65,56,17],(r,g,b)=>Math.min(r,g,b)>220),
    rightLabel:count([112,65,65,17],(r,g,b)=>Math.min(r,g,b)>220)};
}

async function inspectRedactions(id,manifest) {
  const results=[];
  for (const [index,ref] of manifest.redactions.entries()) {
    const proposal = await driver.project(id,{view:'redaction-preview',page:index+1,annotationId:'annot:'+ref});
    const bytes = Buffer.from(proposal.preview,'base64');
    assert.notEqual(proposal.preview,proposal.before);
    assert.equal(proposal.appearance,index===0 ? 'overlay' : 'fill');
    const pixels=await redactionPixels(bytes);
    if (index===0) assert.ok(pixels.purple>1_000,JSON.stringify(pixels));
    else assert.ok(pixels.leftLabel<10 && pixels.rightLabel>150,JSON.stringify(pixels));
    writeFileSync(join(proof,id+'-redaction-'+(index+1)+'.png'),bytes);
    results.push({...pixels,sha256:hash(bytes)});
  }
  return results;
}

function checkSnapshot(state,model,manifest) {
  const logical = state.logicalStructure;
  const namespace = logical.namespaces.find(item => item.name === uri);
  assert.deepEqual(namespace.schema,{filename:schemaName,ref:manifest.schema});
  assert.deepEqual(logical.pronunciationLexicons,[{filename:lexiconName,ref:manifest.lexicon}]);
  for (const [filename,content] of [[schemaName,schema],[lexiconName,lexicon]]) {
    const attachment = state.attachments.find(item => item.filename === filename);
    assert.ok(attachment.associations.some(item => item.ownerType === 'StructTreeRoot' && item.ownerRef === manifest.structure));
    assert.equal(Buffer.from(readPdfAttachmentResource(model,attachment.resourceId).bytes).toString(),content);
  }
  const heading = logical.elements.find(item => item.type === 'BookletHeading');
  assert.equal(heading.effectiveRole.role,'H1');
  assert.equal(heading.effectiveLanguage,'en');
  const job = state.documentParts.nodes.find(item => item.ref === manifest.jobRef).metadata.CIP4_Root;
  assert.equal(job.CIP4_Metadata.CIP4_Author.CIP4_Address.CIP4_PostBox,mailbox);
  assert.equal(job.CIP4_Metadata.CIP4_Author.CIP4_Company.CIP4_DescriptiveName,company);
  assert.deepEqual(job.CIP4_Production.CIP4_Resource,[{Mokrew_CoverFinish:finishing}]);
  const cover = job.CIP4_IntentSummary.CIP4_MediaIntent[0];
  assert.deepEqual(Object.fromEntries(Object.keys(stock).map(field=>[field,cover[field]])),
    {CIP4_BackCoating:'Matte',CIP4_ISOPaperSubstrate:'PS1',CIP4_LABColorValue:[96,0.5,-2.5]});
  return heading;
}

async function inspect(id,file,bytes,manifest) {
  execFileSync(qpdf,['--check',file]);
  const model = parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model),'2.0');
  await driver.open({id,name:file,bytes,history:[],cursor:0,cleanCursor:0});
  const state = await driver.project(id,{page:1});
  const heading = checkSnapshot(state,model,manifest);
  const renders = [];
  for (let page=1; page<=4; page++) {
    const echo = Buffer.from((await driver.render(id,page,signal)).bytes);
    const independent = execFileSync('pdftoppm',['-r','66','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
    assert.ok(echo.length > 4_000 && independent.length > 3_500);
    writeFileSync(join(proof,id+'-'+page+'-echo.png'),echo);
    writeFileSync(join(proof,id+'-'+page+'-poppler.png'),independent);
    renders.push({echo:hash(echo),poppler:hash(independent)});
  }
  return {heading,renders,redactions:await inspectRedactions(id,manifest)};
}

mkdirSync(fixtures,{recursive:true});
mkdirSync(proof,{recursive:true});
try {
  if (mode === 'generate') generate();
  const manifest = JSON.parse(readFileSync(manifestPath,'utf8'));
  const bytes = readFileSync(source);
  assert.equal(hash(bytes),manifest.sha256);
  const before = await inspect('source',source,bytes,manifest);
  driver.apply('source',{kind:'pdf.setStructureElement',elementId:before.heading.id,alternateDescription:alt});
  const saved = Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened = join(proof,'prepress-accessibility-native-reopened.pdf');
  writeFileSync(reopened,saved);
  const after = await inspect('reopened',reopened,saved,manifest);
  assert.equal(after.heading.alternateDescription,alt);
  assert.deepEqual(after.renders,before.renders);
  assert.deepEqual(after.redactions,before.redactions);
  const treeLock = readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  writeFileSync(join(proof,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
    results:[{source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:4,version:'2.0',status:'verified',
      edit:'pdf.setStructureElement',sourceRender:before.renders,reopenedRender:after.renders,
      redactionPreviews:after.redactions}]},null,2)+'\n');
  console.log('Verified printed stock, production contacts, logical roles and associated files across a native structure edit.');
} finally {
  await driver.release();
}
