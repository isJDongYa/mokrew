import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const fixture = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-catalog');
const root = resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE
  ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const mod = name => import(pathToFileURL(join(root, 'dist/engine/pdfRuntime', name)).href);
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { readPdfDocumentBuffer, readPdfDocumentModel } = await mod('pdfEngine.js');
const { readPdfXmpPacket, writePdfXmpPacket } = await mod('document/pdfXmpPacket.js');
const { parsePdfDocumentModel } = await mod('document/pdfDocumentModel.js');
const { decodePdfStreamData } = await mod('filters/pdfFilters.js');
const { readPdfAttachmentResource } = await mod('document/pdfAttachmentStructure.js');
const { createPdfCleanCopy } = await mod('editing/pdfCleanCopy.js');
const source = 'pdf-43-harbor-xmp-and-output-intents.pdf';
mkdirSync(output, { recursive: true });

const read = name => readFileSync(join(fixture, name));
const snapshot = (name, bytes = read(name)) => readPdfDocumentBuffer(join(fixture, name), bytes, { pageOffset: 0, pageLimit: 2 });
const raster = async (filename, tag, page = 1) => {
  const prefix = join(output, tag);
  const command = spawnSync('pdftoppm', ['-f', String(page), '-l', String(page), '-r', '72', '-singlefile', '-png', filename, prefix]);
  assert.equal(command.status, 0, String(command.stderr));
  const bitmap = await loadImage(prefix + '.png');
  const canvas = createCanvas(bitmap.width, bitmap.height);
  const ctx = canvas.getContext('2d');
  ctx.drawImage(bitmap, 0, 0);
  return { width: bitmap.width, height: bitmap.height, pixels: ctx.getImageData(0, 0, bitmap.width, bitmap.height).data };
};
const authorities = value => value.profileDeclarations.map(item => [item.family, item.label]).sort();
const contentPixels = (bitmap, x, y) => [...bitmap.pixels.subarray((y * bitmap.width + x) * 4, (y * bitmap.width + x) * 4 + 4)];

test('PDF-P103/P104/P108/P127/P128/P315 and PDF-E138/E139 parse alternative prefixes and write Catalog metadata without changing page content', async () => {
  const state = await snapshot(source);
  assert.equal(state.documentMetadata.title, 'Harbor XMP index');
  assert.equal(state.documentMetadata.producer, 'Test Producer & Port');
  assert.equal(state.documentMetadata.description, 'Two pages & two profile scopes');
  assert.equal(state.documentMetadata.keywords, 'initial harbor');
  assert.equal(state.documentMetadata.author, 'North Pier team');
  assert.equal(state.documentMetadata.creatorTool, 'Fixture author');
  assert.equal(state.documentMetadata.createDate, '2024-08-31T00:00:00Z');
  assert.equal(state.documentLanguage, 'en-GB');
  assert.deepEqual(authorities(state), [['PDF/A','PDF/A-4f'],['PDF/UA','PDF/UA-2']]);
  assert.deepEqual(state.objectMetadata.map(item => [item.ownerRef, item.ref, item.pageNumber, item.title]),
    [['3:0', '8:0',1,'Harbor XMP index'],['4:0','12:0',2,'Dockside object metadata']]);
  assert.deepEqual(state.outputIntents.map(item => [item.pageNumber ?? null, item.outputConditionIdentifier, item.destinationOutputProfile.colorComponents]),
    [[null,'Harbor display',3],[2,'Dockside page profile',3]]);
  assert.ok(state.outputIntents.every(item => item.destinationOutputProfile.byteLength > 550));
  assert.equal(state.pages.length, 2);
  assert.match(state.pages[0].textItems.map(item => item.text).join(' '), /Harbor metadata witness/);
  const original = read(source);
  const session = createPdf2DocumentSession(source, original);
  assert.throws(() => session.apply({ kind:'pdf.setCatalogMetadata', language: 'en_GB' }), /BCP 47/);
  assert.throws(() => session.apply({ kind:'pdf.setCatalogMetadata', xmp: { profile: 'PDF/A' } }), /Invalid PDF XMP/);
  const applied = session.apply({ kind: 'document.batch', commands: [
    { kind:'pdf.setCatalogMetadata', xmp: { title: '码头归档 & Pier <3>', description: 'Reopened briefing', author: '维修班', keywords: 'round trip' } },
    { kind:'pdf.setCatalogMetadata', language:'zh-Hans-CN' },
  ]});
  assert.ok(applied.changedNodeIds.includes('pdf:object:1:0'));
  assert.equal(applied.changedNodeIds.length, 2, 'Catalog and new XMP stream only');
  assert.ok(session.undo());
  assert.equal((await readPdfDocumentModel(source, session.ast().model)).documentLanguage, 'en-GB');
  assert.ok(session.redo());
  const saved = session.save();
  assert.deepEqual(saved.subarray(0, original.length), original, 'native incremental update starts with the exact original bytes');
  const path = join(output, 'pdf-43-native-catalog-reopened.pdf');
  writeFileSync(path, saved);
  const reopened = createPdf2DocumentSession(path, readFileSync(path));
  const refreshed = await readPdfDocumentModel(path, reopened.ast().model);
  assert.match(refreshed.documentMetadata.title, /^码头归档 & Pier <3>$/);
  assert.equal(refreshed.documentMetadata.description, 'Reopened briefing');
  assert.equal(refreshed.documentMetadata.author, '维修班');
  assert.equal(refreshed.documentMetadata.keywords, 'round trip');
  assert.equal(refreshed.documentLanguage, 'zh-Hans-CN');
  assert.deepEqual(refreshed.objectMetadata, state.objectMetadata, 'shared page metadata remains unchanged');
  assert.deepEqual(authorities(refreshed), authorities(state));
  assert.deepEqual(refreshed.outputIntents, state.outputIntents);
  const model = reopened.ast().model;
  const packet = model.resolve(model.catalog.entries.Metadata);
  const xml = decodePdfStreamData(packet.data, packet.dict).toString('utf8');
  assert.match(xml, /Hafenakte|港湾文書/u);
  assert.match(xml, /Bathymetry team/u);
  assert.match(xml, /<survey:SurveyId>HARBOR-43<\/survey:SurveyId>/u);
  assert.match(xml, /Pier &lt;3&gt;/u);
  const beforeRender = await raster(join(fixture, source), 'pdf-43-before');
  const afterRender = await raster(path, 'pdf-43-after');
  assert.deepEqual(afterRender, beforeRender);
  const [r, g, b] = contentPixels(afterRender,60,120);
  assert.ok(b > g && g > r, 'the saved PDF visibly paints the original blue rectangle');
  assert.deepEqual(await raster(path, 'pdf-43-page2-after', 2), await raster(join(fixture, source), 'pdf-43-page2-before', 2));
  reopened.close();
  session.close();
});

test('PDF-P129/P130/P131/P132/P316/P318 distinguish format identifiers and explicit external print profile references', async () => {
  const family = 'comparison-43-engineering-identifiers.pdf';
  const external = 'comparison-43-external-press-identifiers.pdf';
  const legacy = 'comparison-43-legacy-pdfx-info.pdf';
  const rasterName = 'comparison-43-pdf-raster1-declaration.pdf';
  assert.deepEqual(authorities(await snapshot(family)), [['PDF/A','PDF/A-4e'],['PDF/E','PDF/E-1']]);
  const press = await snapshot(external);
  assert.deepEqual(authorities(press), [['PDF/VT','PDF/VT-2'],['PDF/X','PDF/X-4p']]);
  assert.equal(press.outputIntents[0].externalProfile.name, 'External press RGB');
  assert.equal(press.outputIntents[0].externalProfile.colorSpace, 'RGB ');
  assert.equal(press.outputIntents[0].externalProfile.iccVersion, '04300000');
  assert.match(press.outputIntents[0].externalProfile.checksum, /^[a-f0-9]{32}$/u);
  assert.deepEqual(press.outputIntents[0].externalProfile.urls, ['https://example.invalid/press/profile.icc']);
  assert.deepEqual(authorities(await snapshot(legacy)), [['PDF/X','PDF/X-1a:2003']]);
  assert.deepEqual(authorities(await snapshot(rasterName)), [['PDF/R','PDF/R-1']]);
  for (const name of [family, external, legacy, rasterName]) {
    const session = createPdf2DocumentSession(name, read(name));
    session.apply({ kind:'pdf.setCatalogMetadata', language:'en-GB' });
    const saved = session.save();
    const saveAs = join(output, name.replace('.pdf','-reopened.pdf'));
    writeFileSync(saveAs, saved);
    const original = await snapshot(name);
    const updated = await snapshot(name, saved);
    assert.equal(updated.documentLanguage, 'en-GB');
    assert.deepEqual(updated.outputIntents, original.outputIntents);
    assert.deepEqual(updated.profileDeclarations, name === rasterName ? [] : original.profileDeclarations,
      'a general incremental PDF update must not re-declare a new PDF/R revision');
    const rasterized = await raster(saveAs, name.replace('.pdf','-reopened'));
    assert.deepEqual(rasterized, await raster(join(fixture, name), name.replace('.pdf','')));
    const sample = contentPixels(rasterized, name === rasterName ? 75 : 60, 120);
    assert.ok(sample[2] > sample[0], 'the independent viewer paints the target content after native save');
    session.close();
  }
});

test('PDF-E138 creates a standards-based XMP packet and leaves malformed source metadata byte-exact until an explicit repair', async () => {
  const values = { title:'New packet', author:'Harbor', keywords:'a & b', description:'説明' };
  const first = writePdfXmpPacket(undefined, values);
  assert.deepEqual(readPdfXmpPacket(first).properties, values);
  const reset = writePdfXmpPacket(first, { keywords: null });
  assert.equal(readPdfXmpPacket(reset).properties.keywords, undefined);
  assert.equal(readPdfXmpPacket(reset).properties.description, '説明');
  const brokenSource = read(source);
  const brokenMarker = Buffer.from('</text:title>');
  const at = brokenSource.indexOf(brokenMarker);
  assert.ok(at > 1);
  brokenSource[at+3] = 0x71;
  const malformed = await snapshot(source, brokenSource);
  assert.equal(malformed.documentMetadata.invalidXml, true);
  assert.match(malformed.pages[0].textItems.map(item => item.text).join(' '), /Harbor metadata witness/);
  const bad = createPdf2DocumentSession(source, brokenSource);
  assert.throws(() => bad.apply({ kind:'pdf.setCatalogMetadata', xmp: { title:'Invalid input cannot be rewritten' } }), /PDF XMP/);
  assert.deepEqual(bad.save(), brokenSource);
  assert.ok(parsePdfDocumentModel(brokenSource).catalog.entries.Metadata);
  bad.close();
});

test('PDF-P105/P106/P107/P109 and PDF-E137 inspect a document part tree and move its page boundary in the native PDF', async () => {
  const name = 'pdf-45-harbor-variable-print-parts.pdf';
  const original = read(name);
  const state = await snapshot(name);
  const parts = state.documentParts;
  assert.equal(parts.ref,'8:0');
  assert.equal(parts.rootNodeId,'dpart:9:0');
  assert.equal(parts.recordLevel,1);
  assert.deepEqual(parts.nodeNameList,['Document','Press batch']);
  assert.deepEqual(parts.issues,[]);
  assert.deepEqual(parts.nodes.map(node => [node.id, node.parentRef, node.levelName, node.childGroups, node.pageStart, node.pageEnd]), [
    ['dpart:9:0', '8:0', 'Document', [['dpart:10:0','dpart:11:0']], undefined, undefined],
    ['dpart:10:0', '9:0', 'Press batch', [], 1, 1],
    ['dpart:11:0', '9:0', 'Press batch', [], 2, 3],
  ]);
  assert.deepEqual(parts.nodes[1].metadata,{ Batch:'North Pier', Copies:18, Spec:{Paper:'Coated',Check:true}, Marks:['Blue','Teal'] });
  assert.deepEqual(authorities(state), [['PDF/VT','PDF/VT-3']]);
  const session = createPdf2DocumentSession(name, original);
  assert.throws(() => session.apply({ kind:'pdf.setDocumentPartRanges', ranges:[{id:'dpart:10:0',start:1,end:2}] }), /every page once/u);
  assert.deepEqual(session.save(),original);
  session.apply({ kind:'pdf.setCatalogMetadata', language:'en-GB' });
  assert.deepEqual((await readPdfDocumentModel(name,session.ast().model)).documentParts, parts,
    'the document part tree survives an unrelated Catalog edit');
  const edit = { kind:'pdf.setDocumentPartRanges', ranges:[{id:'dpart:10:0',start:1,end:2},{id:'dpart:11:0',start:3,end:3}] };
  const result = session.apply(edit);
  assert.deepEqual([...result.changedNodeIds].sort(),['pdf:object:10:0','pdf:object:11:0','pdf:object:4:0']);
  assert.ok(session.undo());
  assert.deepEqual((await readPdfDocumentModel(name,session.ast().model)).documentParts, parts);
  assert.ok(session.redo());
  const file = join(output,'pdf-45-native-parts-reopened.pdf');
  const saved = session.save();
  assert.deepEqual(saved.subarray(0,original.length),original);
  writeFileSync(file,saved);
  const reopen = createPdf2DocumentSession(file,readFileSync(file));
  const model = reopen.ast().model;
  const after = await readPdfDocumentModel(file,model);
  assert.deepEqual(after.documentParts.nodes.map(node => [node.pageStart,node.pageEnd]),[[undefined,undefined],[1,2],[3,3]]);
  assert.deepEqual(after.documentParts.nodes.map(node => node.metadata),parts.nodes.map(node => node.metadata));
  assert.deepEqual(model.getPages().map(page => page.dict.entries.DPart.objectNumber),[10,10,11]);
  assert.deepEqual(authorities(after),authorities(state));
  for (const pp of [1,2,3]) {
    assert.deepEqual(await raster(file,'pdf-45-after-'+pp,pp),await raster(join(fixture,name),'pdf-45-before-'+pp,pp));
  }
  reopen.close();
  session.close();
});

test('PDF-P111/P112/P114 and PDF-E247/E248 preserve all associated-file scopes and appearance when replacing an attachment', async () => {
  const name = 'pdf-44-harbor-multiscope-associated-files.pdf';
  const original = read(name);
  const state = await snapshot(name);
  const attachment = name => state.attachments.find(item => item.filename === name);
  assert.deepEqual(state.attachments.map(item => item.filename).sort(),[
    'manifest.csv','mirror.csv','object-note.txt','page-auxiliary.txt',
  ]);
  const manifest = attachment('manifest.csv');
  assert.equal(manifest.association,'Data');
  const scopeList = item => item.associations.map(claim => [claim.scope,claim.ownerRef,claim.pageNumber ?? null]).sort();
  assert.deepEqual(scopeList(manifest),[
    ['document','1:0',null],['object','11:0',null],['object','16:0',null],['page','3:0',1],
  ]);
  assert.deepEqual(scopeList(attachment('page-auxiliary.txt')),[['page','3:0',1]]);
  assert.equal(attachment('page-auxiliary.txt').association,'Supplement');
  assert.deepEqual(scopeList(attachment('object-note.txt')),[['object','16:0',null]]);
  assert.equal(attachment('object-note.txt').association,'Source');
  const session = createPdf2DocumentSession(name,original);
  const id = manifest.id;
  const mirror = attachment('mirror.csv');
  const bytes = Buffer.from('item,weight\ncrane,31\n');
  assert.equal(readPdfAttachmentResource(session.ast().model,id).bytes.toString(),'item,weight\ncrane,18\n');
  session.apply({kind:'pdf.updateAttachment',attachmentId:id,association:'Alternative'});
  const updated = await readPdfDocumentModel(name,session.ast().model);
  assert.equal(updated.attachments.find(item => item.id === id).association,'Alternative');
  assert.throws(() => session.apply({kind:'pdf.updateAttachment',attachmentId:attachment('page-auxiliary.txt').id,association:null}), /require an AFRelationship/u);
  session.apply({kind:'pdf.updateAttachment',attachmentId:id,dataBase64:bytes.toString('base64'),contentType:'text/csv'});
  const saved = session.save();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const path = join(output,'pdf-44-native-associated-files-reopened.pdf');
  writeFileSync(path,saved);
  const reopened = createPdf2DocumentSession(path,readFileSync(path));
  const model = reopened.ast().model;
  const after = await readPdfDocumentModel(path,model);
  const updatedManifest = after.attachments.find(item => item.id === id);
  assert.equal(updatedManifest.association,'Alternative');
  assert.deepEqual(scopeList(updatedManifest),scopeList(manifest));
  assert.deepEqual(readPdfAttachmentResource(model,id).bytes,bytes);
  const annotationAttachment = after.pages[0].annotations.find(item => item.id === 'annot:11:0').fileAttachment;
  assert.equal(annotationAttachment.filename,manifest.filename);
  assert.deepEqual(readPdfAttachmentResource(model,annotationAttachment.resourceId).bytes,bytes);
  assert.equal(readPdfAttachmentResource(model,mirror.id).bytes.toString(),'item,weight\ncrane,18\n');
  const fileSpec = model.resolve(model.catalog.entries.AF[0]);
  const ef = model.resolve(fileSpec.entries.EF);
  assert.deepEqual(ef.entries.UF,ef.entries.F,'true platform aliases are updated together');
  assert.equal(model.resolve(ef.entries.DOS).data.toString(),'platform version');
  assert.equal(model.resolve(model.getPages()[0].dict.entries.Annots[0]).entries.AP.entries.N.objectNumber,15);
  const beforeRaster = await raster(join(fixture,name),'pdf-44-attachment-before');
  const afterRaster = await raster(path,'pdf-44-attachment-after');
  assert.deepEqual(afterRaster,beforeRaster);
  const [red,green,blue] = contentPixels(afterRaster,55,220);
  assert.ok(blue > red && red > green,'the original violet custom attachment appearance is visible');
  reopened.close();
  session.close();
});

test('PDF-P091/P092/P100/P101/P110/P116 and PDF-P117/P119/P121–P126/P317 retain resources and resolve tagged content', async () => {
  const name = 'pdf-46-harbor-tagged-catalog.pdf';
  const original = read(name);
  const state = await snapshot(name);
  const { catalogResources, logicalStructure, nameTrees } = state;
  const named = nameTrees.find(tree => tree.name === 'Dests');
  assert.deepEqual(named.nodes.map(({ref,depth,entryCount,kidCount}) => [ref,depth,entryCount,kidCount]),[['8:0',0,0,1],['9:0',1,2,0]]);
  assert.deepEqual(named.entries.map(entry => [entry.key,entry.sourceNodeLimits]),[
    ['berth',['berth','continuation']],['continuation',['berth','continuation']],
  ]);
  assert.deepEqual(catalogResources.numberTrees.map(tree => [tree.name,tree.nodes.map(node=>node.limits ?? null),tree.entries.map(entry=>entry.key)]),[
    ['PageLabels',[null,[0,0],[1,1]],[0,1]],['ParentTree',[null,[0,0],[1,1]],[0,1]],
  ]);
  assert.deepEqual(state.pageLabels.map(item => item.label),['Page i','Berth-18']);
  assert.deepEqual(catalogResources.thumbnails,[{pageNumber:1,ref:'13:0',width:2,height:2,byteLength:12}]);
  assert.deepEqual(catalogResources.articleThreads.map(thread=>[thread.title,thread.closed,thread.beads.map(bead => [bead.pageNumber,bead.rect,bead.readingOrder])]),[
    ['Survey route',true,[[1,[40,112,184,267],1],[2,[44,100,204,260],1]]],
  ]);
  assert.deepEqual(catalogResources.pieceInfo.map(piece=>[piece.application,piece.pageNumber,piece.privateRef,piece.privateType]),[
    ['HarborArchive',undefined,'32:0','dict'],['HarborScan',1,undefined,'string'],
  ]);
  assert.equal(catalogResources.collection.view,'T');
  assert.equal(catalogResources.collection.initialDocument,'berth-attachments.csv');
  assert.deepEqual(catalogResources.collection.sort,[{key:'Batch',ascending:false},{key:'Author',ascending:true}]);
  assert.deepEqual(catalogResources.collection.fields.map(field=>[field.name,field.order,field.visible,field.editable]),[
    ['Batch number',0,true,false],['Owner',1,false,true],
  ]);
  assert.deepEqual(authorities(state),[['PDF/UA','PDF/UA-2']]);
  assert.deepEqual(logicalStructure.namespaces.map(ns => [ns.name,ns.standard]),[
    ['http://iso.org/pdf2/ssn','PDF2.0'],['urn:harbor:tags',undefined],['http://iso.org/pdf/ssn','PDF1.7'],
  ]);
  assert.deepEqual(logicalStructure.elements.map(item=>[item.type,item.effectiveRole.role,item.effectiveRole.namespace.standard,item.effectiveLanguage]),[
    ['Document','Document','PDF2.0','fr-FR'],['Heading','H1','PDF2.0','fr-FR'],['Figure','Figure','PDF2.0','fr-FR'],
    ['CustomPara','P','PDF1.7','es-ES'],['P','P','PDF1.7','fr-FR'],
  ]);
  const figure = logicalStructure.elements.find(item=>item.type==='Figure');
  assert.equal(figure.alternateDescription,'Blue rectangle representing the north berth');
  assert.deepEqual(figure.classes,['FigureCompact']);
  assert.deepEqual(figure.attributes.map(value => [value.owner,value.revision,value.values.BBox]),[['Layout',1,[42,120,160,196]]]);
  assert.deepEqual(logicalStructure.classMap[0].attributes[0].values,{Placement:'Block',Width:118});
  assert.equal(logicalStructure.classMap[0].attributes[0].revision,2);
  assert.deepEqual(logicalStructure.unlinkedElements,{orphanedRefs:['39:0'],unlinkedRefs:[]});
  assert.deepEqual(state.pages[0].markedContent.map(mark=>[mark.tag,mark.mcid,mark.elementIds,mark.language]),[
    ['Heading',0,['struct:23:0'],undefined],['Figure',1,['struct:24:0'],undefined],['Artifact',undefined,undefined,undefined],['P',2,['struct:25:0'],'es-ES'],
  ]);
  assert.deepEqual(state.pages[0].markedContent.find(mark=>mark.artifact).properties,{
    Type:'/Pagination',Subtype:'/Header',BBox:[17,285,230,291],Attached:['/Top'],
  });
  assert.deepEqual(state.pages[1].markedContent[0].elementIds,['struct:28:0']);
  const session = createPdf2DocumentSession(name,original);
  session.apply({kind:'pdf.setCatalogMetadata',xmp:{title:'Harbor catalog resupplied'}});
  const saved = session.save();
  const path = join(output,'pdf-46-native-tagged-catalog-reopened.pdf');
  assert.deepEqual(saved.subarray(0,original.length), original);
  writeFileSync(path,saved);
  const reopened = createPdf2DocumentSession(path,readFileSync(path));
  const model = reopened.ast().model;
  const after = await readPdfDocumentModel(path,model);
  assert.equal(after.documentMetadata.title,'Harbor catalog resupplied');
  for (const attribute of ['catalogResources','logicalStructure','nameTrees','pageLabels']) assert.deepEqual(after[attribute],state[attribute]);
  assert.deepEqual(after.pages.map(page=>page.markedContent),state.pages.map(page=>page.markedContent));
  assert.deepEqual([...model.resolve(model.getPages()[0].dict.entries.Thumb).data],[23,55,111,25,64,113,21,55,126,48,90,144]);
  const archive = model.resolve(model.catalog.entries.PieceInfo.entries.HarborArchive);
  assert.equal(model.resolve(archive.entries.Private).entries.Registry,'Harbor private catalog data');
  for (const page of [1,2]) {
    assert.deepEqual(await raster(path,'pdf-46-after-'+page,page),await raster(join(fixture,name),'pdf-46-before-'+page,page));
  }
  reopened.close();
  session.close();
});

test('PDF-E250/E251/E252 edit structure roles, descriptions and sibling reading order without changing visual page content', async () => {
  const name = 'pdf-46-harbor-tagged-catalog.pdf';
  const original = read(name);
  const base = await snapshot(name);
  const session = createPdf2DocumentSession(name,original);
  const originalElement = base.logicalStructure.elements.find(item => item.id === 'struct:24:0');
  const changed = { kind:'pdf.setStructureElement', elementId:originalElement.id, role:'Formula',
    alternateDescription:'蓝色泊位示意 · berth plan' };
  const order = { kind:'pdf.setStructureOrder', parentId:'struct:22:0', order:['struct:23:0','struct:25:0','struct:24:0','struct:28:0'] };
  assert.throws(() => session.apply({...changed,elementId:'struct:39:0'}), /reachable/u);
  assert.throws(() => session.apply({...changed,role:'unmapped-role'}), /not defined/u);
  assert.throws(() => session.apply({...order,order:order.order.map((id,index) => index === 1 ? order.order[0] : id)}), /exactly/u);
  const revision = session.apply({kind:'document.batch',commands:[changed,order]});
  // This fixture has no Info dictionary. Saving the modification date also updates the trailer.
  assert.deepEqual([...revision.changedNodeIds].sort(),['pdf:document','pdf:object:22:0','pdf:object:24:0','pdf:object:40:0']);
  const model = session.ast().model;
  assert.equal(model.trailer.entries.Info.objectNumber,40);
  const info = model.resolve(model.trailer.entries.Info).entries;
  assert.deepEqual(Object.keys(info),['ModDate']);
  assert.match(info.ModDate,/^D:\d{14}Z$/u);
  assert.ok(session.undo());
  assert.deepEqual((await readPdfDocumentModel(name,session.ast().model)).logicalStructure,base.logicalStructure);
  assert.ok(session.redo());
  const saved = session.save();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const file = join(output,'pdf-46-native-structures-edited-reopened.pdf');
  writeFileSync(file,saved);
  const reopened = createPdf2DocumentSession(file,readFileSync(file));
  const after = await readPdfDocumentModel(file,reopened.ast().model);
  const element = after.logicalStructure.elements.find(item => item.id === originalElement.id);
  assert.equal(element.type,'Formula');
  assert.equal(element.alternateDescription,'蓝色泊位示意 · berth plan');
  assert.deepEqual(element.kids,originalElement.kids);
  assert.equal(element.effectiveRole.role,'Formula');
  assert.deepEqual(after.logicalStructure.elements.find(item=>item.id===order.parentId).kids.map(item=>'struct:'+ item.ref),order.order);
  assert.deepEqual(after.logicalStructure.parentTree,base.logicalStructure.parentTree,'reverse marked-content ownership is untouched');
  assert.deepEqual(after.pages.map(page=>page.markedContent),base.pages.map(page=>page.markedContent));
  for (const pp of [1,2]) {
    assert.deepEqual(await raster(file,'pdf-46-updated-after-'+pp,pp),await raster(join(fixture,name),'pdf-46-updated-before-'+pp,pp));
  }
  reopened.close();
  session.close();
});

test('PDF-E249/E253/E254/E255 use native table associations, field alternate descriptions, MCIDs and decorative marks', async () => {
  const name = 'pdf-51-harbor-tag-table-controls.pdf';
  const original = read(name);
  const before = await snapshot(name);
  const session = createPdf2DocumentSession(name,original);
  const manifest = before.formFields.find(item => item.name === 'manifestRef');
  assert.equal(manifest.alternateName,undefined);
  const mass = before.logicalStructure.elements.find(item=>item.title==='Mass value');
  assert.deepEqual(mass.attributes[0].values,{ColSpan:1,Headers:['batch-key']});
  assert.throws(() => session.apply({kind:'pdf.setStructureTableHeaders', elementId:mass.id, headerIds:['struct:16:0']}), /header cells/u);
  session.apply({ kind:'document.batch', commands:[
    { kind:'pdf.setStructureTableHeaders', elementId:mass.id, headerIds:['struct:15:0'] },
    { kind:'pdf.updateFormField', fieldId:manifest.id, alternateName:'Harbor intake reference' },
  ]});
  const live = async () => readPdfDocumentModel(name,session.ast().model, {pageLimit:2});
  const page = (await live()).pages[0];
  const row = page.textItems.find(item=>item.text==='Unassigned structure text');
  assert.ok(row.editTarget);
  const image = page.images.find(item=>item.name==='Seal');
  assert.ok(image.editTarget);
  session.apply({kind:'pdf.tagContent', role:'Artifact', target:image.editTarget, pageNumber:1});
  session.apply({kind:'pdf.tagContent', role:'P', target:row.editTarget, pageNumber:1});
  const tagged = await live();
  assert.throws(() => session.apply({kind:'pdf.tagContent', role:'P', target:tagged.pages[0].textItems.find(item=>item.text===row.text).editTarget,pageNumber:1}),
    /already belongs/u);
  const saved = session.save();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const file = join(output,'pdf-51-native-tag-table-controls-reopened.pdf');
  writeFileSync(file,saved);
  const reopened = createPdf2DocumentSession(file,readFileSync(file));
  const after = await readPdfDocumentModel(file,reopened.ast().model,{pageLimit:2});
  assert.equal(after.formFields.find(item => item.id === manifest.id).alternateName,'Harbor intake reference');
  const logical = after.logicalStructure;
  const massHeaders = logical.elements.find(item=>item.id===mass.id).attributes[0].values;
  assert.deepEqual(massHeaders,{ColSpan:1,Headers:['header-15-0']});
  assert.deepEqual(logical.idTree.entries.map(entry=>[entry.key,entry.elementRef]),[['batch-key','14:0'],['header-15-0','15:0']]);
  assert.equal(logical.elements.find(item=>item.ref==='15:0').structureId,'header-15-0');
  const extra = after.pages[0].markedContent.find(mark=>mark.mcid===5);
  assert.equal(extra.tag,'P');
  assert.equal(extra.elementIds.length,1);
  assert.deepEqual(logical.elements.find(item=>item.id===extra.elementIds[0]).kids,[{kind:'mcid',mcid:5,pageRef:'3:0'}]);
  assert.deepEqual(after.pages[0].markedContent.find(mark=>mark.artifact).properties,{Type:'/Layout'});
  assert.deepEqual(after.pages[1].markedContent,before.pages[1].markedContent);
  for (const pp of [1,2]) {
    assert.deepEqual(await raster(file,'pdf-51-after-'+pp,pp),await raster(join(fixture,name),'pdf-51-before-'+pp,pp));
  }
  reopened.close();
  session.close();
});

test('PDF-V038 reads a standards-shaped PDF/Raster page with two ICC-based strips and preserves its raster on native reopen', async () => {
  const name = 'pdf-52-harbor-pdfraster-strips.pdf';
  const original = read(name);
  const state = await snapshot(name);
  assert.deepEqual(authorities(state),[['PDF/R','PDF/R-1']]);
  const [page] = state.catalogResources.rasterPages;
  assert.deepEqual([page.width,page.height,page.pixelsPerInch], [72,48,[14.4,14.4]]);
  assert.deepEqual(page.unspecifiedImages,[]);
  assert.deepEqual(page.strips.map(strip=>[strip.name,strip.ref,strip.width,strip.height,strip.colorSpace,strip.profileRef,strip.bitsPerComponent]),[
    ['strip0','5:0',72,24,'ICCBased','7:0',8],['strip1','6:0',72,24,'ICCBased','7:0',8],
  ]);
  assert.deepEqual(state.pages[0].operations.map(operation=>operation.operator),['q','cm','Do','Q','q','cm','Do','Q']);
  assert.deepEqual(state.pages[0].images.map(image=>image.transform),[[360,0,0,120,0,120],[360,0,0,120,0,0]]);
  const session = createPdf2DocumentSession(name,original);
  session.apply({kind:'pdf.setCatalogMetadata',language:'en-US'});
  const outputPath = join(output,'pdf-52-native-raster-strips-reopened.pdf');
  writeFileSync(outputPath,session.save());
  const reopened = createPdf2DocumentSession(outputPath,readFileSync(outputPath));
  const after = await readPdfDocumentModel(outputPath,reopened.ast().model);
  assert.deepEqual(after.profileDeclarations,[]);
  assert.deepEqual(after.pages[0].images.map(image=>image.transform),state.pages[0].images.map(image=>image.transform));
  const beforePixels = await raster(join(fixture,name),'pdf-52-strips-original');
  const afterPixels = await raster(outputPath,'pdf-52-strips-reopened');
  assert.deepEqual(afterPixels,beforePixels);
  const [upperRed,upperGreen,upperBlue] = contentPixels(afterPixels,60,60);
  const [lowerRed,lowerGreen,lowerBlue] = contentPixels(afterPixels,60,180);
  assert.ok(upperBlue > upperGreen && upperGreen > upperRed && lowerRed > lowerGreen && lowerGreen > lowerBlue);
  reopened.close();
  session.close();
});

test('PDF-E256/PDF-V020 clone page structure ownership and close every reachable tag reference after a complete rewrite', async () => {
  const name = 'pdf-53-harbor-tagged-page-duplication.pdf';
  const sourceBytes = read(name);
  const session = createPdf2DocumentSession(name,sourceBytes);
  const before = await readPdfDocumentModel(name,session.ast().model,{pageLimit:3});
  assert.deepEqual(before.logicalStructure.parentTree.entries.map(entry=>entry.key),[2,6]);
  assert.deepEqual(before.logicalStructure.unlinkedElements.orphanedRefs,['19:0']);
  session.apply({ kind:'document.batch', commands: [
    {kind:'pdf.duplicatePage',pageNumber:1,position:2},
    {kind:'pdf.movePage',pageNumber:3,position:1},
  ]});
  const updated = await readPdfDocumentModel(name,session.ast().model,{pageLimit:3});
  assert.deepEqual(session.ast().model.getPages().map(page=>page.dict.entries.StructParents),[6,2,7]);
  assert.deepEqual(updated.logicalStructure.parentTree.entries.map(entry=>entry.key),[2,6,7]);
  const originalMappings = updated.logicalStructure.parentTree.entries[0].elementRefs;
  const clonedMappings = updated.logicalStructure.parentTree.entries[2].elementRefs;
  assert.equal(clonedMappings.length,originalMappings.length);
  assert.ok(clonedMappings.every(ref=>!originalMappings.includes(ref)));
  assert.deepEqual(updated.pages[2].markedContent.map(mark=>mark.elementIds[0]),clonedMappings.map(ref=>'struct:'+ref));
  const duplicateName = join(output,'pdf-53-native-tagged-duplication-reopened.pdf');
  writeFileSync(duplicateName,session.save());
  const reopen = createPdf2DocumentSession(duplicateName,readFileSync(duplicateName));
  assert.deepEqual(reopen.ast().model.getPages().map(page=>page.dict.entries.StructParents),[6,2,7]);
  const rewritten = createPdfCleanCopy(reopen.ast().model,{});
  const copiedName = join(output,'pdf-53-native-tagged-complete-rewrite.pdf');
  writeFileSync(copiedName,rewritten.bytes);
  const rew = parsePdfDocumentModel(readFileSync(copiedName));
  assert.equal(rew.xref.revisions.length,1);
  assert.equal(rew.trailer.entries.Prev,undefined);
  const after = await readPdfDocumentModel(copiedName,rew,{pageLimit:3});
  assert.equal(after.logicalStructure.unlinkedElements,undefined);
  const elements = new Map(after.logicalStructure.elements.map(item=>[item.ref,item]));
  const root = rew.resolve(rew.catalog.entries.StructTreeRoot);
  const objectRoot = rew.catalog.entries.StructTreeRoot;
  const rootRef = objectRoot.objectNumber + ':' + objectRoot.generationNumber;
  const treeParentRefs = new Map(after.logicalStructure.parentTree.entries.map(entry=>[entry.key,entry.elementRefs]));
  assert.equal(after.logicalStructure.parentTreeNextKey,8);
  assert.ok(root.entries.K);
  for (const item of elements.values()) {
    assert.ok(item.parentRef === rootRef || elements.has(item.parentRef),item.id+' parent is reachable in the rewrite');
    for (const kid of item.kids) {
      if (kid.kind === 'element') assert.equal(elements.get(kid.ref)?.parentRef,item.ref,'bidirectional child/parent is valid after renumbering');
    }
  }
  for (const [index,page] of after.pages.entries()) {
    const ref = rew.getPages()[index].pageRef;
    const pageRef = ref.objectNumber + ':' + ref.generationNumber;
    const expected = treeParentRefs.get(rew.getPages()[index].dict.entries.StructParents);
    assert.deepEqual(page.markedContent.map(item=>item.elementIds[0]),expected.map(ref=>'struct:'+ref));
    assert.ok(expected.every(ref=>elements.get(ref).pageRef===pageRef));
  }
  for (const [page,original] of [[1,2],[2,1],[3,1]]) {
    const expected = await raster(join(fixture,name),'pdf-53-original-page-'+page,original);
    assert.deepEqual(await raster(duplicateName,'pdf-53-duplicate-page-'+page,page),expected);
    assert.deepEqual(await raster(copiedName,'pdf-53-rewrite-page-'+page,page),expected);
  }
  reopen.close();
  session.close();
});
