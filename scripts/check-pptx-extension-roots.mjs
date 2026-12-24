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
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentSamples, installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { applyWithHistory as edit, archiveModes, editions, rejectEdit, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the presentation schema catalog directory');
const assets = resolve(process.argv[2]);
const { fixtures, sample: originalBytes, output } = documentSamples('pptx','extension-roots');
const out = mkdtempSync(join(output, 'run-'));
const { createPptxDocumentSession: open } = await session();
const { readOoxmlArchive, writeOoxmlArchive, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
verifyParts('extension-root-parts',['plan',assets,fixtures,out]);
const plan=JSON.parse(readFileSync(join(out,'root-plan.json')));
// Strict prose uses a different spelling from the published XSD.
// The validator projects the namespace, the stored bytes keep the original.
const alias='http://purl.oclc.org/ooxml/officeDocument/customXmlDataProps';
const snapshots = doc=>{
  const slides=doc.ast().presentation.slides;
  const results={diagrams:[],extendedCharts:[],svg:[],ink:[]};
  function inspect(owner,shape){
    const base={page:owner.id,part:owner.partPath,shapeId:shape.id};
    if(shape.diagram) {
      const {parts,nodes,drawing}=shape.diagram;
      results.diagrams.push({...base,data:parts.data,drawing:parts.drawing,
        nodes:nodes.map(({id,association,editable,drawingIds})=>({id,association,editable,drawingIds})),
        cache:drawing.map(({diagramModelId})=>diagramModelId).filter(Boolean)});
    }
    if(shape.ink) results.ink.push({...base,target:shape.partPath});
    if(shape.pictureSources?.vector) {
      const {vector,embedded}=shape.pictureSources;
      results.svg.push({...base,source:vector.resourceId,preview:embedded?.resourceId});
    }
    shape.children?.forEach(child=>inspect(owner,child));
  }
  for(const page of slides) {
    for(const shape of page.elements)inspect(page,shape);
    for(const chart of page.chartExtensions??[])results.extendedCharts.push({
      page:page.id,part:page.partPath,shapeId:chart.shapeId,target:chart.partPath,types:chart.extensionTypes,
      series:chart.series.map(({layoutId,categories,values})=>({layoutId,categories,values})),
      display:page.elements.filter(s=>s.type==='chart').map(s=>({shapeId:s.id,type:s.chartType,part:s.partPath})),
    });
  }
  return JSON.parse(JSON.stringify(results));
};

function write(doc,id,label,fn) {
  const writes=[];
  for(const archiveMode of archiveModes) {
    const file=id+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    let bytes;
    if (id==='P086') {
      // Protected packages are copied with no edit. There is no changed
      // part or dirty compilation receipt for this case.
      assert.equal(doc.state().dirty,false);
      writeFileSync(path,doc.serialize({archiveMode}));
      bytes=readFileSync(path);
      assert.equal(sha(bytes),plan.find(item=>item.id===id).sha256);
    } else {
      bytes=writeCopy(doc,path,archiveMode);
    }
    const entries=readOoxmlArchive(bytes),cold=open(path,bytes);
    try {
      const extra=fn(cold,entries);
      writes.push({file,sha256:sha(bytes),...extra});
    } finally {cold.close()}
  }
  return writes;
}

for(const sample of plan) test(sample.id+' extension roots',async()=>{
  const path=join(fixtures,sample.name);
  const bytes=originalBytes(sample.name);
  assert.equal(sha(bytes),sample.sha256);
  const doc=open(path,bytes),original=readOoxmlArchive(bytes);
  const summary={...sample,source:snapshots(doc),checks:[],writes:[]};
  try {
    for(const edition of editions){
      const response=await doc.validateSchema({edition,purpose:'source'});
      for(const {part,namespace,root} of sample.roots){
        const skipped=response.omitted.find(item=>item.path===part);
        if(root==='datastoreItem') {
          assert.equal(namespace,alias);
          assert.equal(skipped,undefined);
          assert.ok(response.customXmlNamespaceProjections.includes(part));
          const schema='shared-customXmlDataProperties.xsd';
          assert.equal(response.schemas[part],schema);
          assert.ok(!response.issues.some(issue=>issue.part===part));
          const checked=await doc.validateSchema({edition,part,purpose:'source'});
          assert.deepEqual(checked.customXmlNamespaceProjections,[part]);
          assert.equal(checked.checkedParts,1);
          assert.equal(checked.invalidParts,0);
          summary.checks.push({edition,root,part,reason:'projected',schema});
          continue;
        }
        assert.ok(skipped,part);
        if(skipped.reason==='no-schema')assert.equal(skipped.namespace,namespace);
        summary.checks.push({edition,root,part,reason:skipped.reason});
      }
    }
    const first=doc.ast().presentation.slides[0];
    const command={kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden};
    if(sample.id==='P086'){
      rejectEdit(doc,command,/digitally signed/i);
      assert.ok(doc.inspectPackage({section:'signatures'}).rows.some(row=>row.detail.status==='integrity-valid'));
    } else edit(doc,command);
    summary.writes=write(doc,sample.id,'preserve',(cold,entries)=>{
      if(sample.id==='P086') assert.ok(cold.inspectPackage({section:'signatures'}).rows.some(row=>row.detail.status==='integrity-valid'));
      else assert.equal(cold.ast().presentation.slides[0].hidden,command.hidden);
      for(const {part} of sample.roots)assert.deepEqual(entries.get(part),original.get(part),part);
      assert.deepEqual(snapshots(cold),summary.source);
      return {};
    });
    const probe=readOoxmlArchive(bytes);
    for(const item of summary.roots){
      const {part}=item;
      assert.equal(sha(original.get(part)),item.sha256);
      if(sample.id==='P086'){item.invalidRoot='signed-unchanged';continue}
      // Wrong root in the correct namespace. This only measures rejection
      // at open time. Absence of rejection does not establish editability.
      writeArchiveText(probe,part,'<invalidEntry xmlns="'+item.namespace+'"/>');
      if(item.root==='datastoreItem') {
        const bad=open(path,writeOoxmlArchive(probe));
        try {
          for(const edition of editions) {
            const result=await bad.validateSchema({part,edition,purpose:'source'});
            assert.equal(result.invalidParts,1);
            assert.ok(result.issues.some(issue=>issue.part===part&&issue.code==='custom-xml-root'&&issue.xpath==='/*'));
          }
          item.invalidRoot='schema-rejected';
        } finally {bad.close()}
        probe.set(part,original.get(part));
        continue;
      }
      try {
        const bad=open(path,writeOoxmlArchive(probe));
        try {item.invalidRoot='opened';const refs=snapshots(bad);
          item.referenced=Object.values(refs).flat().filter(x=>x.target===part||x.source===part||x.drawing===part).length;
          if(['drawing','chartSpace'].includes(item.root))assert.equal(item.referenced,0);}
        finally {bad.close()}
      } catch(error) {if(error.code==='ERR_ASSERTION')throw error;item.invalidRoot='refused';item.reason=error.message.slice(0,160)}
      probe.set(part,original.get(part));
    }
    if(summary.source.extendedCharts.length||['P073','P099','P106','P113'].includes(sample.id)){
      const target=open(path,bytes);
      try {summary.edit=await exercise(sample,target,path,bytes,summary.source);}
      finally {target.close()}
    }
    assert.equal(sha(originalBytes(sample.name)),sample.sha256);
    writeFileSync(join(out,sample.id+'.json'),JSON.stringify(summary)+'\n');
  } finally {doc.close()}
});

const render=(doc,page)=>doc.preview({view:'pptx-agent-page',selector:{page,width:960}}).metadata.sha256;
const firstSlide=doc=>doc.ast().presentation.slides[0];
function probe(path,bytes,part,source,replacement,check){
  const entries=readOoxmlArchive(bytes);
  const xml=Buffer.from(entries.get(part)).toString();
  const changed=xml.replace(source,replacement);
  assert.notEqual(changed,xml,part);
  writeArchiveText(entries,part,changed);
  const doc=open(path,writeOoxmlArchive(entries));
  try {check(doc);}
  finally {doc.close()}
}

async function exercise({id},doc,path,bytes,prior){
  if(id==='P099'){
    const text='Local extension verification';
    edit(doc,{kind:'presentation.addModernComment',slideId:firstSlide(doc).id,anchor:{kind:'slide'},text,
      authorName:'Local reviewer',authorInitials:'LR',authorProviderId:'local',authorUserId:'extension-check',createdAt:'2026-03-18T10:30:00.000Z'});
    const added=firstSlide(doc).modernComments.find(item=>item.text===text);
    const writes=write(doc,id,'comment',cold=>{
      const item=firstSlide(cold).modernComments.find(item=>item.id===added.id);
      assert.equal(item.text,text);
      assert.equal(item.authorId,added.authorId);
      return {};
    });
    return {kind:'comment',commentId:added.id,authorId:added.authorId,text,writes};
  }
  if(id==='P113'){
    edit(doc,{kind:'presentation.addInk',slideId:firstSlide(doc).id,
      bounds:{x:3000000,y:1350000,width:2100000,height:800000},color:'#315B70',width:2.5,
      points:[{x:.1,y:.3},{x:.35,y:.8},{x:.9,y:.15}],
      previewBase64:Buffer.from(readOoxmlArchive(bytes).get('ppt/media/oldInk.png')).toString('base64')});
    const [stroke]=snapshots(doc).ink.filter(item=>item.target!==prior.ink[0].target);
    const writes=write(doc,id,'ink',cold=>{
      const added=firstSlide(cold).elements.find(shape=>shape.id===stroke.shapeId);
      assert.equal(added.partPath,stroke.target);
      assert.equal(added.ink.traces[0].points.length,3);
      return {};
    });
    return {kind:'add-ink',stroke,writes};
  }
  const chart=prior.extendedCharts[0];
  if(chart){
    assert.equal(chart.shapeId,'5');
    assert.deepEqual(chart.types,['column','pareto-line']);
    assert.deepEqual(chart.display,[{shapeId:'5',type:'line',part:'ppt/slides/charts/chart2.xml'}]);
    const hash=render(doc,3);
    const cases=[
      [chart.part,'="rIdSurveyExtended"','="rIdMissing"'],
      [chart.part,'uri="http://schemas.microsoft.com/office/drawing/2014/chartex"','uri="urn:unknown"'],
      [chart.part,'Requires="cx"','xmlns:z="urn:no-chart" Requires="z"'],
      ['ppt/slides/_rels/slide3.xml.rels','http://schemas.microsoft.com/office/2014/relationships/chartEx','urn:unrelated/chartEx'],
      ['[Content_Types].xml','application/vnd.ms-office.chartex+xml','application/xml'],
    ];
    for(const [part,from,to] of cases)probe(path,bytes,part,from,to,bad=>{
      assert.equal(snapshots(bad).extendedCharts.length,0,part);
      assert.equal(render(bad,3),hash);
    });
    const name='Edited fallback for '+id;
    edit(doc,{kind:'presentation.setShapeName',slideId:chart.page,shapeId:chart.shapeId,name});
    const writes=write(doc,id,'chart',(cold,entries)=>{
      assert.deepEqual(snapshots(cold),prior);
      assert.equal(cold.ast().presentation.slides[2].elements.find(s=>s.id===chart.shapeId).name,name);
      assert.equal(render(cold,3),hash);
      const choice=xml=>Buffer.from(xml).toString().match(/<mc:Choice\b[^>]*>[\s\S]*?<\/mc:Choice>/u)?.[0];
      const original=readOoxmlArchive(bytes);
      assert.ok(choice(original.get(chart.part)));
      assert.equal(choice(entries.get(chart.part)),choice(original.get(chart.part)));
      assert.deepEqual(entries.get(chart.target),original.get(chart.target));
      return {render:hash};
    });
    return {kind:'fallback-caption',name,negative:cases.length,writes};
  }
  if(id==='P106'){
    const diagram=prior.diagrams[0];
    const parsed=firstSlide(doc).elements.find(s=>s.id===diagram.shapeId).diagram;
    const node=parsed.nodes.find(n=>n.text==='Gate review');
    assert.ok(node.editable);
    const cases=[
      [diagram.data,'relId="rId9"','relId="rIdMissing"'],
      [diagram.data,'uri="http://schemas.microsoft.com/office/drawing/2008/diagram"','uri="urn:other"'],
      ['ppt/slides/_rels/slide1.xml.rels','http://schemas.microsoft.com/office/2007/relationships/diagramDrawing','urn:other/diagramDrawing'],
      ['[Content_Types].xml','application/vnd.ms-office.drawingml.diagramDrawing+xml','application/xml'],
    ];
    for(const [part,from,to] of cases)probe(path,bytes,part,from,to,bad=>{
      const projected=snapshots(bad).diagrams[0];
      assert.equal(projected.data,diagram.data);
      assert.equal(projected.drawing,undefined);
      assert.deepEqual(projected.cache,[]);
      assert.equal(projected.nodes.some(n=>n.editable),false);
    });
    const text='Verified gate reference';
    edit(doc,{kind:'presentation.setDiagramNodeText',slideId:diagram.page,shapeId:diagram.shapeId,nodeId:node.id,text});
    const writes=write(doc,id,'diagram',cold=>{
      assert.deepEqual(snapshots(cold),prior);
      const changed=firstSlide(cold).elements.find(s=>s.id===diagram.shapeId).diagram;
      assert.equal(changed.nodes.find(n=>n.id===node.id).text,text);
      assert.ok(changed.drawing.some(s=>node.drawingIds.includes(s.diagramModelId)&&s.text===text));
      return {};
    });
    return {kind:'diagram-text',nodeId:node.id,views:node.drawingIds,text,negative:cases.length,writes};
  }

  const {loadImage,createCanvas}=await import('@napi-rs/canvas');
  const [icon,peer]=prior.svg;
  assert.equal(icon.source,peer.source);
  const change={slideId:icon.page,shapeId:icon.shapeId,resourceId:icon.source,
    sourceHash:sha(doc.readPreviewResource(icon.source).bytes),paint:{channel:'fill',color:'#224466'},targets:[17]};
  const prepared=doc.preview({view:'svg-paint',...change});
  const svg=Buffer.from(prepared.svgBase64,'base64');
  const image=await loadImage(svg);
  const canvas=createCanvas(image.width*3,image.height*3);
  const ctx=canvas.getContext('2d');
  ctx.drawImage(image,0,0,canvas.width,canvas.height);
  const png=canvas.toBuffer('image/png');
  const before=render(doc,1);
  edit(doc,{kind:'presentation.setSvgPaint',...change,paintedHash:prepared.hash,mimeType:'image/png',dataBase64:png.toString('base64')});
  const after=render(doc,1);
  assert.notEqual(before,after);
  const writes=write(doc,id,'svg',(cold,entries)=>{
    const [edited,...others]=snapshots(cold).svg;
    assert.deepEqual(others,prior.svg.slice(1));
    assert.notEqual(edited.source,icon.source);
    assert.notEqual(edited.preview,icon.preview);
    assert.equal(sha(entries.get(edited.source)),sha(svg));
    assert.equal(sha(entries.get(edited.preview)),sha(png));
    for(const part of [icon.source,icon.preview])assert.deepEqual(entries.get(part),readOoxmlArchive(bytes).get(part));
    assert.equal(render(cold,1),after);
    return {edited,render:after};
  });
  return {kind:'svg-paint',before,writes};
}

test('independent extension roots, caches, fallback and relationship checks', () => {
  verifyParts('extension-root-parts',['verify',fixtures,out]);
  writeFileSync(join(out,'build.sha256'),buildId()+'\n');
});
