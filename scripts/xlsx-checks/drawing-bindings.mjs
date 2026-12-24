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
import { xlsxFixtureBaseline, xlsxSchemaCheck, createXlsxDocumentSession as open } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import { strict as assert } from 'node:assert';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';

const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { fixtures, reportFile } = xlsxSchemaCheck('drawing-bindings');
const read = name => readFileSync(join(fixtures, name));
const source = read('xlsx-97-native-worksheet-images.xlsx');
const drawing = 'xl/drawings/survey-images.xml';
const rels = 'xl/drawings/_rels/survey-images.xml.rels';
const sheet = 'xl/worksheets/sheet1.xml';
const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels';
const media = 'xl/media/station-reference-floating.png';
const sheetId = 'workbook:sheet:1';
const modes = ['incremental', 'full'];
const picture = file => ({mimeType:'image/png', dataBase64:read(file).toString('base64')});
const tile = picture('xlsx-92-sheet-background-tile.png');
const orange = picture('xlsx-97-replacement.png');
const objects = session => get(session, 'objects').items;
const get = (session, scope, query) => session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,query}}).xlsx;
const preview = session => session.ast().preview.workbook.sheets[0];
const edit = (session, name, args) => session.apply({kind:'sheet.' + name, sheetId, ...args});
const updateCell = session => edit(session, 'setTypedCell', {cell:'M9',content:{kind:'number',value:17}});
const sha = data => createHash('sha256').update(data).digest('hex');
function change(z, path, from, to) {
  const xml = strFromU8(z[path]);
  const next = xml.replace(from,to);
  assert.notEqual(next,xml,String(from));
  z[path] = strToU8(next);
}
function mutated(path, from, to) {
  const parts = unzipSync(source);
  change(parts, path, from, to);
  return zipSync(parts);
}
async function recheck(session, inspect) {
  for (const mode of modes) {
    const {bytes,report} = session.compile({mode});
    if (mode === 'incremental') assert.deepEqual(report.unplanned, []);
    const next = open('reopened.xlsx',bytes);
    try {
      assert.equal(next.ast().worksheets.get(sheetId).opaqueSource,undefined);
      assert.ok(next.ast().workbook.sheets.length > 0);
      await inspect(next,unzipSync(bytes),mode);
    } finally { next.close(); }
  }
}
async function valid(session) {
  const report = await session.validateSchema({});
  assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
}

for (const family of ['strict','transitional']) {
  const strict = family === 'strict';
  test(family + ' pictures and background use the current AST, not the last compiled package', async t => {
    const s = open('pictures.xlsx',source);
    t.after(() => s.close());
    if (strict) s.apply({kind:'document.setConformance',conformance:family});
    const [first,second] = objects(s);
    assert.equal(first.resourcePartPath,second.resourcePartPath);
    const drawingId = first.id;
    const crop = {left:.12345,top:.15,right:.1,bottom:-.05};
    const anchor = {kind:'oneCell',from:{row:10,column:5,rowOffset:2,columnOffset:1},width:180,height:96};
    edit(s,'addImage',{name:'Added',...tile,anchor:{kind:'absolute',x:33,y:71,width:60,height:48}});
    edit(s,'replaceDrawingImage',{drawingId,...orange});
    edit(s,'setDrawingCrop',{drawingId,crop,anchor});
    edit(s,'setDrawingRotation',{drawingId,rotation:90});
    edit(s,'setDrawingAlternativeText',{drawingId,alt:'East dock'});
    edit(s,'setBackgroundImage',{image:tile});
    const inspect = book => {
      const rows = objects(book);
      const background = rows.find(row=>row.kind==='background');
      const target = get(book,'object',drawingId);
      assert.equal(target.kind,'image');
      assert.equal(target.alt,'East dock');
      assert.equal(target.title,first.title);
      assert.deepEqual(target.anchor,anchor);
      assert.equal(target.anchor.width * first.anchor.height,target.anchor.height * first.anchor.width);
      assert.equal(target.anchorSource.printsWithSheet,false);
      assert.equal(target.anchorSource.locksWithSheet,false);
      assert.equal(target.rotation,90);
      for(const key in crop) assert.ok(Math.abs(target.crop[key]-crop[key]) < 1e-12);
      assert.notEqual(target.resourcePartPath,media);
      assert.deepEqual(rows.find(row=>row.id===second.id),second);
      assert.equal(rows.find(row=>row.name==='Added').anchor.kind,'absolute');
      assert.equal(get(book,'object',background.id).resourcePartPath,background.resourcePartPath);
      assert.equal(preview(book).backgroundResourceId,background.resourcePartPath);
      return {background,target};
    };
    const {background} = inspect(s);
    await recheck(s,async (book,z)=>{
      const {target} = inspect(book);
      assert.equal(book.ast().workbook.conformance,family);
      assert.deepEqual(z[media],unzipSync(source)[media]);
      assert.equal(Buffer.from(z[target.resourcePartPath]).toString('base64'),orange.dataBase64);
      assert.equal(Buffer.from(z[background.resourcePartPath]).toString('base64'),tile.dataBase64);
      assert.match(strFromU8(z[drawing]), strict ? /l="12\.345%"/u : /l="12345"/u);
      await valid(book);
    });
    assert.throws(()=>edit(s,'setDrawingCrop',{drawingId,crop:{...crop,right:.9}}),/visible/u);
    inspect(s);
    edit(s,'setBackgroundImage',{image:orange});
    const replaced = preview(s).backgroundResourceId;
    assert.notEqual(replaced,background.resourcePartPath);
    await recheck(s,async (book,z)=>{
      assert.ok(!z[background.resourcePartPath]);
      assert.equal(Buffer.from(z[replaced]).toString('base64'),orange.dataBase64);
      assert.equal(preview(book).backgroundResourceId,replaced);
      await valid(book);
    });
    edit(s,'setBackgroundImage',{image:null});
    assert.ok(!objects(s).some(row=>row.kind==='background'));
    s.undo();
    assert.equal(preview(s).backgroundResourceId,replaced);
    s.redo();
    await recheck(s,async (book,z)=>{
      assert.ok(!z[replaced] && !z[background.resourcePartPath] && z[media]);
      assert.equal(preview(book).backgroundResourceId,undefined);
      assert.ok(!objects(book).some(row=>row.kind==='background'));
      await valid(book);
    });
  });

  test(family + ' CT_SheetBackgroundPicture requires the proper namespace and a single ordered picture',()=>{
    const ns = strict ? 'http://purl.oclc.org/ooxml/spreadsheetml/main' : 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const r = strict ? 'http://purl.oclc.org/ooxml/officeDocument/relationships' : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const one = '<picture rel:id="tile"/>';
    for(const [item,success] of [[one,true],['<picture/>',false],['<picture id="tile"/>',false],
      ['<picture xmlns:rel="urn:foreign" rel:id="tile"/>',false],[one+one,false],[one+'<drawing rel:id="d"/>',false]]) {
      const xml = '<worksheet xmlns="'+ns+'" xmlns:rel="'+r+'"><sheetData/>'+item+'</worksheet>';
      const result = validateOoxmlSchema(new Map([[sheet,strToU8(xml)]]),[{path:sheet,contentType:'application/xml'}],family);
      assert.equal(result.checkedParts,1);
      assert.equal(result.invalidParts,success?0:1,xml);
    }
  });
}

test('embedded, linked, malformed and missing pictures retain worksheet editability and source ownership', async()=>{
  for (const [kind,issue] of [['broken','invalid-image-data'],['missing','missing-relationship'],
    ['wrong-role','invalid-relationship'],['external',undefined],['override',undefined]]) {
    const z = unzipSync(source);
    if (kind === 'broken') z[media] = strToU8('invalid PNG payload');
    if (kind === 'missing') change(z,drawing,'r:embed="rShared"','r:embed="rMissing"');
    if (kind === 'wrong-role') change(z,rels,'/relationships/image','/relationships/audio');
    if (kind === 'external') {
      change(z,drawing,/r:embed="rShared"/gu,'r:link="rShared"');
      change(z,rels,'Target="../media/station-reference-floating.png"','TargetMode="External" Target="https://example.invalid/image.png"');
    }
    let path = media;
    if (kind === 'override') {
      path = 'xl/media/renamed.bin';
      for (const owner of [rels,'[Content_Types].xml']) change(z,owner,'station-reference-floating.png','renamed.bin');
      z[path]=z[media];
      delete z[media];
    }
    const book = open('unavailable.xlsx',zipSync(z));
    try {
      const check = s => {
        const art = objects(s)[0];
        assert.equal(art.resourceDiagnostic?.code,issue,kind);
        assert.equal(art.external,kind==='external');
        assert.equal(get(s,'object',art.id).resourceDiagnostic?.code,issue,kind);
        const visible = preview(s).drawings[0];
        if (issue || art.external) {
          assert.equal(visible.resourceId,undefined);
          assert.throws(()=>s.readWorkbookView({view:'sheet-picture-source',sheetId,drawingId:art.id}));
        } else {
          assert.equal(visible.resourceId,path);
          assert.equal(s.ast().preview.resources[path].mimeType,'image/png');
        }
      };
      check(book);
      updateCell(book);
      await recheck(book,(next,out,mode)=>{
        check(next);
        assert.equal(next.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell:'M9'}}).xlsx.cell.value,17);
        assert.deepEqual(out[path],z[path]);
        if (mode==='incremental') for (const part of [drawing,rels]) assert.deepEqual(out[part],z[part]);
      });
    } finally { book.close(); }
  }
});

test('removing a background retains shared drawing media and diagnoses an unrelated invalid background',async()=>{
  for (const shared of [true,false]) {
    const z = unzipSync(source);
    change(z,sheet,'</x:worksheet>', '<x:picture xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="bg"/></x:worksheet>');
    if (shared) change(z,sheetRels,'</Relationships>',
      '<Relationship Id="bg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/station-reference-floating.png"/></Relationships>');
    const s = open('shared.xlsx',zipSync(z));
    try {
      if (shared) assert.equal(preview(s).backgroundResourceId,media);
      else {
        assert.equal(objects(s)[0].resourceDiagnostic.code,'missing-relationship');
        assert.equal(preview(s).backgroundResourceId,undefined);
        assert.ok(s.ast().parseDiagnostics.some(d=>d.sourceNodeId===sheetId+':background'));
      }
      updateCell(s);
      await recheck(s,book=>assert.equal(objects(book)[0].resourceDiagnostic?.code,shared?undefined:'missing-relationship'));
      edit(s,'setBackgroundImage',{image:null});
      await recheck(s,(book,out)=>{
        assert.equal(objects(book)[0].resourcePartPath,media);
        assert.deepEqual(out[media],z[media]);
        assert.equal(preview(book).backgroundResourceId,undefined);
        assert.ok(!book.ast().parseDiagnostics.some(d=>d.sourceNodeId===sheetId+':background'));
      });
    } finally { s.close(); }
  }
});

test('physical coordinate units read as EMUs in the same AST used to present the anchor',async()=>{
  const z=unzipSync(source);
  for(const [raw,measurement] of [['28575','1.5pt'],['38100','-2mm'],['28575','0.25in'],['38100','0.5cm']])
    change(z,drawing,'>'+raw+'<','>'+measurement+'<');
  const s=open('units.xlsx',zipSync(z));
  try {
    updateCell(s);
    await recheck(s,async book=>{
      const [first,other]=objects(book);
      assert.equal(first.anchor.from.columnOffset,2);
      assert.equal(first.anchorSource.from.rowOffsetEmu,-72000);
      assert.equal(other.anchorSource.from.columnOffsetEmu,228600);
      assert.equal(other.anchorSource.from.rowOffsetEmu,180000);
      await valid(book);
    });
  } finally { s.close(); }
});

test('invalid part declarations, identities and anchors are never fabricated at coordinate zero',()=>{
  const probes = [
    ['[Content_Types].xml','officedocument.drawing+xml','officedocument.spreadsheetml.worksheet+xml'],
    [drawing,'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing','http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing'],
    [sheetRels,'/relationships/drawing','/relationships/image'],
    [drawing,'id="8"','id="7"'], [drawing,'id="7"','id="4294967296"'],
    [drawing,'<xdr:row>4</xdr:row>',''], [drawing,'<xdr:row>4','<xdr:row>'],
    [drawing,'<xdr:col>3','<xdr:col>0.25'], [drawing,'<xdr:col>3','<xdr:col>2147483648'],
    [drawing,'<xdr:rowOff>38100','<xdr:rowOff>-27273042329601'],
    [drawing,'<xdr:colOff>28575','<xdr:colOff>1px'],
    [drawing,'cy="609600"','cy="-1"'], [drawing,'cx="1143000"','cx=""'],
    [drawing,'fLocksWithSheet="0"','fLocksWithSheet="yes"'],
    [drawing,'<xdr:oneCellAnchor>','<xdr:oneCellAnchor editAs="absolute">'],
    [drawing,'<xdr:clientData fLocksWithSheet="0" fPrintsWithSheet="0"/>',''],
    [sheet,'</x:worksheet>','<x:picture id="rDraw"/></x:worksheet>']
  ];
  for (const mutation of probes) {
    const bytes = mutated(...mutation);
    const doc = open('invalid.xlsx',bytes);
    try {
      assert.ok(doc.ast().worksheets.get(sheetId).opaqueSource,mutation.join(' '));
      assert.equal(preview(doc).drawings,undefined);
      assert.throws(()=>doc.compile({mode:'full'}),/drawing|picture/iu);
    } finally { doc.close(); }
  }
});

test('S-P08 all drawing owners and anchor manifests survive both compilers',async()=>{
  const { readXlsxPackageGraph } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/opc/partTrees.js');
  const { ooxmlContentTypeForPart } = await installed('document/dist/opc/ooxml/packageModel.js');
  const files = [...xlsxFixtureBaseline(fixtures)].filter(name=>name.endsWith('.xlsx')).sort();
  assert.equal(files.length,169);
  const results = [];
  const inspect = (doc,parts) => {
    const graph = readXlsxPackageGraph(new Map(Object.entries(parts)));
    const owners = new Set();
    const records = [];
    for (const {sourcePart,relationships} of graph.relationshipSets) {
      const links = relationships.filter(r=>r.type.endsWith('/drawing'));
      if (!links.length) continue;
      assert.equal(links.length,1,sourcePart);
      const [link] = links;
      const owner = doc.ast().workbook.sheets.find(s=>s.partPath===sourcePart);
      assert.ok(owner && ['worksheet','chartSheet'].includes(owner.kind),sourcePart);
      assert.equal(link.targetMode,'Internal');
      const part=link.resolvedTarget;
      assert.ok(!owners.has(part));
      owners.add(part);
      assert.equal(ooxmlContentTypeForPart(graph.contentTypes,part),'application/vnd.openxmlformats-officedocument.drawing+xml');
      const sheet = doc.ast().preview.workbook.sheets.find(s=>s.id===owner.id);
      const model = doc.ast().worksheets.get(owner.id);
      const paper = model?.paperDrawings?.filter(d=>d.drawingPartPath===part);
      const shapes = paper?.length ? paper : sheet.drawings;
      if (paper?.length) {
        assert.ok(!sheet.drawings?.length);
        const view=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'objects',sheetId:owner.id}}).xlsx;
        assert.deepEqual(view.items.find(d=>d.kind==='paperDrawing').paperSlots,['cfo']);
      }
      assert.ok(shapes?.length,part);
      const seen = new Set();
      const art = shapes.map(d=>{
        assert.ok(!seen.has(d.id));
        seen.add(d.id);
        assert.ok(d.anchor && d.anchorSource);
        const raw = paper?.length ? d : model?.drawings?.find(row=>row.id===d.id);
        if (owner.kind==='worksheet') {
          assert.equal(raw.drawingPartPath,part);
          assert.deepEqual(raw.anchor,d.anchor);
          assert.deepEqual(raw.anchorSource,d.anchorSource);
        }
        const target = raw?.resourcePartPath ?? raw?.chartPartPath;
        if (target) assert.ok(parts[target],target);
        return {id:d.id,kind:d.kind,paperSlots:d.paperSlots,anchor:d.anchor,editAs:d.anchorSource.editAs,raw:d.anchorSource,
          relationship:raw?.relationshipId,target,resourceSha:raw?.resourcePartPath && sha(parts[raw.resourcePartPath]),
          issue:d.resourceDiagnostic?.code};
      });
      const relations = graph.relationshipSets.find(s=>s.sourcePart===part)?.relationships ?? [];
      const audio = relations.filter(r=>r.type.endsWith('/audio')).map(r=>({id:r.id,path:r.resolvedTarget,sha:sha(parts[r.resolvedTarget])}));
      const issues = doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',sheetId:owner.id}}).xlsx.items;
      const diagnostics = issues.filter(x=>x.partPath===part && x.code==='XLSX_DRAWING_RELATIONSHIP' && x.kind==='package');
      assert.deepEqual(diagnostics.map(d=>d.relationshipId),audio.map(r=>r.id));
      records.push({owner:sourcePart,kind:owner.kind,id:link.id,part,art,audio});
    }
    return records.sort((a,b)=>a.owner.localeCompare(b.owner));
  };
  for (const file of files) {
    const bytes=read(file);
    if (bytes[0]!==0x50) continue;
    const parts=unzipSync(bytes);
    if (!Object.keys(parts).some(p=>p.endsWith('.rels') && /\/drawing["']/u.test(strFromU8(parts[p])))) continue;
    const doc=open(file,bytes);
    try {
      const before=inspect(doc,parts);
      const result={file,sha:sha(bytes),owners:before};
      const normal=doc.ast().workbook.sheets.find(s=>s.kind==='worksheet' && !doc.ast().worksheets.get(s.id)?.protection?.sheet);
      if (normal) {
        const cells=doc.ast().worksheets.get(normal.id).cells;
        assert.ok(!cells.some(c=>c.reference==='Z42'));
        doc.apply({kind:'sheet.setTypedCell',sheetId:normal.id,cell:'Z42',content:{kind:'number',value:42}});
        result.editedSheet=normal.partPath;
      }
      for (const mode of modes) {
        const output=doc.compile({mode}).bytes;
        const next=open(file,output);
        try {
          assert.deepEqual(inspect(next,unzipSync(output)),before,file+' '+mode);
          if (normal) assert.equal(next.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:normal.id,cell:'Z42'}}).xlsx.cell.value,42);
          result[mode]=sha(output);
        } finally { next.close(); }
      }
      results.push(result);
    } finally { doc.close(); }
  }
  const owners=results.flatMap(item=>item.owners);
  assert.equal(owners.length,37);
  assert.equal(owners.flatMap(r=>r.audio).length,9);
  assert.equal(owners.filter(b=>b.kind==='chartSheet').length,1);
  const report={samples:files.length,withDrawings:results.length,edited:results.filter(r=>r.editedSheet).length,
    owners:owners.length,anchors:owners.flatMap(item=>item.art).length,results};
  console.log('S-P08',report.samples,report.withDrawings,report.edited,report.owners,report.anchors);
  writeFileSync(reportFile,JSON.stringify(report,null,2)+'\n');
});

test('S-P08 refuses additional, misplaced and unreferenced drawing parts without modifying the input',()=>{
  for (const mutation of ['spare','orphan','unbound','foreign-owner','external']) {
    const z=unzipSync(source);
    const spare='xl/drawings/spare.xml';
    if (mutation==='spare'||mutation==='orphan') {
      z[spare]=z[drawing];
      change(z,'[Content_Types].xml','</Types>',
        '<Override PartName="/'+spare+'" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>');
    }
    const link='<Relationship Id="rSpare" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/spare.xml"/>';
    if (mutation==='spare') change(z,sheetRels,'</Relationships>',link+'</Relationships>');
    if (mutation==='unbound') change(z,sheet,/<x:drawing [^>]+\/>/u,'');
    if (mutation==='foreign-owner') change(z,'xl/_rels/workbook.xml.rels','</Relationships>',
      link.replace('../drawings/spare.xml','drawings/survey-images.xml')+'</Relationships>');
    if (mutation==='external') change(z,sheetRels,'Target="../drawings/survey-images.xml"',
      'TargetMode="External" Target="https://example.invalid/drawing.xml"');
    const bytes=zipSync(z),before=sha(bytes);
    const doc=open('bad-link.xlsx',bytes);
    try {
      assert.throws(()=>doc.compile({mode:'full'}),/drawing/iu,mutation);
      assert.equal(sha(bytes),before);
    } finally {doc.close();}
  }
});
