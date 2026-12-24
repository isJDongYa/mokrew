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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'structural-commands');
import {checkDiagramTree} from '../docx-diagram-proof.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root = checkFiles.root;
const fixtures = join(root, '__echoink_document_fixtures__', 'docx');
const output = checkFiles.output;
if (output) mkdirSync(output, { recursive: true });
const blank = readFileSync(join(fixtures, 'docx-86-empty-paper.docx')); // D133
const facing = readFileSync(join(fixtures, 'docx-13-facing-zoom-and-labels.docx')); // D024
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const copy = bytes => open('copy.docx', Buffer.from(bytes));
const body = s => s.read({ scope:'body', limit:64 }).word.items;
const main = 'word/document.xml';
const sections = s => s.read({ scope:'overview' }).word.items;
const table = s => s.ast().word.blocks.find(b => b.type === 'table');
const drawing = s => s.ast().word.blocks.find(b => b.diagram);
const removeSection = index => ({ kind:'word.deleteSection', sectionId:'word:section:'+index });
function removeBand(s, axis = 'row') {
  const t = table(s), row = t.rows.at(-1);
  return { kind:'word.deleteLastTableBand', tableId:t.id, rowId:row.id, cellId:row.cells.at(-1).id, axis };
}

// Only fixture construction uses XML. Every edit under test starts by opening
// an independent package and goes through the native revisioned session.
function variant(bytes, transform) {
  const parts = unzipSync(bytes);
  const xml = strFromU8(parts[main]);
  const changed = transform(xml);
  assert.notEqual(changed, xml);
  return zipSync({ ...parts, [main]:strToU8(changed) });
}
function rejects(s, command, pattern, expectedRevision = s.state().revision) {
  const ast = s.ast(), state = s.state(), usage = s.historyUsage();
  assert.throws(() => s.apply(command, { expectedRevision }), pattern, command.kind);
  assert.strictEqual(s.ast(), ast);
  assert.deepEqual(s.state(), state);
  assert.deepEqual(s.historyUsage(), usage);
}
function lifecycle(name, bytes, command, check, paths = [main]) {
  const s = copy(bytes), before = s.ast();
  const result = s.apply(command, { expectedRevision:0 });
  assert.ok(result.changed && s.state().dirty && s.state().revision === 1);
  const after = s.ast();
  check(s);
  rejects(s, command, {code:'docx-revision-conflict'}, 0);
  assert.ok(s.undo());
  assert.strictEqual(s.ast(), before);
  assert.equal(s.state().dirty, false);
  assert.equal(hash(s.serialize()), hash(bytes));
  assert.ok(s.redo());
  assert.strictEqual(s.ast(), after);
  assert.equal(s.state().revision, 3);
  check(s);
  const saved = s.serialize();
  const input = unzipSync(bytes), actual = unzipSync(saved);
  const delta = [...new Set([...Object.keys(input), ...Object.keys(actual)])]
    .filter(k => !input[k] || !actual[k] || hash(input[k]) !== hash(actual[k])).sort();
  assert.deepEqual(delta, [...result.changedParts].sort());
  assert.deepEqual(delta, [...paths].sort());
  s.close();
  const reopened = copy(saved);
  check(reopened);
  const p = reopened.ast().word.blocks.find(b => b.type === 'paragraph');
  reopened.apply({kind:'word.insertParagraph', afterParagraphId:p.id, text:'复开续写'}, {expectedRevision:0});
  const final = copy(reopened.serialize());
  assert.ok(body(final).some(b => b.preview === '复开续写'));
  if (output) writeFileSync(join(output,name+'.docx'), saved);
  console.log(name, hash(bytes), hash(saved), delta.join(','));
  return saved;
}
const restrictions = [
  [{ kind:'word.setTrackChanges', enabled:true }, { kind:'word.setTrackChanges', enabled:false }],
  [{ kind:'word.setDocumentProtection', protection:{edit:'readOnly', enforcement:true, formatting:false} },
    { kind:'word.setDocumentProtection', protection:null }],
];
function verifyRestrictions(bytes, command) {
  for (const [restrict, release] of restrictions) {
    const s = copy(bytes);
    s.apply(restrict);
    const restricted = s.serialize();
    rejects(s, command, /保护|禁止|tracking|protected/iu);
    assert.equal(hash(s.serialize()), hash(restricted));
    const fresh = copy(restricted);
    rejects(fresh, command, /保护|禁止|tracking|protected/iu);
    fresh.apply(release);
    assert.ok(fresh.apply(command, {expectedRevision:fresh.state().revision}).changed);
  }
}

const entries = (layout, count) => Array.from({length:count}, (_, i) =>
  ({ text:'节点'+i, shape:i%2 ? 'diamond' : 'roundRect', depth:layout==='mind' && i ? 1 : 0 }));
function insertDiagram(layout = 'mind', count = 2) {
  return { kind:'word.insertDiagram', layout, afterParagraphId:body(copy(blank))[0].id, items:entries(layout,count) };
}
function checkDiagram(items, s) {
  const d = drawing(s);
  const nodes = d.diagram.nodes.filter(n => n.type==='node');
  assert.deepEqual(nodes.map(n => [n.text,n.geometry]), items.map(n => [n.text,n.shape]));
  assert.deepEqual(d.diagram.cachedDrawing.flatMap(n => n.label ? [n.label.text] : []), items.map(n=>n.text));
  const { container, xmlParts } = s.ast();
  assert.deepEqual(container.missingTargets,[]);
  const links = container.relationshipSets.find(group=>group.sourcePart===main).relationships;
  const paths = d.diagram.parts;
  const cacheNs = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
  const extension = (path, name) => {
    const matches=[];
    function visit(n) {
      if (n.name?.namespaceUri===cacheNs && n.name.localName===name) matches.push(n);
      for (const child of n.children??[]) visit(child);
    }
    visit(xmlParts.find(p=>p.path===path).tree);
    assert.equal(matches.length,1);
    return matches[0];
  };
  const cacheId = extension(paths.data,'dataModelExt').attributes.find(a=>a.name.localName==='relId').value;
  assert.equal(links.find(r=>r.id===cacheId).resolvedTarget,paths.drawing);
  checkDiagramTree(extension(paths.drawing,'spTree'),d.diagram);
  for (const [name,path] of Object.entries(paths)) {
    const target=links.filter(r=>r.resolvedTarget===path && r.targetMode==='Internal');
    assert.equal(target.length,1);
    assert.equal(target[0].type.split('/').at(-1),'diagram'+name[0].toUpperCase()+name.slice(1));
  }
  const points = new Map(d.diagram.nodes.map(p=>[p.id,p]));
  const edges = d.diagram.connections;
  assert.equal(points.size,d.diagram.nodes.length);
  assert.equal(new Set(edges.map(e=>e.id)).size,edges.length);
  for (const edge of edges) assert.ok(points.has(edge.sourceId) && points.has(edge.destinationId));
  for (const node of nodes) {
    const presentation=edges.filter(e=>e.type==='presentation-of' && e.sourceId===node.id);
    assert.equal(presentation.length,1);
    const shapeId=presentation[0].destinationId;
    assert.equal(points.get(shapeId).presentationAssociationId,node.id);
    const shapes=d.diagram.cachedDrawing.filter(shape=>shape.modelId===shapeId);
    assert.equal(shapes.length,1);
    assert.equal(shapes[0].label.text,node.text);
    assert.equal(shapes[0].geometry,node.geometry);
    assert.ok(shapes[0].width>0 && shapes[0].height>0);
  }
  const detail = s.read({scope:'diagrams', id:d.drawingId, limit:32}).word;
  const tree = detail.items.filter(n => n.type==='node');
  assert.deepEqual(tree.map(n=>n.text), items.map(n=>n.text));
  const rootId = detail.items.find(n=>n.type==='document').id;
  for (const [i,n] of tree.entries()) assert.equal(n.parentId,items[i].depth ? tree[0].id : rootId);
}
for (const layout of ['process','flow','mind']) {
  test('WC-180 / WC-181 / LD-02 '+layout+' 1, 2, 18, 19 nodes, unsaved Agent view and cold reopen', () => {
    for (const n of [1,19]) rejects(copy(blank),insertDiagram(layout,n),/节点/u);
    for (const n of [2,18]) {
      const insert = insertDiagram(layout,n), sample = copy(blank);
      sample.apply(insert);
      const d = drawing(sample), files = d.diagram.parts;
      const name = layout+'-'+n;
      const saved = lifecycle('WC-180-'+name, blank, insert, checkDiagram.bind(null,insert.items),
        [main,'word/_rels/document.xml.rels','[Content_Types].xml',...Object.values(files)]);
      const items = entries(layout,n);
      items[1].text = '第二节点已改';
      const edit = {kind:'word.editLocalDiagram', layout, drawingId:d.drawingId, items};
      lifecycle('WC-181-'+name, saved, edit, checkDiagram.bind(null,items), [files.data,files.drawing]);
      for (const size of [1,19]) rejects(copy(saved),{...edit,items:entries(layout,size)},/节点/u);
    }
  });
}
test('LD-03 / LD-04 malformed node, stale drawing, protected and tracked insert/edit', () => {
  const insert = insertDiagram(), s = copy(blank);
  s.apply(insert);
  const id = drawing(s).drawingId;
  const edit = {kind:'word.editLocalDiagram',layout:'mind',drawingId:id,items:entries('mind',2)};
  edit.items[1].text='修改';
  for (const invalid of [{depth:2},{depth:5},{depth:0},{depth:0.5},{text:' '},{text:'A'.repeat(121)},{shape:'bad'}]) {
    for (const command of [insert,edit]) {
      rejects(s,{...command,items:[command.items[0],{...command.items[1],...invalid}]},/图示|思维导图/u);
    }
  }
  rejects(s,{...edit,layout:'flow'},/图示/u);
  verifyRestrictions(blank,insert);
  verifyRestrictions(s.serialize(),edit);
  s.apply(insert);
  s.apply({kind:'word.deleteDrawing',drawingId:id});
  assert.equal(s.ast().word.blocks.filter(b=>b.diagram).length,1);
  rejects(s,edit,/图示/u);
});

function sampleTable(rows, columns) {
  const s = copy(blank);
  const paragraphId = body(s)[0].id;
  s.apply({kind:'word.setParagraph',paragraphId,runs:[{text:'Before',italic:true}]});
  s.apply({kind:'word.insertParagraph',afterParagraphId:paragraphId,text:'After'});
  s.apply({kind:'word.setRunFormat',paragraphId:body(s)[1].id,startOffset:0,endOffset:5,format:{bold:true}});
  s.apply({kind:'word.insertTable',rows,columns,afterParagraphId:paragraphId});
  for (const row of table(s).rows) for (const c of row.cells) {
    s.apply({kind:'word.setParagraph',paragraphId:c.blocks[0].id,runs:[{text:'Cell '+c.gridColumnIndex}]});
  }
  return s.serialize();
}
function checkTableDeleted(s) {
  assert.deepEqual(body(s).map(b=>b.preview),['Before','After']);
  const blocks = s.ast().word.blocks;
  assert.equal(blocks[0].runs[0].italic,true);
  assert.equal(blocks[1].runs[0].bold,true);
  assert.ok(!table(s));
}
for (const [rows,columns,axis] of [[1,2,'row'],[2,1,'column'],[1,1,'row'],[1,1,'column']]) {
  test('WC-182 D133 delete last '+axis+' of '+rows+'x'+columns+', preserving distinct styled neighbors', () => {
    const bytes=sampleTable(rows,columns), s=copy(bytes), command=removeBand(s,axis);
    assert.equal(table(s).rows.length,rows);
    assert.equal(table(s).rows[0].cells.length,columns);
    lifecycle('WC-182-'+rows+'x'+columns+'-'+axis,bytes,command,checkTableDeleted);
    verifyRestrictions(bytes,command);
  });
}

const markers = {
  bookmark:['<w:bookmarkStart w:id="42" w:name="span"/>','<w:bookmarkEnd w:id="42"/>'],
  comment:['<w:commentRangeStart w:id="42"/>','<w:commentRangeEnd w:id="42"/>'],
  field:['<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>',
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'],
};
test('WC-182 reject stale, non-unique and mismatched bands, nested objects, fields and crossing ranges',()=>{
  const wide=copy(sampleTable(1,2)), tall=copy(sampleTable(2,1));
  rejects(wide,removeBand(wide,'column'),/表格结构/u);
  rejects(tall,removeBand(tall,'row'),/表格结构/u);
  const command=removeBand(tall,'column');
  for (const wrong of [{rowId:table(tall).rows[0].id},{tableId:'stale'},{cellId:'stale'},{rowId:'stale'},
    {rowId:undefined},{axis:'not-an-axis'}]) rejects(tall,{...command,...wrong},/表格|not found/iu);
  const bytes=sampleTable(1,1);
  for (const nested of ['<w:fldSimple w:instr=" PAGE "/>','<w:r><w:object/></w:r>',
    '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>']) {
    const s=copy(variant(bytes,xml=>nested.startsWith('<w:tbl>')
      ? xml.replace('</w:tcPr>', '</w:tcPr>'+nested)
      : xml.replace(/<w:r><w:t[^>]*>Cell 0/u,nested+'$&')));
    rejects(s,removeBand(s),/嵌套|表格/u);
  }
  for (const [start,end] of Object.values(markers)) {
    for (const where of ['Cell 0','After']) {
      const s=copy(variant(bytes,xml=>xml.replace(/<w:r>(?=[\s\S]*?Before)/u,start+'<w:r>')
        .replace(new RegExp('<w:r>(?:(?!</w:r>)[\\s\\S])*?'+where,'u'),end+'$&')));
      rejects(s,removeBand(s),/嵌套|crosses/u);
    }
  }
});

function sampleSections() {
  const s = copy(facing);
  for (const [story,index] of [['header',0],['footer',1]]) {
    s.apply({kind:'word.setHeaderFooter',sectionId:'word:section:'+index,story,type:'default',
      text:'D024 '+story,alignment:'left'});
  }
  assert.ok(sections(s)[2].headers[0].inherited && sections(s)[2].footers[0].inherited);
  return s.serialize();
}
const paragraphs = s => s.ast().word.blocks.map(b=>[b.text,b.styleId,b.paragraphFormat]);
for (const index of [1,2]) {
  test('WC-183 D024 delete section '+index+' with inherited header and footer, keeping every other block',()=>{
    const bytes = sampleSections(), source = copy(bytes);
    const original = sections(source);
    const {startBlockIndex:start,endBlockIndex:end} = original[index];
    const expected = paragraphs(source).filter((_,i)=>i<start || i>=end);
    assert.equal(original.length,3);
    const check = s => {
      const remaining=sections(s);
      assert.deepEqual(paragraphs(s),expected);
      assert.deepEqual(body(s).map(p=>p.preview),expected.map(p=>p[0]));
      assert.deepEqual(remaining.map(r=>r.pageLayout),original.filter((_,i)=>i!==index).map(r=>r.pageLayout));
      assert.deepEqual(remaining.map(r=>[r.startBlockIndex,r.endBlockIndex]),[[0,23],[23,index===1?25:32]]);
      assert.deepEqual(remaining[0].headers,original[0].headers);
      assert.deepEqual(remaining[0].footers,[]);
      assert.deepEqual(remaining[1].headers,original[2].headers);
      assert.deepEqual(remaining[1].footers,original[1].footers);
    };
    lifecycle('WC-183-section-'+index,bytes,removeSection(index),check);
    verifyRestrictions(bytes,removeSection(index));
  });
}
test('WC-037 deleting just a break keeps all text, unlike WC-183',()=>{
  const s=copy(facing), expected=paragraphs(s);
  s.apply({kind:'word.deleteSectionBreak', sectionId:'word:section:1'});
  const fresh=copy(s.serialize());
  assert.deepEqual(paragraphs(fresh),expected);
  assert.deepEqual(sections(fresh).map(item=>item.pageLayout.pageNumberStart),[undefined,31]);
});
test('WC-183 refuse first, stale, locked or crossing section without changing history',()=>{
  const s=copy(facing);
  for (const index of [0,3]) rejects(s,removeSection(index),/first section/u);
  const locked=variant(facing,xml=>xml.replace(/<w:r><w:t>Instrument 01[^<]*<\/w:t><\/w:r>/u,
    '<w:sdt><w:sdtPr><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>$&</w:sdtContent></w:sdt>'));
  rejects(copy(locked),removeSection(1),/protected/u);
  for (const [start,end] of Object.values(markers)) {
    for (const [a,b] of [['V-LOG-18','Instrument 01'],['Instrument 01','FINAL-PAPE'],['V-LOG-18','FINAL-PAPE']]) {
      const xml=variant(facing,text=>text.replace('<w:r><w:t>'+a,start+'<w:r><w:t>'+a)
        .replace('<w:r><w:t>'+b,end+'<w:r><w:t>'+b));
      rejects(copy(xml),removeSection(1),/crosses/u);
      if (b==='FINAL-PAPE') rejects(copy(xml),removeSection(2),/crosses/u);
    }
  }
  const local=variant(facing,text=>text.replace('<w:r><w:t>Instrument 01',markers.bookmark[0]+'<w:r><w:t>Instrument 01')
    .replace('<w:r><w:t>Instrument 02',markers.bookmark[1]+'<w:r><w:t>Instrument 02'));
  assert.ok(copy(local).apply(removeSection(1)).changed);
  assert.ok(copy(local).apply(removeSection(2)).changed);
});

const internal = {
  applyListEdits:/word.editList/, applyFieldEdits:/field edit or refresh/, writeCaption:/caption command/,
  writeCaptionReference:/caption command/, writeHeadingContents:/table of contents command/,
  applyBibliographyStyle:/bibliography style command/, writeDatabaseCache:/DATABASE field/,
  writeLinkedFieldCache:/linked DOCX fields/, writeMailMergeRecipientRules:/mail recipient/,
  flattenMailMergeFields:/mail merge results/,
};
test('LD-01 direct and batched internal plans remain private during change tracking',()=>{
  for (const tracked of [false,true]) {
    const s=copy(blank);
    if (tracked) s.apply({kind:'word.setTrackChanges',enabled:true});
    for (const [name,pattern] of Object.entries(internal)) {
      const command={kind:'word.'+name,edits:[]};
      rejects(s,command,pattern);
      rejects(s,{kind:'document.batch',commands:[command]},pattern);
    }
  }
});

// Exercise the two public callers on separate copies. The agent obtains target
// IDs through document_read, including nested table cells and diagram details.
test('LD-01 / WC-180–183 editor and document_edit share one current, authorized AST',async()=>{
  const { RunningTree } = await installed('tree/dist/startup.js');
  const temp = mkdtempSync(join(output ?? tmpdir(),'catalog-'));
  const project = join(temp,'project');
  mkdirSync(project);
  const oldHome = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(temp,'home');
  const tree = new RunningTree(join(temp,'runtime'));
  try {
    const workspace = (await tree.dispatch('workspace.add',{name:'Structural commands',path:project})).id;
    const grid = sampleTable(1,2), section = sampleSections();
    const diagram = copy(blank);
    diagram.apply(insertDiagram());
    for (const [label,bytes] of [['insert',blank],['edit',diagram.serialize()],['row',grid],['section',section]]) {
      for (const caller of ['editor','agent']) {
        const path=join(project,label+'-'+caller+'.docx');
        writeFileSync(path,bytes);
        const {id}=await tree.dispatch('document.open',{workspace,path});
        await tree.dispatch('document.mode',{id,edit:true});
        const preview=()=>tree.dispatch('document.preview',{id});
        const agent=(name,input)=>tree.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
        const read=async(scope,objectId)=>{
          let reply=await agent('document_read',{word:{scope,...(objectId?{id:objectId}:{})}});
          if(reply.detailResource)reply=JSON.parse(tree.resources.bytes(reply.detailResource).toString());
          assert.equal(reply.ok,true);
          const data=JSON.parse(reply.text);
          assert.deepEqual(data.source,{kind:'session',id,revision:data.document.revision});
          return data.content.word;
        };
        const {document:{revision},content:{word}}=await preview();
        const edit=(command,version=revision)=>caller==='agent'
          ? agent('document_edit',{revision:version,command})
          : tree.dispatch('document.command',{id,revision:version,command});
        const viaAgent=caller==='agent';
        let command;
        if(label==='insert'){
          command={...insertDiagram(),afterParagraphId:viaAgent?(await read('body')).items[0].id:word.blocks[0].id};
          for(const [name,pattern] of Object.entries(internal)){
            await assert.rejects(edit({kind:'word.'+name,edits:[]}),pattern);
          }
          await assert.rejects(edit({kind:'word.applyComparisonEdits',edits:[]}),/比对/u);
          await assert.rejects(edit({kind:'document.batch',commands:[{kind:'word.applyComparisonEdits',edits:[]}]}),/比对/u);
        } else if(label==='edit'){
          const drawingId=viaAgent?(await read('diagrams')).items[0].drawingId:word.blocks.find(b=>b.diagram).drawingId;
          command={kind:'word.editLocalDiagram',layout:'mind',drawingId,items:entries('mind',2)};
          command.items[1].text='交叉读写';
        } else if(label==='row'){
          const target=(viaAgent?(await read('body')).items:word.blocks).find(b=>b.type==='table');
          const [row]=viaAgent?(await read('table',target.id)).items:target.rows;
          command={kind:'word.deleteLastTableBand',axis:'row',tableId:target.id,rowId:row.id,cellId:row.cells[0].id};
        } else {
          const sectionId=(viaAgent?(await read('overview')).items:word.sections)[1].id;
          command={kind:'word.deleteSection',sectionId};
        }
        await edit(command);
        await assert.rejects(edit(command),/版本|revision/iu);
        assert.equal(hash(readFileSync(path)),hash(bytes));
        const check=async()=>{
          const current=await preview();
          const w=current.content.word;
          assert.ok(current.document.dirty);
          if(label==='section'){
            assert.equal(w.sections.length,2);
            assert.equal((await read('overview')).items[1].pageLayout.pageNumberStart,31);
          } else if(label==='row'){
            assert.deepEqual(w.blocks.map(p=>p.text),['Before','After']);
            assert.deepEqual((await read('body')).items.map(b=>b.preview),['Before','After']);
          } else {
            const d=w.blocks.find(b=>b.diagram);
            const items=(await read('diagrams',d.drawingId)).items;
            assert.equal(items.at(-1).text,command.items[1].text);
            assert.equal(d.diagram.nodes.filter(n=>n.type==='node')[1].text,command.items[1].text);
          }
        };
        await check();
        await tree.dispatch('document.command',{id,direction:'undo'});
        assert.equal((await preview()).document.dirty,false);
        await tree.dispatch('document.command',{id,direction:'redo'});
        await check();
        await tree.dispatch('document.save',{id});
        const fresh=copy(readFileSync(path));
        if(label==='section') assert.deepEqual(sections(fresh).map(x=>x.pageLayout.pageNumberStart),[undefined,31]);
        else if(label==='row') checkTableDeleted(fresh);
        else checkDiagram(command.items,fresh);
        console.log(caller,command.kind,'revision',revision,'→',(await preview()).document.revision,hash(readFileSync(path)));
      }
    }
  } finally {
    await tree.close();
    if(oldHome===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=oldHome;
    rmSync(temp,{recursive:true,force:true});
  }
});

test('a local diagram remains editable beside a strict main part at the package root',async()=>{
  const source=copy(readFileSync(join(fixtures,'docx-37-canal-service-notice-strict.docx')));
  const items=entries('mind',2),layout='mind';
  source.apply({kind:'word.insertDiagram',afterParagraphId:body(source)[0].id,layout,items});
  const [{id}]=source.read({scope:'drawings'}).word.items;
  const read=s=>s.read({scope:'drawings',id}).word.item.diagram;
  const initial=read(source);
  assert.match(initial.parts.data,/^diagrams\/mokrew-data/u);
  items[1].text='Inside branch';
  source.apply({kind:'word.editLocalDiagram',drawingId:id,layout,items});
  assert.ok(source.undo());assert.deepEqual(read(source),initial);
  assert.ok(source.redo());
  const cold=copy(source.save());
  assert.deepEqual(read(cold),read(source));
  assert.equal(read(cold).cachedDrawing.filter(n=>n.label).at(-1).label.text,'Inside branch');
  assert.deepEqual((await cold.validateSchema()).issues,[]);
  cold.close();source.close();
});
