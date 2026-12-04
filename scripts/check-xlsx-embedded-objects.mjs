import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixturePath = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output = resolve(process.argv[3] ?? 'dist/test-results/xlsx-embedded-objects');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')).href);
const filename = 'xlsx-59-harbor-archive-objects.xlsm';
const sheetPart = 'xl/worksheets/sheet1.xml';
const vmlPart = 'xl/drawings/archive.vml';
const olePart = 'xl/embeddings/gate-results.bin';
const olePreview = 'xl/media/gate-results.png';
const ink = 'xl/ink/field-mark.ink';
const diagramData = 'xl/diagrams/data1.xml';
const diagramFallback = 'xl/media/diagram-fallback.png';
const activeX = 'xl/activeX/activeX1.bin';
const connections = 'xl/connections.xml';
const linkedCell = "'Intake Ledger'!$B$5";
const classId = '{D7053240-CE69-11CD-A777-00DD01143C57}';
const originalDescription = 'Legacy meter readings from the restricted harbor archive';

test('XLSX P264–P274 native passive objects, fallback resources, cached values and legacy connection source survive AST save and reopen',async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx59-')));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root,'home');
  const runtime = new RunningTree(join(root,'state'));
  const path = join(root,filename);
  copyFileSync(join(fixturePath,filename),path);
  try {
    const workspace = await runtime.dispatch('workspace.add',{ path:root,name:'Harbor archive test' });
    const call = (action, args) => runtime.dispatch(action,{ workspace:workspace.id,homeWorkspace:workspace.id,...args });
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const section = (id,key,options={}) => preview(id,'workbook-package',{ section:key,...options });
    const source = unzipSync(readFileSync(path));

    async function verifyObjects(id) {
      const report = await section(id,'objects');
      const rows = new Map(report.rows.map(row => [row.kind,row]));
      assert.equal(report.total,7);
      assert.equal((await section(id,'objects',{ query:'rDiagramLayout' })).total,1);
      const control = rows.get('control');
      assert.equal(control.linkedCell,linkedCell);
      assert.equal(control.shape,'1044');
      assert.equal(control.controlType,'Checkbox');
      assert.equal(control.visibility,'hidden');
      assert.ok(control.style.includes('width:92pt'));
      assert.equal(control.anchor,'1, 8, 4, 3, 3, 9, 6, 14');
      assert.equal(control.classId,classId);
      assert.equal(control.persistence,'persistStream');
      assert.equal(control.binaryBytes,source[activeX].length);
      assert.ok(control.relationships.some(item=>item.resolved===activeX));
      const ole = rows.get('ole');
      assert.equal(ole.progId,'Package');
      assert.equal(ole.part,olePart);
      assert.equal(ole.binaryBytes,source[olePart].length);
      assert.ok(ole.relationships.some(item=>item.source===sheetPart && item.resolved===olePart));
      assert.equal(ole.fallback,olePreview);
      assert.equal(rows.get('legacy-drawing').relationships[0].source,sheetPart);
      assert.equal(rows.get('legacy-drawing').part,vmlPart);
      const note = rows.get('note');
      assert.equal(note.cell,'B6');
      assert.equal(note.visibility,'visible');
      assert.equal(note.anchor,'1, 14, 5, 9, 3, 15, 7, 11');
      assert.match(note.shape,/_x0000_s1046/u);
      assert.equal(rows.get('ink').part,ink);
      assert.equal(rows.get('ink').fallback,'xl/media/ink-fallback.png');
      assert.equal(rows.get('diagram').fallback,diagramFallback);
      assert.ok(rows.get('diagram').relationships.some(row=>row.resolved===diagramData));
      assert.ok(rows.get('diagram').relationships.some(row=>row.resolved===diagramFallback));
      assert.ok(rows.get('ink').relationships.some(row=>row.resolved==='xl/media/ink-fallback.png'));
      assert.ok(rows.get('diagram').relationships.some(row=>row.resolved==='xl/diagrams/drawing1.xml'));
      for (const part of [olePreview,diagramFallback,'xl/media/ink-fallback.png']) {
        const picture = await section(id,'object-image',{ part });
        assert.equal(picture.mediaType,'image/png');
        assert.deepEqual(Buffer.from(picture.base64,'base64'),Buffer.from(source[part]));
      }
      await assert.rejects(()=>section(id,'object-image',{ part:activeX }),/未找到/u);
      assert.equal(rows.get('connection').description,originalDescription);
      assert.equal(rows.get('connection').part,connections);
      return rows;
    }

    const id = await open();
    const initialObjects = await verifyObjects(id);
    const sheet = (await preview(id,'workbench')).workbook.sheets[0].id;
    async function verifyGrid(id,edit) {
      const grid = await preview(id,'grid',{ sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:7 });
      const cells = new Map(grid.rows.flatMap(row=>row.cells).map(cell=>[cell.ref,cell]));
      assert.equal(cells.get('A1').value,'HARBOR OBJECT ARCHIVE');
      assert.equal(cells.get('D2').value,' Tide reference');
      assert.equal(cells.get('D3').value,'13.125');
      assert.equal(cells.get('D3').formula,'1+12.125');
      assert.equal(cells.get('B5').value,edit?'24':'14');
      assert.equal(cells.get('D9').value,edit?'104':'94');
    }
    await verifyGrid(id,false);
    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id });
    const saved = unzipSync(readFileSync(path));
    for (const part of [vmlPart,ink,diagramData,diagramFallback,connections,olePart,olePreview,activeX,
      'xl/activeX/activeX1.xml','xl/activeX/_rels/activeX1.xml.rels','xl/drawings/archive.xml','xl/drawings/_rels/archive.xml.rels',
      'xl/worksheets/_rels/sheet1.xml.rels','xl/diagrams/_rels/data1.xml.rels','xl/archive-comments.xml']) {
      assert.deepEqual(saved[part],source[part],part);
    }
    const savedGrid = Buffer.from(saved[sheetPart]).toString('utf8');
    assert.match(savedGrid,/<x:f>1\+12\.125<\/x:f><x:v>13\.125<\/x:v>/u);
    assert.match(savedGrid,/<x:t xml:space="preserve"> Tide <\/x:t>/u);
    assert.match(savedGrid,/<x:oleObject[^>]+r:id="rGateResult"/u);
    assert.match(savedGrid,/<x:control[^>]+r:id="rLegacyGaugeControl"/u);
    await call('document.discard',{ id });
    const after = await open();
    assert.deepEqual(await verifyObjects(after),initialObjects);
    await verifyGrid(after,true);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-59-native-embedded-objects-reopened.xlsm'));
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(root,{recursive:true,force:true});
  }
});
