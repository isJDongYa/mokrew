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
import { documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'authored-extensions');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const filename = 'xlsx-67-soundings-extension-register.xlsx';
const sheetPath = 'xl/worksheets/sheet1.xml';
const sourceValues = 'xl/richData/source-values.xml';
const contributors = 'xl/persons/collaborators.xml';
const comments = 'xl/threadedComments/author-observations.xml';
const survey = 'xl/surveys/soundings-intake.xml';
const table = 'xl/tables/soundings.xml';
const drawing = 'xl/drawings/drawing1.xml';

test('XLSX-P275–P278 authored function names, protected source IDs, collaborative parts and accessibility descriptions survive native edit',async () => {
  await withDocumentWorkspace(checkFiles.output, 'Soundings extensions', async (root, call) => {
    const path = join(root,filename);
    copyFileSync(join(fixtures,filename),path);
    const open = async () => (await call('document.open',{ path })).id;
    const preview = async (id,view,options={}) => (await call('document.preview',{ id,view,...options })).content;
    const extension = (id,query) => preview(id,'workbook-package',{ section:'extensions',query });
    const first = unzipSync(readFileSync(path));

    async function verifyExtensions(id) {
      const { rows } = await extension(id);
      const groups = kind => rows.filter(row=>row.kind===kind);
      assert.deepEqual(groups('function').map(row=>[row.part,row.reference,row.title]),[
        [sheetPath,'C3','_xlfn.IFNA'],[sheetPath,'C3','_xlfn.XLOOKUP'],[sheetPath,'D3','_xlfn._xlws.FILTER'],
      ]);
      assert.equal((await extension(id,'_xlfn.FAKE')).total,0);
      assert.deepEqual(groups('provenance').map(row=>[row.part,row.source,row.license]),[[sourceValues,
        'Harbor Archive Registry · https://archive.example/tidal-observations','Restricted to licensed survey reporting']]);
      assert.equal(groups('person')[0].part,contributors);
      assert.match(groups('person')[0].details.join(' '),/Harbor Field Reviewer.*CB41AA86/u);
      assert.equal(groups('thread')[0].part,comments);
      assert.match(groups('thread')[0].details.join(' '),/B6.*Cross-check this sounding against the etched datum/u);
      const [form] = groups('survey');
      assert.deepEqual([form.part,form.title,form.sheet,form.reference,form.details],
        [survey,'Soundings intake form','Intake Ledger','{67EAB799-7347-4663-A5D8-EB20420A0EF2}',
          ['Identify your station · Station','Record north water level · North gate']]);
      const [tableText] = groups('table-access');
      assert.deepEqual([tableText.part,tableText.title,tableText.sheet,tableText.reference,tableText.description,tableText.summary],
        [table,'SoundingsReadings','Intake Ledger','A4:B8','Daily sounding stations and the archived north gauge',
          'Two columns identify each station and its north gauge value']);
      const [chartText] = groups('chart-access');
      assert.deepEqual([chartText.part,chartText.sheet,chartText.reference,chartText.description,chartText.summary,chartText.decorative],
        [drawing,'Field Notes','xl/drawings/charts/chart1.xml','Graph of readings from the north station','Archived north gauge chart',false]);
      return rows;
    }
    const id = await open();
    const workbench = (await preview(id,'workbench')).workbook;
    const sheet = workbench.sheets[0].id;
    const grid = async id => new Map((await preview(id,'grid',{ sheet,rowStart:1,rowCount:10,columnStart:1,columnCount:4 })).rows
      .flatMap(row=>row.cells).map(cell=>[cell.ref,cell.value]));
    const extensions = await verifyExtensions(id);
    let values = await grid(id);
    assert.deepEqual([values.get('A1'),Number(values.get('C3')),Number(values.get('D3')),Number(values.get('D9'))],
      ['SOUNDINGS EXTENSION REGISTER',14,19,94]);

    await call('document.mode',{ id,edit:true });
    await call('document.command',{ id,command:{ kind:'sheet.setCell',sheet,cell:'B5',value:24 } });
    await call('document.save',{ id });
    const saved = unzipSync(readFileSync(path));
    for (const part of [sourceValues,'xl/richData/source-structures.xml','xl/richData/source-flags.xml','xl/provenance-meta.xml',contributors,
      comments,survey,table,drawing,'xl/tables/_rels/soundings.xml.rels']) assert.deepEqual(saved[part],first[part],part);
    const rawSheet = Buffer.from(saved[sheetPath]).toString('utf8');
    assert.match(rawSheet,/_xlfn.IFNA\(_xlfn.XLOOKUP/u);
    assert.match(rawSheet,/_xlfn._xlws.FILTER/u);
    await call('document.discard',{ id });
    const after = await open();
    assert.deepEqual(await verifyExtensions(after),extensions);
    values = await grid(after);
    assert.deepEqual([Number(values.get('B5')),Number(values.get('D9'))],[24,104]);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-67-native-authored-extensions-reopened.xlsx'));
  });
});
