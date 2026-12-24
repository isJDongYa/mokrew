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
const checkFiles = documentCheck('xlsx', 'xml-maps');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
const { parseOoxmlXml,findOoxmlElements,getOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');
const filename = 'xlsx-81-harbor-xml-maps.xlsx';
const payload = 'xlsx-81-harbor-xml-import.xml';
const authoredParts = ['xl/sounding-maps.xml','xl/worksheet-soundings.xml','xl/tables/mapped-notes.xml'];
const initialXml = readFileSync(join(fixtures,payload),'utf8');
const encode = text => Buffer.from(text,'utf8').toString('base64');
const nativeInput = (xml=initialXml,mapId='1') => ({view:'xmlMap',action:'import',mapId,base64:encode(xml)});
const nativeOutput = {view:'xmlMap',action:'export',mapId:'1'};
const updates = [['B5',27.625],['A4','0007'],['A5','0012'],['B4','North & East Gates'],['B5','南堤 <待复核>'],['C4',true],['C5',false]];
const getRecords = xml => findOoxmlElements(parseOoxmlXml(xml),'urn:harbor:sounding','observation');

test('XLSX E223–E225 source selection, schema-checked mapped input, native grid save/reopen, and output XML',async () => {
  const input = readFileSync(join(fixtures,filename));
  const original = unzipSync(input);
  const native = createXlsxDocumentSession(filename,input);
  try {
    const source = await native.readWorkbookView({view:'xmlMap'});
    const fields = map => map.bindings.map(binding=>[binding.name,binding.sheet,binding.first,binding.last,binding.type,binding.part]);
    assert.deepEqual(source.maps.map(map=>[map.id,map.name,map.schemaId,map.available]),[
      ['1','Harbor soundings','HarborSoundingSchema',true],['2','Archived register','ArchiveRecordSchema',true],
    ]);
    assert.deepEqual(fields(source.maps[0]),[
      ['Calibrated depth','Intake Ledger','B5','B5','decimal',authoredParts[1]],
      ['ID','Field Notes','A4','A5','string',authoredParts[2]],
      ['Observation','Field Notes','B4','B5','string',authoredParts[2]],
      ['Status','Field Notes','C4','C5','boolean',authoredParts[2]],
    ]);
    assert.deepEqual(fields(source.maps[1]),[['Archive label','Intake Ledger','A11','A11','string',authoredParts[1]]]);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml,'2')),/root/u);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml.replace('<b:soundings','<!DOCTYPE unsafe SYSTEM "file:///fixture/absent/sample-definition.dtd"><b:soundings'))),/document type/u);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml.replace('id="0007"',''))),/attribute|schema/ui);
    await assert.rejects(()=>native.readWorkbookView(nativeInput(initialXml.replace('</b:soundings>','<b:observation id="0122"><b:message form="field">Tidal archive</b:message><b:verified>true</b:verified></b:observation></b:soundings>'))),/fit the authored table range/u);
    const planned = await native.readWorkbookView(nativeInput());
    assert.equal(planned.matched,7);
    assert.deepEqual(planned.commands.map(item=>[item.cell,item.value]),updates);
    assert.ok(native.apply({kind:'document.batch',commands:planned.commands}).changed);
    const repaint = await native.readWorkbookView({view:'grid',sheet:'workbook:sheet:2',rowStart:4,rowCount:2,columnStart:3,columnCount:1});
    assert.deepEqual(repaint.rows.map(row=>row.cells[0].value),['TRUE','FALSE']);
    assert.ok(native.undo());
    assert.ok(native.redo());
  } finally { native.close() }

  await withDocumentWorkspace(checkFiles.output, 'Harbor XML mappings', async (root, dispatch) => {
    const path = join(root,filename);
    copyFileSync(join(fixtures,filename),path);
    const open = async () => (await dispatch('document.open',{path})).id;
    const preview = async (id,request) => (await dispatch('document.preview',{id,...request})).content;
    const id = await open();
    const {commands} = await preview(id,nativeInput());
    await dispatch('document.mode',{id,edit:true});
    await dispatch('document.command',{id,command:{kind:'document.batch',commands}});
    await dispatch('document.save',{id});
    const after = unzipSync(readFileSync(path));
    for (const part of authoredParts) assert.deepEqual(after[part],original[part],part);
    await dispatch('document.discard',{id});
    const reopened = await open();
    const table = await preview(reopened,{view:'grid',sheet:'workbook:sheet:2',rowStart:4,rowCount:2,columnStart:1,columnCount:3});
    assert.deepEqual(table.rows.map(row=>row.cells.map(cell=>cell.value)),[['0007','North & East Gates','TRUE'],['0012','南堤 <待复核>','FALSE']]);
    const outputXml = await preview(reopened,nativeOutput);
    assert.equal(outputXml.name,'Harbor soundings.xml');
    assert.match(outputXml.xml,/<h:depth>27\.625<\/h:depth>/u);
    assert.match(outputXml.xml,/<h:message form="field">North &amp; East Gates<\/h:message>/u);
    const exported = getRecords(outputXml.xml);
    assert.deepEqual(exported.map(node=>getOoxmlAttribute(node,'','id')),['0007','0012']);
    assert.deepEqual((await preview(reopened,nativeInput(outputXml.xml))).commands.map(item=>[item.cell,item.value]),updates);
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-81-native-xml-maps-reopened.xlsx'));
    writeFileSync(join(output,'xlsx-81-native-exported.xml'),outputXml.xml);
  });
});
