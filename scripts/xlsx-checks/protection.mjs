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
const checkFiles = documentCheck('xlsx', 'protection');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
const { readOoxmlArchive }=await installed('document/dist/opc/opc/package.js');
const filename='xlsx-53-intake-control-register.xlsm';
const priorFile='xlsx-39-transitional-calibration-schema.xlsx';
const name='Gauge recording range';
const ranges=['B5:B6','C7'];
const library=['xl/activeX/activeX1.bin','xl/activeX/activeX1.xml','xl/vbaProject.bin'];

test('XLSX-E289–E292 E294 native structure and sheet protection permit only declared ranges and preserve passive resources',async()=>{
  await withDocumentWorkspace(checkFiles.output, 'Intake controls acceptance', async (root, call) => {
    const input=join(root,filename);
      copyFileSync(join(fixtures,filename),input);
      copyFileSync(join(fixtures,priorFile),join(root,priorFile));
    const open=async name=>(await call('document.open',{path:join(root,name)})).id;
    const view=async(id,view,fields={})=>(await call('document.preview',{id,view,...fields})).content;
    const workbench=async id=>(await view(id,'workbench')).workbook;
    const packet=(id,section)=>view(id,'workbook-package',{section});
    const cmd=(id,command)=>call('document.command',{id,command});
    const original=readOoxmlArchive(readFileSync(input));
    const id=await open(filename);
    const book=await workbench(id);
    const sheetId=book.sheets[0].id;
    const cells=async id=>(await view(id,'grid',{sheet:sheetId,rowStart:1,rowCount:11,columnStart:1,columnCount:4})).rows.flatMap(row=>row.cells);
    const cell=async (id,ref)=>(await cells(id)).find(item=>item.ref===ref);
    const setCell=(id,cell,value)=>cmd(id,{kind:'sheet.setCell',sheet:sheetId,cell,value});
    const resources=(await packet(id,'resources')).rows;
    assert.deepEqual(resources.map(resource=>resource.partPath),library);
    assert.deepEqual(resources.map(resource=>resource.kind),['activeX','activeX','vba']);
    assert.ok(resources.every(resource=>resource.policy==='blocked-never-execute'));
    assert.deepEqual(resources.map(resource=>resource.partPath),(await packet(id,'resources')).rows.map(resource=>resource.partPath));
    assert.equal(book.protection.lockStructure,false);
    await call('document.mode',{id,edit:true});
    await cmd(id,{kind:'workbook.setSecurity',lockStructure:true});
    await assert.rejects(()=>cmd(id,{kind:'workbook.renameSheet',sheetId,name:'Disallowed rename'}),/工作簿结构受保护/u);
    await assert.rejects(()=>cmd(id,{kind:'workbook.addSheet',name:'Disallowed sheet'}),/工作簿结构受保护/u);
    await cmd(id,{kind:'sheet.setProtectedRanges',sheetId,ranges:[{name,ranges}]});
    await cmd(id,{kind:'sheet.setProtection',sheetId,protection:{sheet:true,objects:true,scenarios:true}});
    const gates=await workbench(id);
    assert.equal(gates.protection.lockStructure,true);
    assert.equal(gates.sheets[0].protection.sheet,true);
    assert.deepEqual(gates.sheets[0].protectedRanges[0].ranges,ranges);
    await assert.rejects(()=>setCell(id,'A1','Invalid protected title'),/单元格 A1 已锁定/u);
    await assert.rejects(()=>cmd(id,{kind:'sheet.setRange',sheet:sheetId,startCell:'B5',values:[[33,91]]}),/单元格 C5 已锁定/u);
    await assert.rejects(()=>cmd(id,{kind:'sheet.setProtectedRanges',sheetId,ranges:[{name:'Unauthorized range',ranges:['A1']}] }),/工作表受保护/u);
    assert.equal((await cell(id,'B5')).rawValue,'14');
    await setCell(id,'B5',33);
    await setCell(id,'C7',17);
    assert.equal((await cell(id,'D9')).rawValue,'115');
    await call('document.save',{id});
    const xml=readOoxmlArchive(readFileSync(input));
    for (const part of library) assert.deepEqual(xml.get(part),original.get(part));
    assert.match(Buffer.from(xml.get('xl/workbook.xml')).toString(),/workbookProtection lockStructure="1"/u);
    assert.match(Buffer.from(xml.get('xl/worksheets/sheet1.xml')).toString(),/sheetProtection sheet="1"/u);
    assert.match(Buffer.from(xml.get('xl/worksheets/sheet1.xml')).toString(),/protectedRange sqref="B5:B6 C7" name="Gauge recording range"/u);
    await call('document.discard',{id});
    const reopened=await open(filename);
    assert.equal((await cell(reopened,'A1')).value,'CANAL INTAKE INSPECTION');
    assert.equal((await cell(reopened,'B5')).rawValue,'33');
    assert.equal((await cell(reopened,'D9')).rawValue,'115');
    assert.deepEqual((await packet(reopened,'resources')).rows,resources);
    const protection=(await packet(reopened)).protection;
    assert.deepEqual([protection.structure,protection.sheets[0].sheet,protection.sheets[0].ranges[0].ranges],[true,true,ranges]);
    mkdirSync(output,{recursive:true});
    copyFileSync(input,join(output,'xlsx-53-native-protection-reopened.xlsm'));
    await call('document.mode',{id:reopened,edit:true});
    await cmd(reopened,{kind:'sheet.setProtection',sheetId,protection:null});
    await cmd(reopened,{kind:'workbook.setSecurity',lockStructure:false});
    await setCell(reopened,'A1','Title editable after unprotect');
    const legacy=await open(priorFile);
    const authored=(await workbench(legacy)).sheets[0];
    await call('document.mode',{id:legacy,edit:true});
    await assert.rejects(()=>cmd(legacy,{kind:'workbook.setSecurity',lockStructure:false}),/工作簿结构由密码验证保护/u);
    await assert.rejects(()=>cmd(legacy,{kind:'sheet.setProtection',sheetId:authored.id,protection:null}),/请先解除现有工作表保护/u);
  });
});
