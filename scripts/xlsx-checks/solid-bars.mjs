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
import assert from 'node:assert/strict';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'solid-bars');
const sheet='workbook:sheet:1',kind='sheet.setConditionalFormattingRule';
const rules=s=>s.ast().worksheets.get(sheet).conditionalFormattingRules;
const apply=(range,gradient)=>({kind,sheetId:sheet,type:'dataBar',ranges:[range],stopIfTrue:false,priority:1,formulas:[],
  visual:{kind:'dataBar',gradient,thresholds:[{type:'min'},{type:'max'}],color:{kind:'rgb',rgb:'FF368DC0'}}});
test('U-C50 independent gradient and solid data bars survive AST edits, history and compilation',()=>{
  const s=blank();
  s.apply({kind:'document.batch',commands:[1,2,3,4,5,6].map(value=>({kind:'sheet.setCell',sheet,cell:'A'+value,value}))});
  s.apply(apply('A1:A3',false));
  const key=rules(s)[0].linkedDataBarId;
  assert.ok(key);assert.equal(rules(s)[0].visual.gradient,false);
  s.apply(apply('A4:A6',true));
  const verify=doc=>{
    const bars=rules(doc);
    assert.equal(bars.length,2);
    assert.equal(bars.find(r=>r.ranges[0]==='A1:A3').linkedDataBarId,key);
    assert.equal(bars.find(r=>r.ranges[0]==='A1:A3').visual.gradient,false);
    assert.equal(bars.find(r=>r.ranges[0]==='A4:A6').linkedDataBarId,undefined);
    const rows=doc.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:6,columnStart:1,columnCount:1}).rows;
    for(const row of rows){
      const cell=row.cells[0],visual=cell.conditionalFormatting.visuals[0];
      assert.equal(visual.gradient===false,cell.row<=3);
    }
  };
  verify(s);
  const saved=s.serialize(),xml=Buffer.from(unzipSync(saved)['xl/worksheets/sheet1.xml']).toString();
  writeFileSync(join(checkFiles.output,'bars.xlsx'),saved);
  assert.match(xml,/gradient="0"/u);
  assert.ok(xml.includes(key));
  const reopened=open('bars.xlsx',saved);verify(reopened);
  const solid=rules(reopened).find(r=>r.linkedDataBarId);
  assert.throws(()=>reopened.apply({...apply('A1:A3','bad'),ruleId:solid.id}));
  reopened.apply({...apply('A1:A3',true),ruleId:solid.id});
  assert.ok(!rules(reopened).some(r=>r.visual.gradient===false));
  reopened.undo();verify(reopened);reopened.redo();
  const after=open('bars.xlsx',reopened.serialize());
  assert.ok(!rules(after).some(r=>r.visual.gradient===false));
  after.apply({kind:'sheet.deleteConditionalFormattingRule',sheetId:sheet,ruleId:solid.id});
  assert.ok(!Buffer.from(unzipSync(after.serialize())['xl/worksheets/sheet1.xml']).toString().includes(key));
});
