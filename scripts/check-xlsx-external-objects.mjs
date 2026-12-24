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
import { installed } from './document-check.mjs';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';
const { createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const [library,out,mode='check']=process.argv.slice(2);
const name='xlsx-91-drawing-sources.xlsx';
const path=join(out,'External-对象往返.xlsx'),base=join(out,'Mokrew-对象输入.xlsx');
const set=value=>({kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'M1',value});
const digest=buf=>createHash('sha256').update(buf).digest('hex');
function describe(s){
  const a=s.ast();
  return {
    marker:a.worksheets.get('workbook:sheet:1').cells.find(c=>c.reference==='M1')?.content.value,
    sheets:[...a.worksheets.values()].map(m=>({name:m.name,sparklines:m.sparklines.map(sp=>sp.dataFormula),
      objects:m.drawings.map(d=>({kind:d.kind,name:d.name,anchor:d.anchor,source:d.anchorSource?.editAs,
        chart:d.chart?.plots.flatMap(plot=>plot.series.map(row=>[row.categoryFormula,row.valueFormula,row.values])),
        resource:d.resourcePartPath && digest(s.readPart(d.resourcePartPath)),crop:d.crop}))})),
    parts:a.source.parts.map(p=>p.path)
  };
}
if(mode==='prepare'){
  const s=open(name,readFileSync(join(library,name)));
  s.apply(set(9));
  const bytes=s.serialize();
  writeFileSync(base,bytes,{flag:'wx'});writeFileSync(path,bytes,{flag:'wx'});
  console.log('M1',describe(s).marker);
} else {
  const original=describe(open(name,readFileSync(base)));
  const external=open(name,readFileSync(path)),returned=describe(external);
  assert.equal(original.marker,9);
  assert.equal(returned.marker,17);
  external.apply(set(19));
  const reopened=describe(open(name,external.serialize()));
  assert.equal(reopened.marker,19);
  assert.deepEqual(reopened.sheets,returned.sheets);
  const removed=original.parts.filter(k=>!returned.parts.includes(k));
  const added=returned.parts.filter(k=>!original.parts.includes(k));
  const report={original,returned,reopened,removed,added};
  writeFileSync(join(out,'对象往返.json'),JSON.stringify(report,null,2)+'\n');
  for(const row of [original,returned,reopened])
    console.log(row.marker,row.sheets.map(s=>[s.name,s.sparklines.length,s.objects.map(o=>o.kind)]));
  console.log({removed:removed.length,added:added.length});
}
