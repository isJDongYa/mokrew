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
import { test } from 'node:test';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8 as text, unzipSync } from 'fflate';
import { createXlsxDocumentSession as open, xlsxReference } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';

const styleLinks = 'xl/charts/_rels/chart1.xml.rels';
const stylePrefix = year => 'http://schemas.microsoft.com/office/' + year + '/relationships/';
const hash = data => createHash('sha256').update(data).digest('hex');
const { output } = documentCheck('xlsx', 'chart-styles');

test('Chart edits preserve 2011 style and color relationships in both compile modes', () => {
  const file = xlsxReference('chart-styles', 'linked.xlsx');
  const source = readFileSync(file);
  const parts = unzipSync(source);
  const b=open(file,source);
  try{
    const find=doc=>[...doc.ast().worksheets.values()].flatMap(s=>s.drawings.map(d=>({s,d}))).find(({d})=>d.chartPartPath==='xl/charts/chart1.xml');
    const {s,d}=find(b);
    const links=[styleLinks,d.chart.chartStyle.part,d.chart.colorStyle.part];
    assert.equal(d.chart.builtInStyle,2);
    assert.deepEqual(d.chart.styleChoice,{choice:102,fallback:2,selected:'choice'});
    const verify=doc=>{
      const {d:obj}=find(doc);
      const {chartStyle:a,colorStyle:c}=obj.chart;
      assert.equal(a.relationshipType,stylePrefix(2011)+'chartStyle');
      assert.equal(c.relationshipType,stylePrefix(2011)+'chartColorStyle');
      assert.deepEqual([a.id,c.id,a.relationshipId,c.relationshipId],[10002,10,'rId1','rId2']);
      assert.deepEqual(c.colors.map(x=>x.value),[1,2,3,4,5,6].map(i=>'accent'+i));
      assert.equal(obj.alt,'Replay');
      assert.equal(obj.chart.builtInStyle,38);
      assert.deepEqual(obj.chart.styleChoice,{choice:138,fallback:38,selected:'choice'});
      assert.equal(obj.id,d.id);
    };
    b.apply({kind:'sheet.setDrawingAlternativeText',sheetId:s.id,drawingId:d.id,alt:'Replay'});
    b.apply({kind:'sheet.setChartElements',sheetId:s.id,drawingId:d.id,builtInStyle:38});
    verify(b);
    assert.ok(b.undo());
    assert.equal(find(b).d.chart.builtInStyle,2);
    assert.ok(b.redo());
    verify(b);
    for(const mode of ['incremental','full']){
      const {bytes:result,report}=b.compile({mode});
      if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
      writeFileSync(join(output, mode+'.xlsx'), result);
      const after=unzipSync(result);
      const values=[...text(after[d.chartPartPath]).matchAll(/:style val="(\d+)"/gu)].map(m=>m[1]);
      assert.deepEqual(values,['138','38']);
      // The full compiler normalizes CRLF in the XML declaration to LF.
      const digest=part=>mode==='incremental'?hash(part):hash(text(part).replaceAll('\r\n','\n'));
      for(const path of links)assert.equal(digest(after[path]),digest(parts[path]),file+' '+mode+' '+path);
      const reopened=open(file,result);
      try{verify(reopened)}finally{reopened.close()}
    }
  } finally {
    b.close();
  }
});
