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
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';

export const sha=data=>createHash('sha256').update(data).digest('hex');
const samples={
  scan:['pdf-20-scanned-registration-and-ocr.pdf','4529a541b01fad73e82a8b1c244c436fc04240f953c9ad459515cd82d0a794ee'],
  tables:['pdf-84-tagged-and-ruled-table-conversion.pdf','5d1a1c6c067dbd958b1eed43aab75786e4917e069fcc7687a0cb17e92d46e12d'],
  text:['pdf-88-tagged-and-inferred-word-conversion.pdf','b6a725540b812e148cc23bf7279f95d6c4621bf2080cbd64c284f9db6e776c0e'],
};
export function pdfSample(key,root){
  const [name,expected]=samples[key];
  const data=readFileSync(join(root,'__echoink_document_fixtures__','pdf',name));
  assert.equal(sha(data),expected);
  return data;
}
export const clean=text=>text.normalize('NFKC').replace(/[\s\u200b-\u200f\u202a-\u202e]/gu,'');
const matrix=[
  ['记录编号','站点','测量值','处理说明'],
  ['NB-001','北岸','21.00','设备交接'],
  ['NB-002','联合巡检','21.13','数据核对'],
  ['NB-003','','21.26','巡检路线'],
  ['NB-004','北岸','同批数据联合复核',''],
  ['NB-005','浮标','21.52','结案归档'],
  ['NB-006','外湾','21.65','设备交接'],
  ['NB-007','北岸','21.78','数据核对'],
  ['NB-008','浮标','21.91','巡检路线'],
];
export function verifyFlow(word){
  const {blocks}=word;
  const tables=blocks.filter(b=>b.type==='table'),images=blocks.filter(b=>b.type==='image');
  const body=blocks.filter(b=>b.type==='paragraph').map(b=>b.text);
  assert.equal(tables.length,1);
  assert.equal(images.length,1);
  assert.ok(Math.abs(images[0].width-435.75)<1 && Math.abs(images[0].height-180)<1);
  assert.ok(!body.some(t=>/NB-00|同批数据联合复核|^记录编号$|北湾观测站运行手册/u.test(t)));
  assert.ok(body.some(t=>clean(t).includes('原始记录。整点汇报使用当地时间')));
  assert.equal(body.filter(t=>t==='数据核对').length,1);
  assert.equal(body.filter(t=>t==='巡检路线').length,1);
  const table=tables[0].rows.map(row=>row.cells.map(cell=>cell.blocks.map(p=>p.text).join('')));
  assert.deepEqual(table,matrix);
  return {table,paragraphs:body.length,bodyHash:sha(JSON.stringify(body)),images:images.map(({width,height,resourceId})=>({width,height,resourceId}))};
}
