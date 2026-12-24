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
import { buildId, installed } from '../document-check.mjs';
// IS-01, AU-02. Verify the translated content in isolation. This checks
// the generated DOM, not the Electron dialog layout or pointer gestures.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {DOMImplementation} from '@xmldom/xmldom';
const { appendWordSchemaNotes, schemaIssueLabel } = await installed('document/dist/ui/word-schema-notes.js');

const path=resolve(process.argv[2]);
const {rows}=JSON.parse(readFileSync(join(path,'ecma.json')));
const doc=new DOMImplementation().createDocument(null,'section',null);
globalThis.document={createElement(tag){
  const node=doc.createElement(tag);
  node.append=child=>node.appendChild(child);
  return node;
}};
const records=[];
for(const row of rows){
  if(row.refused)continue;
  const strict=row.family==='strict';
  const changes=row.original.versionDifferences;
  for(const language of ['zh','en']){
    const local=labels=>labels[Number(language==='en')];
    const body=document.createElement('div');
    appendWordSchemaNotes(body,{edition:'ECMA-376:2016',strictDefaultsAdjusted:strict,versionDifferences:changes},local);
    const text=body.textContent;
    assert.equal(text.includes('Strict'),strict);
    assert.equal(text.includes('ISO/IEC 29500:2026'),changes.length>0);
    if(strict)assert.match(text,/off.*false.*(保持不变|are unchanged)/u);
    if(!changes.length)continue;
    const yes=changes[0].iso2026==='accepted';
    assert.match(text,/未对整份文档执行|has not been fully validated/u);
    assert.ok(text.includes(local(yes?['2016 不接受，2026 接受','Rejected in 2016, accepted in 2026']:
      ['2016 接受，2026 不接受','Accepted in 2016, rejected in 2026'])));
    const categories=row.original.issues.map(([category])=>schemaIssueLabel({category},local));
    if(yes)assert.ok(categories.length&&categories.every(entry=>entry!=='XML'));
    records.push({name:row.name,language,text,categories});
  }
}
assert.equal(records.length,12);
writeFileSync(join(path,'labels.json'),JSON.stringify({tree:buildId(),records},null,2)+'\n');
console.log('Checked 212 DOM fragments, 12 version-specific notices.');
