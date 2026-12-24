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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {tool,owner,page} from './check-pdf-core-metrics-desktop.mjs';
const file='pdf-ui-overlap-routing-20261210.pdf';
export const pdfCorePagesFixtures=[file];
export async function checkPdfCorePagesDesktop(ctx) {
  const {openOffice,resize,activeDocument,valueOf,hit,until,shot,host,project,saveDocument,reopenSavedOffice,
    savedChecklistSamples,waitForForm}=ctx;
  const source=join(project,file),original=readFileSync(source),data=[];
  await resize(1620,1024);
  await owner(ctx);
  await openOffice(file,page(1));
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  async function check(scaled) {
    const read=async scope=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{page:1,scope}})).content.items;
    const line=(await read('text')).find(i=>i.text==='Same place');
    const objects=(await read('annotations')).map(r=>r.annotation);
    const field=(await read('fields')).find(f=>f.name==='overlap');
    const rect=scaled?[68,175.75,191.75,199.75]:[64,213,229,245];
    assert.deepEqual([line.x,line.y],scaled?[76.25,185.5]:[75,226]);
    assert.deepEqual(objects.map(a=>a.subtype).sort(),['Link','Square','Widget']);
    for(const item of objects) assert.deepEqual(item.rect,rect);
    assert.deepEqual(field.widgets[0].rect,rect);
    assert.equal(field.value,'Original');
    data.push({scaled,rect,x:line.x,y:line.y,field:field.value});
  }
  await check(false);
  await hit('open page editing','button.document-mode[aria-label="编辑"]');
  await hit('page organization','.document-ribbon [role=tab][aria-label="页面"]');
  await hit('scale and move actual native page content','.document-ribbon button[aria-label="缩放与平移内容"]');
  for(const [label,value] of [['正文、批注和表单等比缩放（%）','75'],['缩放后向右平移（页面单位）','20'],['缩放后向上平移（页面单位）','16']])
    await valueOf('.form-popover input[aria-label="'+label+'"]',value);
  await hit('submit geometry change','.form-popover button[type=submit]');
  await waitForForm();
  const wait=cursor=>until(async()=>(await status()).cursor===cursor,'publish page geometry at cursor '+cursor);
  await wait(1);
  await check(true);
  await shot('native-page-transform');
  await hit('undo geometry','.office-quick-actions button[aria-label="撤销"]:enabled');
  await wait(0);
  await check(false);
  await hit('redo geometry','.office-quick-actions button[aria-label="重做"]:enabled');
  await wait(1);
  await check(true);
  assert.deepEqual(readFileSync(source),original);
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  await check(true);
  if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'transformed.pdf'));
  const native=JSON.parse(execFileSync('python3',['-c',`
import pymupdf as m,json,sys
f=m.open(sys.argv[1])
p=f[0]
link=p.get_links()[0]['from']
widget=next(p.widgets()).rect
text=p.search_for('Same place')[0]
assert link==widget and link.x0<=text.x0<=text.x1<=link.x1
assert abs(text.x0-76.25)<.02 and abs(link.y1-204.25)<.02
print(json.dumps([list(link),list(text),list(widget)]))
`,source],{encoding:'utf8'}));
  writeFileSync(join(savedChecklistSamples??project,'transform.json'),JSON.stringify({data,native}));
  console.log('PDF-K-144 verified actual page geometry, link, field and annotation before and after saving with MuPDF');
}
