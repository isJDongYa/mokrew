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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { zipSync, unzipSync } from 'fflate';

export const width = 560, height = 690;
export const controls = { 'ui/sheet-compress-copy': 'sheetCompressCopy' };

export function mount({ sheetCompressCopy }) {
  // Render a repeatable, non-trivial PNG instead of keeping a workstation-specific workbook.
  window.largePicture = () => {
    const canvas = document.createElement('canvas');
    canvas.width = 2176;
    canvas.height = 1496;
    const ctx = canvas.getContext('2d');
    const pixels = ctx.createImageData(canvas.width, canvas.height);
    let state = 145;
    for (let i = 0; i < pixels.data.length; i += 4) {
      state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
      pixels.data[i] = state >>> 24;
      pixels.data[i + 1] = (i / 4) % canvas.width;
      pixels.data[i + 2] = Math.floor(i / (canvas.width * 4));
      pixels.data[i + 3] = 255;
    }
    ctx.putImageData(pixels, 0, 0);
    return canvas.toDataURL('image/png').split(',')[1];
  };
  const read=req=>new Promise(resolve=>{window.req=req;window.reply=v=>{window.req=null;resolve(v)}});
  window.launch=()=>sheetCompressCopy({ label: pair => pair[0] }, read).run();
  window.statusLine=()=>document.querySelector('[role=status]')?.textContent;
  window.control=name=>document.querySelector('[aria-label="'+name+'"]');
  window.setMethod=key=>{const c=control('压缩方式');c.value=key;c.dispatchEvent(new Event('input'))};
  URL.createObjectURL=blob=>{window.file=blob;return 'blob:fixture'};
  HTMLAnchorElement.prototype.click=function(){window.output=this.download};
}

export async function check({ open, blank, run, evidence }) {
  const fixtures = join(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__', 'xlsx');
  const fixture = name => readFileSync(join(fixtures, name));
  const file = 'Picture.xlsx', view = 'sheet-compressed-copy', options = { preview: false };
  const sheet = 'workbook:sheet:1';
  const origin = blank(file, options);
  let source;
  try {
    origin.apply({ kind: 'sheet.setCell', sheet, cell: 'A18', value: 3 });
    origin.apply({ kind: 'sheet.setCell', sheet, cell: 'C18', formula: { kind: 'normal', text: 'A18*2' }, value: 6 });
    origin.apply({ kind: 'sheet.addImage', sheetId: sheet, name: 'Gradient', mimeType: 'image/png',
      anchor: { kind: 'oneCell', from: { row: 1, column: 2 }, width: 435, height: 299 },
      dataBase64: await run('largePicture()') });
    source = Buffer.from(origin.serialize());
  } finally { origin.close() }
  if (evidence) writeFileSync(join(evidence, file), source);
  const imgs=fixture('xlsx-97-native-worksheet-images.xlsx');
  for(const s of [open('signed.xlsx',fixture('xlsx-37-signed-intake-custody.xlsx'),options),
    open(file,imgs,{...options,encryptedSource:true})]){
    assert.throws(()=>s.readWorkbookView({view}),/加密或签名/);s.close();
  }
  const seed=zipSync(unzipSync(imgs),{level:0});
  const plain=open(file,seed,options);
  plain.serialize();
  const receipt=plain.outputReceipt();
  const result=plain.readWorkbookView({view,export:true});
  assert.ok(result.compressedSize<seed.length);
  const zipped=Buffer.from(result.base64,'base64');
  assert.deepEqual(unzipSync(zipped),unzipSync(seed));
  assert.deepEqual(plain.outputReceipt(),receipt);
  plain.acceptSaved(receipt);
  const again=open(file,zipped,options);
  assert.equal(again.readWorkbookView({view,export:true}).base64,undefined);
  again.close();plain.close();
  const s=open(file,source,options);
  const info=s.readWorkbookView({view,inspect:true});
  const [item]=info.pictures;
  assert.ok(item.size>200000);
  const original=s.ast().worksheets.get(item.sheetId).drawings[0];
  assert.throws(()=>s.readWorkbookView({view,expected:info.expected,replacements:[{...item,drawingId:'bad'}]}));
  try {
    const pump=async(exp,until)=>{
      await run(exp);
      for(let i=0;i<300;i++){
        const req=await run('window.req');
        if(req){
          const reply=s.readWorkbookView(req);
          await run('reply('+JSON.stringify(reply)+')');
        }
        if(await run(until))return;
        await new Promise(r=>setTimeout(r,10));
      }
      throw Error('Timed out '+await run('statusLine()'));
    };
    const ready="!control('另存为副本').disabled";
    await pump('launch()',ready);
    const estimate=await run('statusLine()');
    await pump("setMethod('custom')",ready);
    await pump("control('目标体积 KB').value='1';setMethod('size')","statusLine().includes('无法达到目标体积')");
    assert.equal(await run(ready),false);
    await pump("setMethod('quality')",ready);
    await pump("control('另存为副本').click()","!!window.output");
    assert.equal(await run('output'),'Picture（已压缩）.xlsx');
    const bytes=Buffer.from(await run('file.arrayBuffer()'));
    assert.ok(bytes.length<source.length);
    assert.ok(estimate.includes((bytes.length/1024).toFixed(2)));
    const after=open(file,bytes,options);
    const demo=after.ast().worksheets.get('workbook:sheet:1');
    const formula=demo.cells.find(c=>c.reference==='C18');
    assert.equal(formula.formula.text,'A18*2');assert.equal(formula.content.value,6);
    const [drawing]=after.ast().worksheets.get(item.sheetId).drawings;
    assert.equal(drawing.resourceDiagnostic,undefined);
    assert.deepEqual(drawing.anchor,original.anchor);
    const media=Buffer.from(unzipSync(bytes)[drawing.resourcePartPath]);
    const pixels=[media.readUInt32BE(16),media.readUInt32BE(20)];
    assert.deepEqual(pixels,[1088,748]);
    after.close();
    assert.deepEqual(Buffer.from(s.serialize()),source);
    s.apply({kind:'sheet.setCell',sheet,cell:'Z20',value:19});
    assert.throws(()=>s.readWorkbookView({view,expected:info.expected}),{code:'XLSX_STALE_REVISION'});
    assert.equal(s.undo(),true);
    console.log('V103',source.length,bytes.length,pixels,formula.formula.text,formula.content.value,estimate);
    if (evidence) writeFileSync(join(evidence, await run('output')), bytes);
  } finally { s.close() }
}
