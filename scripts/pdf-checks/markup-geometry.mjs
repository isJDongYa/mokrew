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
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { buildId, installed } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, parse, read, sample, sha, verifier } from './support/runtime.mjs';

const {pdfTextMarkupQuad,pdfInsertionGap}=await installed('growth.document.pdf/dist/ui/pdf-text-markup.js');
const control='pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf';

test('Explicit descriptor expands the annotation independently of selection and insertion bounds',()=>{
  const [item]=read(parse(sample(control)),{scope:'text',page:1}).items;
  assert.deepEqual([item.x,item.y,item.height,item.width],[35,364,22,44]);
  assert.deepEqual(item.markupBounds,[1042,-265]);
  const selection=pdfTextMarkupQuad(item,0,item.text.length);
  const annotation=pdfTextMarkupQuad(item,0,item.text.length,'annotation');
  assert.equal(selection[0].y,364+.8*22);
  assert.equal(selection[2].y,364-.2*22);
  assert.equal(annotation[0].y,364+1.042*22);
  assert.equal(annotation[2].y,364-.265*22);
  const gap=pdfInsertionGap(item,{x:57,y:364});
  assert.equal(gap.height,22);
  assert.equal(gap.x,57);
  assert.equal(gap.y,364);
});

test('Check linked and rotated highlights, popup ownership, renderings and mode routing',()=>{
  const routing=desktopOutputs('pdfModeRouting');
  const highlights=['linkedHighlight','rotatedHighlight'].map(desktopOutputs);
  for(const area of highlights){
    const {name,original}=JSON.parse(readFileSync(join(area,'geometry.json')));
    assert.equal(sha(sample(name)),original);
  }
  sample('pdf-ui-overlap-routing-20261210.pdf');
  sample(control);
  const script=fileURLToPath(new URL('./support/markup-files.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,out,buildId(),routing,...highlights,join(fixtures,control)],{stdio:'inherit',timeout:90000});
});
