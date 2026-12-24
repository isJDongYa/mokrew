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
import { readFileSync } from 'node:fs';

export async function inspectRegularSave({activeDocument,host,hit,until,evaluate,shot},path,image) {
  const id=await activeDocument(),bytes=readFileSync(path);
  const status=()=>host.runtime.dispatch('document.status',{id});
  const before=await status();
  const dialog='.office-review[open]';
  await hit('open workbook file menu','.document-ribbon:not([hidden]) .office-file-menu');
  await hit('check regular save','[role=menuitem][aria-label="兼容性检查"]');
  const check=async()=>{
    await until(()=>evaluate('document.querySelectorAll(".office-review[open] .office-review-results section").length===2'),'both automatic reports');
    assert.equal(await evaluate('document.querySelectorAll(".office-review[open] input, .office-review[open] select").length'),0);
    assert.equal(await evaluate('document.querySelectorAll(".office-review[open] footer button").length'),1);
    const text=await evaluate('document.querySelector(".office-review[open]").innerText');
    assert.ok(text.includes('普通保存 · 修订 '+before.revision+' · '));
    assert.doesNotMatch(text,/副本|批准/);
    return evaluate('Array.from(document.querySelectorAll(".office-review[open] .office-review-results section"),s=>s.innerText)');
  };
  const rows=await check();
  await hit('repeat the read-only check',dialog+' footer button:not(:disabled)');
  assert.deepEqual(await check(),rows);
  await shot(image);
  await hit('close check',dialog+' header button');
  await until(()=>evaluate('!document.querySelector(".office-review[open]")'),'close check');
  const after=await status();
  assert.equal(after.revision,before.revision);
  assert.equal(after.historyNode,before.historyNode);
  assert.deepEqual(readFileSync(path),bytes);
  return rows;
}
