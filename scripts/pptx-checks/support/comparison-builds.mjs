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
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { installed, tree } from '../../document-check.mjs';
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { decks } from './deck.mjs';

export function comparisonBuilds(name) {
  assert.ok(process.env.MOKREW_PPTX_BASELINE, 'Set MOKREW_PPTX_BASELINE to an independent installed tree');
  const baseline = resolve(process.env.MOKREW_PPTX_BASELINE);
  const { read, output, build } = decks(name);
  const previous = readFileSync(join(baseline,'tree-lock.sha256'),'utf8').trim();
  assert.match(previous,/^[a-f0-9]{64}$/u);
  assert.notEqual(previous,build,'The two tree locks must differ');
  const builds = [previous,build];
  const modules = {};
  function load(root,file) {
    const from = dir => join(dir,'node_modules/@mokrew',file);
    if (!Object.hasOwn(modules,file)) {
      modules[file] = [baseline,tree].map(dir => sha256(readFileSync(from(dir))));
      writeFileSync(join(output,'builds.json'), JSON.stringify({ builds, modules },null,2));
    }
    if (root === tree) return installed(file);
    assert.equal(root,baseline);
    return import(pathToFileURL(from(root)));
  }
  const runtime = (root,file) => load(root,'growth.document.pptx/dist/engine/pptxRuntime/'+file+'.js');
  return { baseline, candidate:tree, builds, load, runtime, output, read };
}

export const chartSamples = {
  P078:'pptx-31-native-chart-workbooks-and-series-ranges.pptx',
  P138:'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx',
};
