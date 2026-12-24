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
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { decks } from './deck.mjs';

export function designSamples(suite) {
  assert.ok(process.argv[2], 'Pass the directory containing the presentation coverage TSVs');
  const design = resolve(process.argv[2]);
  const samples = decks(suite);
  const inputs = { build:samples.build, tables:{} };
  function table(file) {
    const raw = readFileSync(join(design,file));
    const [header,...lines] = raw.toString('utf8').trimEnd().split(/\r?\n/u);
    const fields = header.split('\t');
    assert.equal(new Set(fields).size,fields.length,file);
    const sha = sha256(raw);
    inputs.tables[file] = { rows:lines.length, sha256:sha };
    writeFileSync(join(samples.output,'catalogs.json'), JSON.stringify(inputs,null,2));
    return lines.map(line => {
      const values = line.split('\t');
      return Object.fromEntries(fields.map((field,i) => [field,values[i] ?? '']));
    });
  }
  return { ...samples, table, inputs };
}
