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
import { readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

// Files consuming another suite's output, a desktop receipt or a separate
// standards catalog cannot be invoked with the ordinary fixture arguments.
const prerequisites = new Map([
  ['border-surfaces', 'iso'],
  ['drawing-editions', 'iso'],
  ['extension-corpus', 'source manifest'],
  ['extension-editions', 'iso'],
  ['extension-images', 'iso'],
  ['extension-text', 'iso'],
  ['image-text', 'local Vision OCR'],
  ['linked-settings', 'source manifest'],
  ['pdf-conversion', 'printed PDF sample'],
  ['preset-annex', 'ISO attachment and desktop placements'],
  ['required-hosts', 'iso'],
  ['semantic-constraints', 'iso'],
  ['simple-domains', 'iso'],
  ['cache-handover', 'wordProfile'], ['note-revision', 'noteRevision'], ['story-revisions', 'storyRevisions'],
  ['cell-declarations', 'table-look'], ['table-bands', 'table-look'], ['table-metrics', 'table-look'],
  ['table-members', 'table-look'], ['edition-labels', 'schema-editions'],
  ['edition-iso', 'iso'], ['edition-strict', 'iso'], ['font-iso', 'iso'], ['math-iso', 'iso'],
  ['numbering-iso', 'iso'], ['revision-iso', 'iso'], ['wml-matrix', 'iso'], ['vml-matrix', 'iso'],
]);
const fixtures = new Set(['compile-inputs','chart-user-shapes','wml-part-edits','wml-cases','vml-cases','fixture']);
const filenames = dir => readdirSync(fileURLToPath(new URL(dir, import.meta.url))).sort();
export function docxSuites() {
  const entries = new Map();
  function add(name, script) {
    if (entries.has(name)) throw new Error('Duplicate DOCX suite ' + name);
    entries.set(name, script);
  }
  for (const file of filenames('./')) {
    const match = /^check-docx-(.+)\.mjs$/u.exec(file);
    if (match && !fixtures.has(match[1]) && !match[1].endsWith('-desktop') && match[1] !== 'iso-catalog') add(match[1], 'scripts/'+file);
  }
  for (const folder of ['', 'parts/', 'drawing/']) {
    for (const file of filenames('docx-checks/' + folder)) {
      if (!file.endsWith('.mjs')) continue;
      const name = file.slice(0,-4);
      if (fixtures.has(name) || prerequisites.has(name)) continue;
      if (folder === 'drawing/' && (name.endsWith('-cases') || name === 'chart-objects')) continue;
      add(name, 'scripts/docx-checks/'+folder+file);
    }
  }
  add('docx-layers', 'tests/docx-layers.test.mjs');
  add('docx-local', 'tests/docx-local.test.mjs');
  add('cross-suite', 'scripts/check-document-checklists.mjs');
  return entries;
}

export function followups(name, output) {
  return Array.from(prerequisites, ([task, source]) => {
    if (source !== name) return;
    const args = source === 'table-look' ? [output + '/docx-table-look']
      : task === 'cache-handover' ? [output, output + '/cold.json'] : [output];
    return {task, args};
  }).filter(Boolean);
}

export const schemaChecks = [...prerequisites].filter(([,v]) => v === 'iso').map(([k]) => k);

// Node test reporters publish counters. Some assertion scripts instead
// write their checks to a fresh artifact directory without using node:test.
export function docxRunCompleted(output, desktop, artifacts) {
  if (desktop) return output.split(/\r?\n/u).includes('DOCX desktop complete ' + desktop.batch + '.' + desktop.name);
  if (/^(?:(?:ℹ|#) (?:tests|pass) 0|1\.\.0)(?:\s|$)/mu.test(output)) return false;
  return Boolean(output.trim()) || readdirSync(artifacts, { recursive:true, withFileTypes:true }).some(entry => entry.isFile());
}
