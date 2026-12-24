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
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, relative } from 'node:path';
import { spawnSync } from 'node:child_process';
import { buildId, documentCheck } from './document-check.mjs';
import { documentRunEvidence, verifyDocumentRun } from './document-run-evidence.mjs';

// Suites each run in a new process and produce their own input manifest.
export function runInstalledSuites(format, idPattern) {
  const scripts = join('scripts', format + '-checks');
  const available = readdirSync(scripts).filter(file => file.endsWith('.mjs')).map(file => file.slice(0, -4)).sort();
  const names = process.argv.length > 2 ? process.argv.slice(2) : available;
  if (!names.length || names.length !== new Set(names).size || names.some(name => !available.includes(name))) {
    throw new Error('Choose distinct ' + format.toUpperCase() + ' suites from ' + available.join(', '));
  }
  const { fixtures, output } = documentCheck(format, 'core');
  const folder = mkdtempSync(join(output, 'run-'));
  console.log(folder);
  const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
  const build = buildId(), problems = [], records = [];
  const inputs = new Map();
  for (const name of names) {
    const script = join(scripts, name + '.mjs');
    const scriptHash = hash(script);
    const directory = format + '-' + name;
    const area = join(folder, directory);
    mkdirSync(area);
    const run = spawnSync(process.execPath, [script], {
      env: { ...process.env, MOKREW_CHECKLIST_SAVED:folder, NO_COLOR:'1' },
      encoding:'utf8', maxBuffer:16 * 1024 * 1024,
    });
    const log = [run.stdout, run.stderr, run.error?.message].filter(Boolean).join('\n');
    writeFileSync(join(area, 'run.log'), log);
    const code = run.status ?? 1;
    const incomplete = /^ℹ (?:skipped|todo|cancelled|fail) [1-9]/mu.test(log);
    if (code || incomplete) problems.push({ name, code, signal:run.signal, incomplete });
    records.push({ name, script, scriptHash, directory, code });
    const files = readdirSync(area);
    if (files.includes('input-hashes.json')) {
      const manifest = JSON.parse(readFileSync(join(area, 'input-hashes.json'), 'utf8'));
      for (const [file, digest] of Object.entries(manifest)) {
        if (inputs.has(file) && inputs.get(file) !== digest) problems.push({ name, changed:file });
        inputs.set(file, digest);
      }
    }
    console.log(name, code, incomplete ? 'incomplete' : '');
  }
  for (const [file, digest] of inputs) {
    if (hash(join(fixtures, file)) !== digest) problems.push({ changed:file });
  }
  if (buildId() !== build) problems.push({ changed:'build' });
  const outputs = readdirSync(folder, {recursive:true, withFileTypes:true}).filter(item => item.isFile())
    .map(item => join(item.parentPath, item.name)).sort().map(path => [relative(folder, path), hash(path)]);
  writeFileSync(join(folder, 'outputs.json'), JSON.stringify(Object.fromEntries(outputs), null, 2) + '\n');
  documentRunEvidence(folder, { build, scripts:records, problems, idPattern });
  if (problems.length) {
    console.error(problems);
    process.exitCode = 1;
  } else {
    verifyDocumentRun(folder, '--check');
    console.log('Verified', records.length, 'suites,', inputs.size, 'fixtures,', outputs.length, 'outputs');
  }
}
