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
// node scripts/document-run-evidence.mjs <run> --check
// node scripts/document-run-evidence.mjs <run> DOCX-K-004
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const indexFile = 'evidence.json';

export function documentRunEvidence(folder, {build, scripts, problems, idPattern}) {
  const items = new Map(), suites = {};
  for (const { name, script, scriptHash, directory, code } of scripts) {
    const log = join(directory, 'run.log');
    const bytes = readFileSync(join(folder,log));
    if (Object.hasOwn(suites,name)) throw new Error('Duplicate test record '+name);
    suites[name] = {script,scriptHash,log,logHash:hash(bytes),code};
    for (const line of bytes.toString('utf8').split('\n')) {
      if (!/^✔ /u.test(line)) continue;
      for (const match of line.matchAll(idPattern)) {
        for (const number of match[2].split('/')) {
          const key = match[1]+number;
          if (!items.has(key)) items.set(key,[]);
          items.get(key).push({name,assertion:line});
        }
      }
    }
  }
  const index = {build,problems,suites,items:Object.fromEntries([...items].sort())};
  writeFileSync(join(folder,indexFile),JSON.stringify(index,null,2)+'\n');
  return index;
}

export function verifyDocumentRun(folder, id) {
  const index = JSON.parse(readFileSync(join(folder,indexFile),'utf8'));
  const {build,items,suites,problems} = index;
  if (!build || problems.length || !Object.keys(suites).length) throw new Error('Incomplete document run');
  const evidence = id === '--check' ? Object.values(items).flat() : items[id];
  if (!Array.isArray(evidence) || (id !== '--check' && !evidence.length)) throw new Error('No assertion for '+id);
  const logs = new Map();
  const selected = id === '--check' ? Object.keys(suites) : new Set(evidence.map(item=>item.name));
  for (const name of selected) {
    const suite = suites[name];
    if (!suite || suite.code !== 0) throw new Error('Unverified suite '+name);
    const data = readFileSync(join(folder,suite.log));
    if (hash(data) !== suite.logHash) throw new Error('Test log changed '+name);
    if (hash(readFileSync(suite.script)) !== suite.scriptHash) throw new Error('Test source changed '+name);
    logs.set(name,new Set(data.toString('utf8').split('\n')));
  }
  for (const {name,assertion} of evidence) {
    if (!logs.get(name)?.has(assertion)) throw new Error('Missing assertion '+name);
  }
  return id === '--check' ? {build,suites:logs.size,ids:Object.keys(items).length} : {build,id,evidence};
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  console.log(JSON.stringify(verifyDocumentRun(resolve(process.argv[2]),process.argv[3]),null,2));
}
