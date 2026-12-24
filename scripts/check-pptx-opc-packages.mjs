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
// Audit closed packages from native suites of the same signed build. The
// individual suites already exercised the editor, so this step is read-only.
import assert from 'node:assert/strict';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { decks } from './pptx-checks/support/deck.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';

assert.equal(process.argv.length,8,
  'Pass the catalog, OPC schema ZIP and suite folders for pack-iri, custom-xml-spellings, package-thumbnails and regression-parents');
const [catalog,annex,iri,spellings,thumbnails,parents]=process.argv.slice(2).map(path=>resolve(path));
const { read, output, build }=decks('opc-packages');
const receipt=(folder,name)=>JSON.parse(readFileSync(join(folder,name+'.json')));
function run(folder,report) {
  if(existsSync(join(folder,report+'.json'))) return folder;
  const found=readdirSync(folder).filter(name=>name.startsWith('run-')&&existsSync(join(folder,name,report+'.json')));
  assert.equal(found.length,1,'Pass one unambiguous run for '+report);
  return join(folder,found[0]);
}
const preview=run(thumbnails,'thumbnails');
const regression=run(parents,'parents');
assert.equal(receipt(iri,'pack-iri-trace').tree,build);
for(const family of ['strict','transitional']) assert.equal(receipt(spellings,family+'-custom-xml').build,build);
assert.equal(receipt(preview,'thumbnails').build,build);
assert.equal(receipt(regression,'parents').build,build);
for(const folder of [iri,spellings,thumbnails,parents]) {
  const root=existsSync(join(folder,'input-hashes.json'))?folder:resolve(folder,'..');
  const originals=Object.entries(receipt(root,'input-hashes'));
  assert.ok(originals.length);
  for(const [file,hash] of originals) assert.equal(sha256(read(file)),hash,file);
}
verifyParts('opc-packages',[output,catalog,annex,iri,spellings,preview,regression]);
