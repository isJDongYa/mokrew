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
import { readFileSync, writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const wasm = process.env.MOKREW_GS_WASM;
const command = process.env.MOKREW_GS;
export const compareInks = Boolean(wasm || command);

// The comparison consumes a saved copy outside the native document engine.
let compiled;
export async function renderProof(file,base,suffix,args) {
  if(wasm) {
    const {default:create}=await import(pathToFileURL(wasm));
    const module = await (compiled ??= WebAssembly.compile(readFileSync(new URL('gs.wasm',pathToFileURL(wasm)))));
    const mod = await create({
      print() {},
      printErr: line => console.error(line),
      instantiateWasm(imports, ready) {
        const instance = new WebAssembly.Instance(module, imports);
        ready(instance, module);
        return instance.exports;
      },
    });
    mod.FS.writeFile('/source.pdf', readFileSync(file));
    assert.equal(mod.callMain([...args,'-sOutputFile=/proof'+suffix,'/source.pdf']),0);
    return part=>Buffer.from(mod.FS.readFile('/proof'+part));
  }
  assert.ok(command,'An independent Ghostscript installation is required');
  execFileSync(command,[...args,'-sOutputFile='+base+suffix,file]);
  return part=>readFileSync(base+part);
}

export async function renderInkComparison(file, base, planes, individual = false) {
  const args = ['-dSAFER', '-dBATCH', '-dNOPAUSE', '-q', '-sDEVICE=tiffsep', '-r144'];
  const suffix = plane => '-1' + (plane ? '(' + plane + ')' : '') + '.tif';
  const artifact=await renderProof(file,base,'-%d.tif',args);
  for (const plane of planes) {
    const image = artifact(suffix(plane));
    writeFileSync(base + (individual ? '-' + plane + '.tif' : suffix(plane)), image);
  }
}
