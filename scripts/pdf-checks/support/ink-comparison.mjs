import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

const wasm = process.env.MOKREW_GS_WASM;
const command = process.env.MOKREW_GS;
export const compareInks = Boolean(wasm || command);

// This witness runs only after the native writer has produced the actual PDF.
export async function renderInkComparison(file, base, planes, individual = false) {
  const args = ['-dSAFER', '-dBATCH', '-dNOPAUSE', '-q', '-sDEVICE=tiffsep', '-r144'];
  const suffix = plane => '-1' + (plane ? '(' + plane + ')' : '') + '.tif';
  let read;
  if (wasm) {
    const { default: create } = await import(pathToFileURL(wasm));
    const module = await WebAssembly.compile(readFileSync(new URL('gs.wasm', pathToFileURL(wasm))));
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
    assert.equal(mod.callMain([...args, '-sOutputFile=/proof-%d.tif', '/source.pdf']), 0);
    read = plane => mod.FS.readFile('/proof' + suffix(plane));
  } else {
    assert.ok(command, 'An independent Ghostscript installation is required');
    execFileSync(command, [...args, '-sOutputFile=' + base + '-%d.tif', file]);
    read = plane => readFileSync(base + suffix(plane));
  }
  for (const plane of planes) {
    const image = read(plane);
    writeFileSync(base + (individual ? '-' + plane + '.tif' : suffix(plane)), image);
  }
}
