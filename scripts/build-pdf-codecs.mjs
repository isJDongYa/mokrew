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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';
import { digest, root } from './license-policy.mjs';

// Maintainer-only rebuild. End-user builds ship the checked, pinned module.
const target = 'wasm32-unknown-unknown';
const output = join(root, 'dist/pdf-codecs');
const codecs = join(root, 'packages/growth.document.pdf/assets/codecs');
const cargo = resolve(process.env.CARGO_HOME || join(homedir(), '.cargo'));
const flags = [
  '-C', 'link-arg=--max-memory=536870912',
  '--remap-path-prefix=' + cargo + '=/cargo',
  '--remap-path-prefix=' + resolve(root) + '=/mokrew',
];
execFileSync('cargo', ['build', '--locked', '--release', '--target', target, '--target-dir', output,
  '--manifest-path', 'scripts/pdf-codecs/Cargo.toml'], {
  cwd: root, stdio: 'inherit', env: { ...process.env, CARGO_ENCODED_RUSTFLAGS: flags.join('\x1f') },
});
const bytes = readFileSync(join(output, target, 'release/mokrew_pdf_codecs.wasm'));
const module = new WebAssembly.Module(bytes);
if (WebAssembly.Module.imports(module).length) throw new Error('PDF codecs must be self-contained');
const [notice] = WebAssembly.Module.customSections(module, 'license');
if (!notice || !Buffer.from(notice).equals(readFileSync(join(codecs, '../../NOTICE')))) {
  throw new Error('Missing PDF codec notice');
}
mkdirSync(codecs, { recursive: true });
writeFileSync(join(codecs, 'mokrew-pdf.wasm'), bytes);
console.log('mokrew-pdf.wasm', digest(bytes));
