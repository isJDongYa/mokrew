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
import { execFile } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { build } from 'esbuild';
import { packageFile, tree } from '../../document-check.mjs';

// Bundle only the installed PDF UI, with local synthetic evidence supplied as data.
export async function inspectUi(code, evidence, width = 1000, height = 760) {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-pdf-ui-'));
  try {
    const page = join(folder,'index.html');
    writeFileSync(page, '<!doctype html><meta charset="utf-8"><script defer src="inspect.js"></script>');
    await build({
      stdin: { contents: code, resolveDir: packageFile('growth.document.pdf/dist/ui') },
      bundle: true, platform: 'browser', outfile: join(folder, 'inspect.js'),
      nodePaths: [join(tree,'node_modules')],
      define: { proofInputs: JSON.stringify(evidence) },
    });
    const electron = process.env.MOKREW_ELECTRON ?? createRequire(import.meta.url)('electron');
    const child = fileURLToPath(new URL('./inspect-window.cjs', import.meta.url));
    await promisify(execFile)(electron, [child, folder, String(width), String(height), '--headless', '--disable-gpu'],
      { timeout: 55000 });
    return JSON.parse(readFileSync(join(folder,'observations.json'),'utf8'));
  } finally {
    rmSync(folder, { recursive: true, force: true });
  }
}
