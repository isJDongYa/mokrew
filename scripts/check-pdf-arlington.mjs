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
import { readdirSync, statSync } from 'node:fs';
import { basename, join, relative, resolve } from 'node:path';
import { fixtures } from './pdf-checks/support/runtime.mjs';
import { auditFiles } from './pdf-checks/support/arlington-audit.mjs';

function* files(path, root) {
  if (statSync(path).isDirectory()) {
    for (const item of readdirSync(path, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
      if (item.isDirectory() || item.isFile()) yield* files(join(path, item.name), root);
    }
  } else if (/\.pdf$/iu.test(path)) {
    const name = join(basename(root), relative(root, path));
    const file = relative(fixtures, path);
    yield file.startsWith('..') ? { name, path } : { name, file };
  }
}

const inputs = process.argv.slice(2);
if (!inputs.length) throw new Error('Supply the PDF files or directories to inspect');
const sources = inputs.flatMap(input => [...files(resolve(input), resolve(input))]);
const report = await auditFiles('audit', sources);
console.log(JSON.stringify(report, null, 2));
