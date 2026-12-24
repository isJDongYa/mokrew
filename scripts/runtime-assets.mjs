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
import { buildSync } from 'esbuild'
import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs'
import { isOwnedCode, withHeader } from './license-headers.mjs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const packages = fileURLToPath(new URL('../packages/', import.meta.url))

// These entry points are loaded by their host, outside the module graph of the Growth.
export function prepareRuntimeAssets(directory) {
  // TypeScript can drop a leading comment together with a type-only import.
  const name = JSON.parse(readFileSync(join(directory, 'package.json'), 'utf8')).name
  const dist = join(directory, 'dist')
  for (const path of readdirSync(dist, { recursive: true })) {
    if (!path.endsWith('.js') || !isOwnedCode(name, 'dist/' + path.replaceAll('\\', '/'))) continue
    const file = join(dist, path)
    const input = readFileSync(file, 'utf8')
    const result = withHeader(file, input)
    if (input === result) continue
    writeFileSync(file, result)
    // Per-package builds also publish maps. Offset them by the inserted lines.
    if (existsSync(file + '.map')) {
      const map = JSON.parse(readFileSync(file + '.map', 'utf8'))
      const offset = result.split('\n').length - input.split('\n').length
      map.mappings = ';'.repeat(offset) + map.mappings
      writeFileSync(file + '.map', JSON.stringify(map))
    }
  }
  if (resolve(directory) === join(packages, 'growth.browser')) {
    for (const file of ['background.js', 'native-host.js', 'protocol.js', 'share.js']) {
      copyFileSync(join(directory, 'dist/chrome-extension', file), join(directory, 'assets/chrome-extension', file))
    }
  }
  if (resolve(directory) === join(packages, 'growth.desktop')) {
    mkdirSync(join(directory, 'assets'), { recursive: true })
    // Electron's sandbox accepts a single CommonJS file and its built-in electron module.
    for (const name of ['desktop', 'onboarding']) {
      const outfile = join(directory, 'assets', name + '-preload.cjs')
      const result = buildSync({
        entryPoints: [join(directory, 'dist/preload', name + '.js')],
        outfile, write: false, legalComments: 'eof',
        bundle: true, external: ['electron'], platform: 'node', format: 'cjs', target: 'es2024',
      })
      writeFileSync(outfile, withHeader(outfile, result.outputFiles[0].text))
    }
  }
}
