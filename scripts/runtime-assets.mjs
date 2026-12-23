import { buildSync } from 'esbuild'
import { copyFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const packages = fileURLToPath(new URL('../packages/', import.meta.url))

// These entry points are loaded by their host, outside the module graph of the Growth.
export function prepareRuntimeAssets(directory) {
  if (resolve(directory) === join(packages, 'growth.browser')) {
    for (const file of ['background.js', 'native-host.js', 'protocol.js', 'share.js']) {
      copyFileSync(join(directory, 'dist/chrome-extension', file), join(directory, 'assets/chrome-extension', file))
    }
  }
  if (resolve(directory) === join(packages, 'growth.desktop')) {
    // Electron's sandbox accepts a single CommonJS file and its built-in electron module.
    for (const name of ['desktop', 'onboarding']) {
      buildSync({
        entryPoints: [join(directory, 'dist/preload', name + '.js')],
        outfile: join(directory, 'assets', name + '-preload.cjs'),
        bundle: true, external: ['electron'], platform: 'node', format: 'cjs', target: 'es2024',
      })
    }
  }
}
