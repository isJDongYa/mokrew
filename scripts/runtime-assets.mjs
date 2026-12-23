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
}
