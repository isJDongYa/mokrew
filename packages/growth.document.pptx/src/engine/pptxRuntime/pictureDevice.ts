import { createRequire } from 'node:module';

// Keep native rasterization out of the parsing and text-only paths.
export function pictureDevice(): typeof import('@napi-rs/canvas') {
  return createRequire(import.meta.url)('@napi-rs/canvas');
}
