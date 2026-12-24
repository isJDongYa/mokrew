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
import { readFileSync } from 'node:fs';

interface PdfCodecs extends WebAssembly.Exports {
    memory: WebAssembly.Memory;
    input(length: number): number;
    jbig2(globalsLength: number, width: number, height: number, defaultBlack: number): number;
    jpx(samples: number): number;
    jpeg(samples: number, channels: number, transform: number): number;
    profile(channels: number, intent: number): number;
    rgb(a: number, b: number, c: number, d: number): number;
}

function isPdfCodecs(api: WebAssembly.Exports): api is PdfCodecs {
    return api.memory instanceof WebAssembly.Memory
        && ['input', 'jbig2', 'jpeg', 'jpx', 'profile', 'rgb'].every(name => typeof api[name] === 'function');
}

let module: WebAssembly.Module | undefined;
const asset = new URL('../../../../assets/codecs/mokrew-pdf.wasm', import.meta.url);

// Share compiled code, never linear memory or input bytes, across operations.
export function createPdfCodec(data: Uint8Array, globals?: Uint8Array) {
    module ??= new WebAssembly.Module(Uint8Array.from(readFileSync(asset)));
    const api = new WebAssembly.Instance(module).exports;
    if (!isPdfCodecs(api)) throw new Error('Invalid Mokrew PDF codec module');
    const length = data.length + (globals?.length ?? 0);
    if (length > 0xffffffff) throw new RangeError('PDF codec input too large');
    const address = api.input(length);
    const input = new Uint8Array(api.memory.buffer, address, length);
    if (globals) input.set(globals);
    input.set(data, globals?.length ?? 0);
    return api;
}
