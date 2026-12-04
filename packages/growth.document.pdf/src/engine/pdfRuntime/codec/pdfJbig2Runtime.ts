// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/codec/pdfJbig2Runtime.mjs
import { pathToFileURL } from 'node:url';
const moduleInstances = new WeakMap();
export function decodePdfJbig2Raster(data, width, height, globals, environmentBonds) {
    const module = loadJbig2Module(environmentBonds);
    let dataPointer = 0;
    let globalsPointer = 0;
    try {
        module.imageData = null;
        dataPointer = module._malloc(data.length);
        if (!dataPointer) throw new RangeError('Unable to allocate the encoded JBIG2 image');
        module.writeArrayToMemory(data, dataPointer);
        if (globals?.length) {
            globalsPointer = module._malloc(globals.length);
            if (!globalsPointer) throw new RangeError('Unable to allocate the JBIG2 global segments');
            module.writeArrayToMemory(globals, globalsPointer);
        }
        module._jbig2_decode(dataPointer, data.length, width, height, globalsPointer, globals?.length ?? 0);
        if (!module.imageData) {
            throw new Error('JBIG2 decoder returned no raster data');
        }
        return Buffer.from(module.imageData);
    }
    finally {
        module.imageData = null;
        if (dataPointer)
            module._free(dataPointer);
        if (globalsPointer)
            module._free(globalsPointer);
    }
}
function loadJbig2Module(environmentBonds) {
    if (!environmentBonds?.requireById('mokrew.trait.environment.module') || !environmentBonds.requireById('mokrew.trait.environment.filesystem')) {
        throw new TypeError('PDF JBIG2 decoder requires explicit Module and Filesystem Environment Bonds');
    }
    if (moduleInstances.has(environmentBonds))
        return moduleInstances.get(environmentBonds);
    const require = environmentBonds.requireById('mokrew.trait.environment.module').createRequire(import.meta.url);
    const modulePath = require.resolve('pdfjs-dist/wasm/jbig2_nowasm_fallback.js');
    const original = environmentBonds.requireById('mokrew.trait.environment.filesystem').readFileSync(modulePath, 'utf8');
    const transformed = original
        .replace('async function JBig2(', 'function JBig2(')
        .replaceAll('import.meta.url', JSON.stringify(pathToFileURL(modulePath).href))
        .replace(/export default JBig2;?\s*$/u, 'return JBig2;');
    if (transformed === original || !transformed.endsWith('return JBig2;')) {
        throw new Error('Unsupported pdf.js JBIG2 fallback module format');
    }
    const evaluate = new Function(transformed);
    const moduleInstance = evaluate()();
    moduleInstances.set(environmentBonds, moduleInstance);
    return moduleInstance;
}
