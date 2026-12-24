import initialize, { type Decoder } from 'pdfjs-dist/wasm/jbig2_nowasm_fallback.js';

const instances = new WeakMap<object, Decoder>();

export function decodePdfJbig2Raster(data: Uint8Array, width: number, height: number, globals: Uint8Array | undefined, environment: object) {
    const module = decoder(environment);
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

function ready(instance: Partial<Decoder>): instance is Decoder {
    return typeof instance.onRuntimeInitialized==='function' && typeof instance._jbig2_decode==='function'
        && typeof instance._malloc==='function' && typeof instance._free==='function'
        && typeof instance.writeArrayToMemory==='function'
        && (instance.imageData===null || instance.imageData instanceof Uint8Array);
}

function decoder(environment: object): Decoder {
    const active = instances.get(environment);
    if (active) return active;
    // The pinned no-Wasm build completes initialization before returning its
    // promise. The raster interface is synchronous, so fail closed if this changes.
    let initialized = false;
    const instance: Partial<Decoder> = { imageData:null, onRuntimeInitialized() { initialized = true } };
    void initialize(instance).catch(() => {
        if (instances.get(environment) === instance) instances.delete(environment);
    });
    if (!initialized || !ready(instance)) {
        throw new Error('The JBIG2 decoder did not initialize synchronously');
    }
    const result = instance;
    instances.set(environment, result);
    return result;
}
