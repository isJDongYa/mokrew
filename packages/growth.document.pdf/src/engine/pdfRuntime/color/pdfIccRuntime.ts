import { fileURLToPath } from 'node:url';
// The pinned pdfjs-dist distribution supplies Mozilla's QCMS color transform.
type IccEnvironment = Pick<import('../pdfTypes.js').PdfEnvironment, 'requireById'>;
interface QcmsExports extends WebAssembly.Exports {
    memory: WebAssembly.Memory;
    __wbindgen_externrefs: WebAssembly.Table;
    __wbindgen_start(): void;
    __wbindgen_malloc(size: number, alignment: number): number;
    qcms_transformer_from_memory(pointer: number, length: number, inputFormat: number, intent: number): number;
    qcms_convert_one(transformer: number, gray: number, css: number): void;
    qcms_convert_three(transformer: number, red: number, green: number, blue: number, css: number): void;
    qcms_convert_four(transformer: number, cyan: number, magenta: number, yellow: number, black: number, css: number): void;
    qcms_drop_transformer(transformer: number): void;
}
function isQcms(exports: WebAssembly.Exports): exports is QcmsExports {
    return exports.memory instanceof WebAssembly.Memory && exports.__wbindgen_externrefs instanceof WebAssembly.Table
        && ['__wbindgen_start','__wbindgen_malloc','qcms_transformer_from_memory','qcms_convert_one',
            'qcms_convert_three','qcms_convert_four','qcms_drop_transformer'].every(name=>typeof exports[name]==='function');
}
type Profile = Uint8Array;
type IccColor = [number, number, number];
const byte = (value: number) => Math.max(0, Math.min(255, Math.round(value * 255)));
const intentNumbers: Record<string, number> = {
    Perceptual: 0, RelativeColorimetric: 1, Saturation: 2, AbsoluteColorimetric: 3,
};
const componentFormats: Record<number, number> = { 1: 3, 3: 0, 4: 5 };
const runtimes = new WeakMap<IccEnvironment, ReturnType<typeof loadQcms>>();
function selectIntentTable(profile: Profile, index: number): Profile {
    if (index===0 || profile.length<132) return profile;
    const table=new DataView(profile.buffer,profile.byteOffset,profile.byteLength);
    const count=table.getUint32(128);
    if (count>(profile.length-132)/12) return profile;
    const toPcs=0x41324230;
    const requested=toPcs + (index===3 ? 1 : index);
    let defaultTag=-1;
    let selectedTag=-1;
    for(let i=0;i<count;i++){
        const offset=132+i*12;
        const name=table.getUint32(offset);
        if (name===toPcs) defaultTag=offset;
        else if (name===requested) selectedTag=offset;
    }
    if (defaultTag<0 || selectedTag<0) return profile;
    const start=table.getUint32(selectedTag+4);
    const size=table.getUint32(selectedTag+8);
    if (start<132+count*12 || size<8 || start+size>profile.length) return profile;
    // QCMS selects A2B0. Redirect that entry in a private transform input only.
    const working=Uint8Array.from(profile);
    const tags=new DataView(working.buffer);
    tags.setUint32(defaultTag+4,start);
    tags.setUint32(defaultTag+8,size);
    return working;
}
function loadQcms(environment: IccEnvironment) {
    const filesystem = environment.requireById('mokrew.trait.environment.filesystem');
    if (!filesystem || !('readFileSync' in filesystem)) return null;
    try {
        const path = fileURLToPath(import.meta.resolve('pdfjs-dist/wasm/qcms_bg.wasm'));
        const wrapper = new WebAssembly.Module(Uint8Array.from(filesystem.readFileSync(path)));
        let wasm: QcmsExports;
        let output: IccColor | null = null;
        const imports: Record<string, Record<string, (...args: number[]) => void>> = {};
        for (const descriptor of WebAssembly.Module.imports(wrapper)) {
            const entries = imports[descriptor.module] ??= {};
            if (descriptor.name.startsWith('__wbg_copy_rgb_')) {
                entries[descriptor.name] = address => {
                    const channels = new DataView(wasm.memory.buffer,address,3);
                    output = [channels.getUint8(0)/255,channels.getUint8(1)/255,channels.getUint8(2)/255];
                };
            }
            else if (descriptor.name==='__wbindgen_init_externref_table') {
                entries[descriptor.name] = () => {
                    const table=wasm.__wbindgen_externrefs;
                    const first=table.grow(4);
                    table.set(0,undefined);
                    [undefined,null,true,false].forEach((value,i)=>table.set(first+i,value));
                };
            }
            else {
                entries[descriptor.name] = () => { throw new Error('Unexpected QCMS transform callback'); };
            }
        }
        const bindings = new WebAssembly.Instance(wrapper,imports).exports;
        if (!isQcms(bindings)) throw new Error('Incomplete QCMS WebAssembly exports');
        wasm = bindings;
        wasm.__wbindgen_start();
        const transforms = new WeakMap<Profile, Map<string, number>>();
        const release = new FinalizationRegistry((handle: number) => wasm.qcms_drop_transformer(handle));
        return (profile:Profile, components: number, values: number[], intent: string): IccColor | null => {
            const format = componentFormats[components];
            if (format === undefined || profile.length < 132 || profile.length > 16*1024*1024) return null;
            let profileTransforms=transforms.get(profile);
            if (!profileTransforms) {
                profileTransforms=new Map<string, number>();
                transforms.set(profile,profileTransforms);
            }
            const intentNumber = Object.hasOwn(intentNumbers,intent) ? intentNumbers[intent] ?? 1 : 1;
            const key=components+':'+intentNumber;
            let id=profileTransforms.get(key);
            if (id===undefined) {
                try {
                    const input=selectIntentTable(profile,intentNumber);
                    const pointer=wasm.__wbindgen_malloc(input.length,1);
                    if (!pointer) return null;
                    new Uint8Array(wasm.memory.buffer,pointer,input.length).set(input);
                    id=wasm.qcms_transformer_from_memory(pointer,input.length,format,intentNumber);
                    if (id) release.register(profile,id);
                }
                catch {
                    id=0;
                }
                profileTransforms.set(key,id);
            }
            if (!id) return null;
            const [a=0,b=0,c=0,d=0]=values.map(byte);
            output=null;
            try {
                if (components===1) wasm.qcms_convert_one(id,a,0);
                else if (components===3) wasm.qcms_convert_three(id,a,b,c,0);
                else wasm.qcms_convert_four(id,a,b,c,d,0);
                return output;
            }
            catch {
                return null;
            }
        };
    }
    catch {
        return null;
    }
}
export function transformPdfIccColor(environment: IccEnvironment | undefined, profile: Profile, components: number, values: number[], intent: string): IccColor | null {
    if (!environment) return null;
    if (!runtimes.has(environment)) runtimes.set(environment,loadQcms(environment));
    return runtimes.get(environment)?.(profile,components,values,intent) ?? null;
}
