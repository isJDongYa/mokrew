declare module 'pdfjs-dist/wasm/jbig2_nowasm_fallback.js' {
  export interface Decoder {
    onRuntimeInitialized(): void;
    imageData: Uint8Array | null;
    _malloc(length: number): number;
    _free(pointer: number): void;
    writeArrayToMemory(data: Uint8Array, pointer: number): void;
    _jbig2_decode(pointer: number, bytes: number, width: number, height: number, globals: number, length: number): void;
  }
  export default function initialize(options: Partial<Decoder>): Promise<Decoder>;
}
