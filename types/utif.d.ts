declare module 'utif' {
  interface Directory {
    width?: number;
    height?: number;
    data?: Uint8Array;
  }
  interface JpegDecoder {
    width: number;
    height: number;
    parse(data: Uint8Array): void;
    getData(width: number, height: number): Uint8Array;
  }
  const utif: {
    JpegDecoder: new () => JpegDecoder;
    decode(bytes: ArrayBuffer): Directory[];
    decodeImage(bytes: ArrayBuffer, page: Directory): void;
    toRGBA8(page: Directory): Uint8Array;
  };
  export default utif;
}
