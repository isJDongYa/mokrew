declare module 'utif' {
  interface Directory {
    width?: number;
    height?: number;
    data?: Uint8Array;
  }
  const utif: {
    decode(bytes: ArrayBuffer): Directory[];
    decodeImage(bytes: ArrayBuffer, page: Directory): void;
    toRGBA8(page: Directory): Uint8Array;
  };
  export default utif;
}
