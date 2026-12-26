declare module '@upng/upng-js/dist/UPNG.esm.js' {
  interface DecodedPng {
    width: number;
    height: number;
    ctype: number;
    depth: number;
  }

  const UPNG: {
    decode(data: ArrayBuffer): DecodedPng;
    toRGBA8(image: DecodedPng): ArrayBuffer[];
    encode(images: ArrayBuffer[], width: number, height: number, colorCount: number): ArrayBuffer;
  };

  export default UPNG;
}
