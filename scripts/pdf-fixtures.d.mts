// Types for the fixture generator, so tests can import its constants and its
// PNG encoder without the generator rewriting the samples.
export const TEST_PASSWORD: string;
export const TEST_OWNER_PASSWORD: string;
export const A4: number[];
export function encodePng(width: number, height: number, pixel: (x: number, y: number) => [number, number, number]): Uint8Array;
