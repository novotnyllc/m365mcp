// A synthetic grayscale pixel with no application markers.
export const jpeg = Uint8Array.from([
  0xff, 0xd8, 0xff, 0xdb, 0, 67, 0, ...Array(64).fill(1),
  0xff, 0xc0, 0, 11, 8, 0, 1, 0, 1, 1, 1, 0x11, 0,
  0xff, 0xc4, 0, 38, 0, 1, ...Array(16).fill(0), 0x10, 1, ...Array(16).fill(0),
  0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, 0x3f, 0xff, 0xd9,
]);
