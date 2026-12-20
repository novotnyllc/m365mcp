export function photoBytes() {
  // Three 8x8 constant components. Each block has one zero DC code and one EOB.
  return Uint8Array.of(
    0xff, 0xd8,
    0xff, 0xe0, 0, 16, 74, 70, 73, 70, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0,
    0xff, 0xdb, 0, 67, 0, ...Array<number>(64).fill(1),
    0xff, 0xc0, 0, 17, 8, 0, 8, 0, 8, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0,
    0xff, 0xc4, 0, 38, 0, 1, ...Array<number>(16).fill(0), 0x10, 1, ...Array<number>(16).fill(0),
    0xff, 0xda, 0, 12, 3, 1, 0, 2, 0, 3, 0, 0, 63, 0, 3, 0xff, 0xd9,
  );
}
