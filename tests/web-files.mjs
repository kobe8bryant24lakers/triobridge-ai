import { brotliDecompressSync } from 'node:zlib';

/** The width and height a WebP picture really has. */
export function webpSize(file) {
  const kind = file.toString('latin1', 12, 16);
  if (file.toString('latin1', 0, 4) !== 'RIFF' || file.toString('latin1', 8, 12) !== 'WEBP')
    throw new Error('Not a WebP picture.');
  if (kind === 'VP8X') return [file.readUIntLE(24, 3) + 1, file.readUIntLE(27, 3) + 1];
  if (kind === 'VP8 ') return [file.readUInt16LE(26) & 0x3fff, file.readUInt16LE(28) & 0x3fff];
  const bits = file.readUInt32LE(21);
  return [(bits & 0x3fff) + 1, ((bits >> 14) & 0x3fff) + 1];
}

/** Every character a WOFF2 font can draw, from its cmap table (format 4, all a small cut needs). */
export function woff2Characters(file) {
  if (file.toString('latin1', 0, 4) !== 'wOF2') throw new Error('Not a WOFF2 font.');
  let at = 48;
  const number = () => {
    let value = 0;
    for (;;) {
      const byte = file[at++];
      value = value * 128 + (byte & 0x7f);
      if (!(byte & 0x80)) return value;
    }
  };
  let offset = 0;
  let cmap;
  for (let left = file.readUInt16BE(12); left; left--) {
    const flags = file[at++];
    const tag = flags & 0x3f;
    if (tag === 0x3f) at += 4;
    const plain = number();
    // glyf (10) and loca (11) are rearranged unless the version is 3; other tables unless it is 0.
    const rearranged = tag === 10 || tag === 11 ? flags >> 6 !== 3 : flags >> 6 !== 0;
    const length = rearranged ? number() : plain;
    if (tag === 0) cmap = [offset, length];
    offset += length;
  }
  const tables = brotliDecompressSync(file.subarray(at, at + file.readUInt32BE(20)));
  const map = tables.subarray(cmap[0], cmap[0] + cmap[1]);
  const characters = new Set();
  for (let i = 0; i < map.readUInt16BE(2); i++) {
    const table = map.subarray(map.readUInt32BE(4 + i * 8 + 4));
    if (table.readUInt16BE(0) !== 4) continue;
    const size = table.readUInt16BE(6);
    for (let s = 0; s < size; s += 2) {
      const end = table.readUInt16BE(14 + s);
      const start = table.readUInt16BE(16 + size + s);
      const delta = table.readUInt16BE(16 + size * 2 + s);
      const place = 16 + size * 3 + s;
      const range = table.readUInt16BE(place);
      for (let code = start; code <= end && code !== 0xffff; code++) {
        const listed = range ? table.readUInt16BE(place + range + (code - start) * 2) : code;
        if (listed && (listed + delta) & 0xffff) characters.add(code);
      }
    }
  }
  return characters;
}
