// Draws the programs' icons from the mark, public/icon.svg: node offline/icons/make.mjs
import { readFile, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from '@playwright/test';

const here = dirname(fileURLToPath(import.meta.url));
const mark = await readFile(join(here, '../../public/icon.svg'), 'utf8');
const browser = await chromium.launch();
/** The mark as a PNG of `size`, taking up `share` of it. */
async function draw(size, share = 1) {
  const page = await browser.newPage({ viewport: { width: size, height: size } });
  const side = Math.round(size * share);
  await page.setContent(
    `<style>body{margin:0;display:grid;place-items:center;height:100vh}svg{width:${side}px;height:${side}px}</style>${mark}`,
  );
  const picture = await page.screenshot({ omitBackground: true });
  await page.close();
  return picture;
}

// Mac icons leave a margin: 824 of 1024.
const mac = [];
for (const [kind, size] of Object.entries({
  ...{ ic11: 32, ic12: 64, ic07: 128, ic13: 256, ic08: 256, ic14: 512, ic09: 512, ic10: 1024 },
})) {
  const picture = await draw(size, 824 / 1024);
  const head = Buffer.alloc(8);
  head.write(kind, 'latin1');
  head.writeUInt32BE(picture.length + 8, 4);
  mac.push(head, picture);
}
const body = Buffer.concat(mac);
const head = Buffer.alloc(8);
head.write('icns', 'latin1');
head.writeUInt32BE(body.length + 8, 4);
await writeFile(join(here, 'TrioBridge.icns'), Buffer.concat([head, body]));

/** The picture as Windows' own bitmap, which every program that shows an icon can read. */
async function bitmap(picture, size) {
  const page = await browser.newPage();
  const pixels = await page.evaluate(
    async ([data, size]) => {
      const image = await createImageBitmap(await (await fetch(data)).blob());
      const canvas = new OffscreenCanvas(size, size).getContext('2d');
      canvas.drawImage(image, 0, 0);
      return [...canvas.getImageData(0, 0, size, size).data];
    },
    ['data:image/png;base64,' + picture.toString('base64'), size],
  );
  await page.close();
  const head = Buffer.alloc(40);
  head.writeUInt32LE(40, 0);
  head.writeInt32LE(size, 4);
  head.writeInt32LE(size * 2, 8); // the picture, and a mask that its own transparency replaces
  head.writeUInt16LE(1, 12);
  head.writeUInt16LE(32, 14);
  const rows = [];
  for (let y = size - 1; y >= 0; y--)
    for (let x = 0; x < size; x++) {
      const [r, g, b, alpha] = pixels.slice((y * size + x) * 4, (y * size + x) * 4 + 4);
      rows.push(b, g, r, alpha);
    }
  return Buffer.concat([head, Buffer.from(rows), Buffer.alloc(Math.ceil(size / 32) * 4 * size)]);
}
const sizes = [16, 20, 24, 32, 40, 48, 64, 256];
const pictures = [];
for (const size of sizes) {
  const picture = await draw(size);
  pictures.push(size === 256 ? picture : await bitmap(picture, size));
}
const list = Buffer.alloc(6 + 16 * sizes.length);
list.writeUInt16LE(1, 2);
list.writeUInt16LE(sizes.length, 4);
let offset = list.length;
sizes.forEach((size, i) => {
  const at = 6 + 16 * i;
  list[at] = list[at + 1] = size % 256; // 0 stands for 256
  list.writeUInt16LE(1, at + 4);
  list.writeUInt16LE(32, at + 6);
  list.writeUInt32LE(pictures[i].length, at + 8);
  list.writeUInt32LE(offset, at + 12);
  offset += pictures[i].length;
});
await writeFile(join(here, 'TrioBridge.ico'), Buffer.concat([list, ...pictures]));
await browser.close();
