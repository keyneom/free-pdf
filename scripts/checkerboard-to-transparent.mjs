#!/usr/bin/env node
/**
 * Replaces checkerboard with real transparency.
 * - Flood-fill from image edges: white/light-grey pixels connected to edge -> transparent.
 * - Any remaining light-grey (checkerboard grey) pixel -> transparent (handles inner P counter).
 * - Keeps white fold (not connected to edge) and all non-background pixels.
 * Usage: node scripts/checkerboard-to-transparent.mjs [input.png] [output.png]
 */
import sharp from 'sharp';
import { readFileSync } from 'fs';
import { dirname, join } from 'path';
import { fileURLToPath } from 'url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, '..');
const inputPath = process.argv[2] || join(root, 'favicon-concept-v2.png');
const outputPath = process.argv[3] || inputPath.replace(/\.png$/, '-transparent.png');

const { data, info } = await sharp(readFileSync(inputPath))
  .ensureAlpha()
  .raw()
  .toBuffer({ resolveWithObject: true });

const { width, height } = info;
const channels = 4;

function idx(x, y) {
  return (y * width + x) * channels;
}

function isWhiteOrLightGrey(r, g, b) {
  return r > 200 && g > 200 && b > 200 && Math.max(r, g, b) - Math.min(r, g, b) < 35;
}

function isCheckerboardGrey(r, g, b) {
  const v = (r + g + b) / 3;
  return v >= 180 && v <= 245 && Math.max(r, g, b) - Math.min(r, g, b) < 25;
}

const visited = new Uint8Array(width * height);
const stack = [];

for (let x = 0; x < width; x++) {
  for (const y of [0, height - 1]) {
    const i = idx(x, y);
    if (isWhiteOrLightGrey(data[i], data[i + 1], data[i + 2])) {
      const k = y * width + x;
      if (!visited[k]) {
        visited[k] = 1;
        stack.push([x, y]);
      }
    }
  }
}
for (let y = 0; y < height; y++) {
  for (const x of [0, width - 1]) {
    const i = idx(x, y);
    if (isWhiteOrLightGrey(data[i], data[i + 1], data[i + 2])) {
      const k = y * width + x;
      if (!visited[k]) {
        visited[k] = 1;
        stack.push([x, y]);
      }
    }
  }
}

while (stack.length) {
  const [x, y] = stack.pop();
  for (const [dx, dy] of [[-1, 0], [1, 0], [0, -1], [0, 1]]) {
    const nx = x + dx, ny = y + dy;
    if (nx < 0 || nx >= width || ny < 0 || ny >= height) continue;
    const k = ny * width + nx;
    if (visited[k]) continue;
    const i = idx(nx, ny);
    const r = data[i], g = data[i + 1], b = data[i + 2];
    if (isWhiteOrLightGrey(r, g, b)) {
      visited[k] = 1;
      stack.push([nx, ny]);
    }
  }
}

for (let y = 0; y < height; y++) {
  for (let x = 0; x < width; x++) {
    const k = y * width + x;
    const i = idx(x, y);
    const r = data[i], g = data[i + 1], b = data[i + 2];
    const edgeBackground = visited[k];
    const innerGrey = !edgeBackground && isCheckerboardGrey(r, g, b);
    if (edgeBackground || innerGrey) {
      data[i + 3] = 0;
    }
  }
}

await sharp(Buffer.from(data), {
  raw: { width, height, channels: 4 },
})
  .png()
  .toFile(outputPath);

console.log('Wrote', outputPath);
process.exit(0);
