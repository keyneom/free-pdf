#!/usr/bin/env node
/**
 * Resizes favicon-target.png to standard favicon sizes.
 * Run: node scripts/build-favicons.mjs
 * Requires: npm install --save-dev sharp
 */
import sharp from 'sharp';
import { dirname, join } from 'path';
import { fileURLToPath } from 'url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, '..');
const sourcePath = join(root, 'favicon-concept-v2-bg-removed.png');
const sizes = [
  { size: 16, name: 'favicon-16x16.png' },
  { size: 32, name: 'favicon-32x32.png' },
  { size: 48, name: 'favicon-48x48.png' },
  { size: 180, name: 'apple-touch-icon.png' },
];

await Promise.all(
  sizes.map(({ size, name }) =>
    sharp(sourcePath)
      .resize(size, size)
      .png()
      .toFile(join(root, name))
      .then(() => console.log(`Wrote ${name}`))
  )
);

console.log('Favicon PNGs built from favicon-concept-v2-bg-removed.png.');
