#!/usr/bin/env node
/**
 * Injects BASE_PATH into manifest and service worker for sub-path deployment.
 * Reads BASE_PATH from process.env.BASE_PATH or from .env (simple parse, no deps).
 * Default is /free-pdf (our deployment subpath). For root, set BASE_PATH= in .env.
 */

import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');

function loadEnv() {
  const envPath = path.join(root, '.env');
  if (!fs.existsSync(envPath)) return;
  const content = fs.readFileSync(envPath, 'utf8');
  for (const line of content.split('\n')) {
    const trimmed = line.trim();
    if (trimmed.startsWith('BASE_PATH=')) {
      const value = trimmed.slice(10).trim();
      const unquoted = value.replace(/^["']|["']$/g, '');
      process.env.BASE_PATH = unquoted;
      return;
    }
  }
}

const DEFAULT_BASE_PATH = '/free-pdf';

function getBasePath() {
  loadEnv();
  const raw = process.env.BASE_PATH;
  const base = (raw === undefined ? DEFAULT_BASE_PATH : raw).trim().replace(/\/+$/, '');
  return base;
}

const basePath = getBasePath();

const pathWithSlash = basePath ? basePath + '/' : '/';

function inject(content) {
  let out = content.replace(/__BASE_PATH__/g, basePath);
  if (!content.includes('__BASE_PATH__')) {
    const escaped = DEFAULT_BASE_PATH.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    out = out.replace(new RegExp(escaped + '/', 'g'), pathWithSlash);
    out = out.replace(new RegExp(escaped, 'g'), basePath);
  }
  return out;
}

const manifestPath = path.join(root, 'manifest.webmanifest');
const swPath = path.join(root, 'sw.js');

const manifestRaw = fs.readFileSync(manifestPath, 'utf8');
const swRaw = fs.readFileSync(swPath, 'utf8');

const hasPlaceholder = manifestRaw.includes('__BASE_PATH__') && swRaw.includes('__BASE_PATH__');
const hasDefaultPath = manifestRaw.includes(DEFAULT_BASE_PATH) && swRaw.includes(DEFAULT_BASE_PATH);
if (!hasPlaceholder && !hasDefaultPath) {
  console.log('prepare-pwa: No __BASE_PATH__ or default path found; skipping. Restore template (e.g. git checkout -- manifest.webmanifest sw.js) to re-prepare.');
  process.exit(0);
}

fs.writeFileSync(manifestPath, inject(manifestRaw), 'utf8');
fs.writeFileSync(swPath, inject(swRaw), 'utf8');

console.log('PWA prepared with BASE_PATH:', basePath === '' ? '(root)' : basePath);
