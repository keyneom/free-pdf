#!/usr/bin/env node
/**
 * Serve the app locally. Tries port 3000 first (for ZKP2P Peer extension),
 * then 3001, then an available ephemeral port. Logs the URL to open.
 */

import http from 'http';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');

const MIME = {
  '.html': 'text/html',
  '.js': 'application/javascript',
  '.mjs': 'application/javascript',
  '.css': 'text/css',
  '.json': 'application/json',
  '.webmanifest': 'application/manifest+json',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
};

function serve(req, res) {
  let p = req.url === '/' ? '/index.html' : req.url;
  p = path.join(root, path.normalize(p).replace(/^(\.\.(\/|\\))+/, ''));
  if (!p.startsWith(root)) {
    res.statusCode = 403;
    res.end();
    return;
  }
  fs.readFile(p, (err, data) => {
    if (err) {
      if (err.code === 'ENOENT') {
        res.statusCode = 404;
        res.end('Not Found');
        return;
      }
      res.statusCode = 500;
      res.end(String(err));
      return;
    }
    const ext = path.extname(p);
    res.setHeader('Content-Type', MIME[ext] || 'application/octet-stream');
    res.end(data);
  });
}

function tryListen(server, port) {
  return new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, '127.0.0.1', () => {
      server.removeListener('error', reject);
      resolve();
    });
  });
}

async function main() {
  const server = http.createServer(serve);
  const ports = [3000, 3001];
  let port = null;
  let threeThousandInUse = false;
  for (const p of ports) {
    try {
      await tryListen(server, p);
      port = p;
      break;
    } catch (e) {
      if (e.code === 'EADDRINUSE' && p === 3000) threeThousandInUse = true;
      if (e.code !== 'EADDRINUSE') throw e;
    }
  }
  if (!port) {
    await tryListen(server, 0);
    const a = server.address();
    port = a.port;
  }
  const url = `http://127.0.0.1:${port}`;
  console.log('');
  console.log('  Serving from:', root);
  console.log('  PDF Editor:', url);
  console.log('');
  if (port === 3000) {
    console.log('  Port 3000: Peer extension (Venmo/Cash App) can detect this page.');
  } else {
    if (threeThousandInUse) {
      console.log('  Port 3000 is in use by another process (e.g. a server in another repo).');
      console.log('  To use 3000 for the Peer extension: stop that server, then run npm run serve again from this project.');
    } else {
      console.log('  For Venmo/Cash App: use port 3000 when free so the Peer extension can detect this page.');
    }
  }
  console.log('');
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
