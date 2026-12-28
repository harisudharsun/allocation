// Serves the website and a small API over the workbook file. Listens on localhost only.
import http from 'node:http';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import { createLocalApi } from './local-api.js';

const root = path.dirname(fileURLToPath(import.meta.url));
// Explicit allow-list, so nothing else in this folder (such as workbook copies) can be served.
const files = {
  '/': 'public/index.html',
  '/index.html': 'public/index.html',
  '/styles.css': 'public/styles.css',
  '/config.js': 'public/config.js',
  '/app.js': 'public/app.js',
  '/logic.js': 'public/logic.js',
  '/local.js': 'public/local.js',
};
const types = { '.html': 'text/html', '.css': 'text/css', '.js': 'text/javascript' };
const csp = "default-src 'self'; object-src 'none'; base-uri 'none'";

const api = createLocalApi(root);

async function handleApi(req, res, url) {
  const reply = (status, data) => res.writeHead(status, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' }).end(JSON.stringify(data));
  // Stops other websites open in the same browser from reading or changing the workbook through this server.
  const { host, origin } = req.headers;
  const port = req.socket.localPort;
  if (![`localhost:${port}`, `127.0.0.1:${port}`, `[::1]:${port}`].includes(host) || (origin && origin !== `http://${host}`) ||
      (req.method !== 'GET' && !req.headers['content-type']?.startsWith('application/json'))) return reply(403, { error: 'Forbidden' });
  try {
    let text = '';
    for await (const chunk of req) {
      text += chunk;
      if (text.length > 2e6) return reply(413, { error: 'Request too large' });
    }
    reply(200, await api(`${req.method} ${url}`, text ? JSON.parse(text) : null));
  } catch (e) {
    reply(e.status || 500, { error: e.message });
  }
}

export const server = http.createServer(async (req, res) => {
  const url = req.url.split(/[?#]/)[0];
  if (url.startsWith('/api/')) return handleApi(req, res, url);
  const file = Object.hasOwn(files, url) ? files[url] : null;
  if (!file) return res.writeHead(404).end('Not found');
  try {
    const body = await readFile(path.resolve(root, file));
    const headers = { 'Content-Security-Policy': csp, 'Content-Type': `${types[path.extname(file)]}; charset=utf-8`, 'Cache-Control': 'no-cache', 'X-Content-Type-Options': 'nosniff' };
    res.writeHead(200, headers).end(body);
  } catch {
    res.writeHead(500).end('Missing file. Did you run "npm install"?');
  }
});

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const port = Number(process.env.PORT) || 3000;
  server.listen(port, 'localhost', () => console.log(`Account Allocation is running at http://localhost:${port}`));
}
