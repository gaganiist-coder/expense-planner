// Run anywhere with Node 18+:  node server.js   (then open http://localhost:3000)
// Serves public/ and POST /api/extract. Reads settings from .env if present.
const http = require('http');
const fs = require('fs');
const path = require('path');

try {
  for (const line of fs.readFileSync(path.join(__dirname, '.env'), 'utf8').split('\n')) {
    const m = line.match(/^\s*([A-Z_]+)\s*=\s*(.*)\s*$/);
    if (m && !process.env[m[1]]) process.env[m[1]] = m[2].replace(/^["']|["']$/g, '');
  }
} catch {}

const { handle } = require('./lib/extract');
const PUB = path.join(__dirname, 'public');
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.webmanifest': 'application/manifest+json', '.css': 'text/css' };

http.createServer(async (req, res) => {
  const url = new URL(req.url, 'http://x');
  if (url.pathname === '/api/extract') {
    let size = 0; const chunks = [];
    req.on('data', c => { size += c.length; if (size > 15e6) req.destroy(); else chunks.push(c); });
    req.on('end', async () => {
      let body = null; try { body = JSON.parse(Buffer.concat(chunks).toString()); } catch {}
      const [status, data] = await handle(req.method, req.headers, body);
      res.writeHead(status, { 'content-type': 'application/json' }); res.end(JSON.stringify(data));
    });
    return;
  }
  const file = path.normalize(path.join(PUB, url.pathname === '/' ? 'index.html' : decodeURIComponent(url.pathname)));
  if (!file.startsWith(PUB)) { res.writeHead(403); return res.end(); }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); return res.end('Not found'); }
    res.writeHead(200, { 'content-type': TYPES[path.extname(file)] || 'application/octet-stream' }); res.end(data);
  });
}).listen(process.env.PORT || 3000, () => console.log('Expense planner on http://localhost:' + (process.env.PORT || 3000)));
