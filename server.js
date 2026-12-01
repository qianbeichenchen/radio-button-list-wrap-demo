'use strict';

const fs = require('node:fs');
const http = require('node:http');
const path = require('node:path');

const root = __dirname;
const port = Number(process.env.PORT || 5187);
const mime = {
  '.css': 'text/css; charset=utf-8',
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8'
};

http.createServer((req, res) => {
  let pathname;
  try {
    pathname = decodeURIComponent(new URL(req.url, `http://localhost:${port}`).pathname);
  } catch {
    res.writeHead(400).end();
    return;
  }

  const isModule = pathname.startsWith('/node_modules/');
  const base = isModule ? path.join(root, 'node_modules') : path.join(root, 'public');
  const relative = isModule
    ? pathname.slice('/node_modules/'.length)
    : pathname === '/' ? 'index.html' : pathname.slice(1);
  const file = path.resolve(base, relative);

  if (!file.startsWith(base + path.sep)) {
    res.writeHead(403).end();
    return;
  }

  fs.readFile(file, (error, data) => {
    if (error) {
      res.writeHead(404).end('Not found');
      return;
    }
    res.writeHead(200, {
      'Content-Type': mime[path.extname(file)] || 'application/octet-stream',
      'Cache-Control': 'no-store'
    });
    res.end(data);
  });
}).listen(port, '127.0.0.1', () => {
  console.log(`http://127.0.0.1:${port}`);
});
