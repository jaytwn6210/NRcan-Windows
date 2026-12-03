const http = require('http');
const fs = require('fs');
const path = require('path');

const root = path.resolve(process.argv[2] || '');
const port = Number(process.argv[3] || 8765);
if (!fs.statSync(root).isDirectory() || !Number.isInteger(port) || port < 1 || port > 65535) throw new Error('Invalid update feed arguments');

http.createServer((request, response) => {
  const name = decodeURIComponent(new URL(request.url, 'http://127.0.0.1').pathname).slice(1);
  if (!name || name !== path.basename(name)) { response.writeHead(400).end(); return; }
  const file = path.join(root, name);
  fs.stat(file, (error, stat) => {
    if (error || !stat.isFile()) { response.writeHead(404).end(); return; }
    let start = 0, end = stat.size - 1, status = 200;
    const range = /^bytes=(\d+)-(\d*)$/.exec(request.headers.range || '');
    if (range) {
      start = Number(range[1]);
      end = range[2] ? Math.min(Number(range[2]), end) : end;
      if (start > end) { response.writeHead(416).end(); return; }
      status = 206;
    }
    const headers = {
      'content-type': name.endsWith('.yml') ? 'text/yaml' : 'application/octet-stream',
      'content-length': end - start + 1,
      'accept-ranges': 'bytes'
    };
    if (status === 206) headers['content-range'] = `bytes ${start}-${end}/${stat.size}`;
    response.writeHead(status, headers);
    if (request.method === 'HEAD') response.end();
    else fs.createReadStream(file, { start, end }).pipe(response);
  });
}).listen(port, '127.0.0.1', () => console.log(`LOCAL UPDATE FEED READY: http://127.0.0.1:${port}/`));
