// 배포본(dist/)을 실제 호스팅처럼 하위 주소(/doc-reader/)에서 띄워 확인한다.
// samples/ 는 시험 편의를 위해 /samples/ 로만 따로 내준다(배포본에는 없음).
import { createServer } from 'node:http';
import { readFile } from 'node:fs/promises';
import { extname, join, normalize } from 'node:path';

const PORT = Number(process.env.PORT ?? 4174);
const BASE = '/doc-reader/';
const TYPES = {
  '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css',
  '.wasm': 'application/wasm', '.png': 'image/png', '.svg': 'image/svg+xml', '.webmanifest': 'application/manifest+json',
};

createServer(async (req, res) => {
  const path = decodeURIComponent(new URL(req.url, 'http://x').pathname);
  let file;
  if (path.startsWith(BASE)) file = join('dist', normalize(path.slice(BASE.length) || 'index.html'));
  else if (path.startsWith('/samples/')) file = join('samples', normalize(path.slice('/samples/'.length)));
  if (!file || file.includes('..')) {
    res.writeHead(path === '/' ? 302 : 404, path === '/' ? { location: BASE } : {});
    return res.end();
  }
  try {
    const body = await readFile(file);
    res.writeHead(200, { 'content-type': TYPES[extname(file)] ?? 'application/octet-stream' });
    res.end(body);
  } catch {
    res.writeHead(404);
    res.end('not found');
  }
}).listen(PORT, () => console.log(`http://localhost:${PORT}${BASE}`));
