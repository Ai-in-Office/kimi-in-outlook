// 零依赖本地预览服务器：仅用于浏览器预览任务窗格 UI。
// 真实的 Office 环境请通过 Vercel 部署地址 + sideload manifest 使用。
const http = require('http');
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..', 'public');
const args = process.argv.slice(2);
function argVal(names, dflt) {
  for (const n of names) {
    const i = args.indexOf(n);
    if (i >= 0 && args[i + 1]) return args[i + 1];
  }
  return dflt;
}
const port = Number(process.env.PORT || argVal(['--port', '-p'], 7100));
const host = process.env.HOST || argVal(['--host', '-H'], '0.0.0.0');

const mime = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.xml': 'text/xml; charset=utf-8',
  '.json': 'application/json; charset=utf-8'
};

http.createServer((req, res) => {
  let urlPath = decodeURIComponent(req.url.split('?')[0]);
  if (urlPath === '/') urlPath = '/taskpane.html';
  if (urlPath.startsWith('/api/')) {
    res.writeHead(501, { 'Content-Type': 'application/json; charset=utf-8' });
    return res.end(JSON.stringify({ error: '本地预览不包含 API。请使用 `vercel dev` 或部署到 Vercel 后测试 AI 功能。' }));
  }
  const file = path.normalize(path.join(root, urlPath));
  if (!file.startsWith(root)) { res.writeHead(403); return res.end(); }
  fs.readFile(file, (err, data) => {
    if (err) { res.writeHead(404); return res.end('Not found'); }
    res.writeHead(200, { 'Content-Type': mime[path.extname(file).toLowerCase()] || 'application/octet-stream' });
    res.end(data);
  });
}).listen(port, host, () => {
  console.log(`Kimi for Outlook 预览: http://localhost:${port}/`);
});
