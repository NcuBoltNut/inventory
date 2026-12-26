// 本機預覽：http://localhost:8792（幹部），http://localhost:8792/?as=member（社員）
const http = require('http');
const fs = require('fs');
const path = require('path');
const { createBackend } = require('./fake');

const backend = createBackend();
const docs = path.join(__dirname, '..', 'docs');
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml' };

http.createServer((req, res) => {
  const url = new URL(req.url, 'http://localhost');
  if (url.pathname === '/exec') {
    let body = '';
    req.setEncoding('utf8');
    req.on('data', (chunk) => { body += chunk; });
    req.on('end', () => res.end(JSON.stringify(backend.post(body))));
    return;
  }
  const name = url.pathname === '/' ? 'index.html' : path.basename(url.pathname);
  const file = path.join(docs, name);
  if (name !== 'config.js' && !fs.existsSync(file)) return res.writeHead(404).end();
  res.setHeader('content-type', `${TYPES[path.extname(name)]}; charset=utf-8`);
  if (name === 'config.js') {
    return res.end("window.BOLTNUT_CONFIG={apiUrl:'/exec',clientId:'test-client'};"
      + "sessionStorage.setItem('token','test:'+(location.search.includes('as=member')?'member':'admin')+'@test.local');");
  }
  res.end(fs.readFileSync(file));
}).listen(8792, '127.0.0.1', () => console.log('http://localhost:8792'));
