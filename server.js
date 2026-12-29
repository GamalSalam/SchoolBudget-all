import express from 'express';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';

const ALLOWED_STATIC_FILES = new Set([
  '/index.html',
  '/teachers.html',
  '/supervisor-schools.html',
  '/styles.css',
  '/manifest.json',
  '/sw.js',
  '/favicon-32x32.png',
  '/apple-touch-icon.png',
  '/icon-192.png',
  '/icon-512.png',
  '/icon-maskable-512.png'
]);

const XLSX_DIST_PATH = path.join(__dirname, 'node_modules', 'xlsx', 'dist', 'xlsx.full.min.js');

app.get('/healthz', (_req, res) => {
  res.status(200).json({ status: 'ok' });
});

app.get('/vendor/xlsx.full.min.js', (_req, res) => {
  res.setHeader('Cache-Control', 'public, max-age=86400');
  res.sendFile(XLSX_DIST_PATH);
});

app.use((req, res, next) => {
  if (req.method !== 'GET' && req.method !== 'HEAD') {
    return next();
  }
  if (req.path === '/') {
    res.setHeader('Cache-Control', 'no-cache');
    return res.sendFile(path.join(__dirname, 'index.html'));
  }
  if (ALLOWED_STATIC_FILES.has(req.path)) {
    if (req.path.endsWith('.html') || req.path === '/sw.js' || req.path === '/styles.css') {
      res.setHeader('Cache-Control', 'no-cache');
    }
    return res.sendFile(path.join(__dirname, req.path.slice(1)));
  }
  return next();
});

app.get('*', (_req, res) => {
  res.setHeader('Cache-Control', 'no-cache');
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.listen(PORT, HOST, () => {
  console.log(`School Budget server listening on http://${HOST}:${PORT}`);
});
