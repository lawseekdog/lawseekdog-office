#!/usr/bin/env node
// Publish dist/ to a COS bucket served at its own origin. The engine is served from the root of its origin:
// x2t's worker and the service worker use root paths.
//
//   TENCENTCLOUD_SECRET_ID=… TENCENTCLOUD_SECRET_KEY=… node bin/publish-cos.mjs \
//     --bucket my-office-bucket-<APPID> --region ap-guangzhou --origin https://office.example.com [--dist dist] [--dry-run]
//
// COS serves an object as it is stored, so what a host (Cloudflare Pages, _headers) would do per request is done here per
// object:
//   - Cache-Control from dist/_headers (hashed assets and fonts immutable; everything else revalidates through its ETag);
//   - text and catalog files stored gzip-compressed with Content-Encoding: gzip (COS does not compress); x2t.wasm.br is
//     already brotli and is declared so, its type left as application/octet-stream (see CLAUDE.md: the .br name and the
//     missing Content-Type rule are load-bearing);
//   - `editor` (no extension) holds editor.html, the address the embedding host opens (`<origin>/editor?embed=1…`).
// Every object records the sha256 of its source bytes (x-cos-meta-sha256); a re-run uploads only what changed. Entry
// points (the HTML and sw.js) go last, so a new page never names an asset that is not there yet. Nothing is deleted:
// earlier hashed assets stay for pages still open.
import { createHash, createHmac } from 'node:crypto';
import { readFileSync, readdirSync, statSync } from 'node:fs';
import path from 'node:path';
import { gzipSync } from 'node:zlib';

const argument = (name, fallback) => {
  const at = process.argv.indexOf(`--${name}`);
  if (at === -1) {
    if (fallback !== undefined) return fallback;
    throw new Error(`--${name} is required`);
  }
  return process.argv[at + 1];
};
const bucket = argument('bucket');
const region = argument('region');
const origin = argument('origin').replace(/\/+$/u, '');
const dist = path.resolve(argument('dist', 'dist'));
const dryRun = process.argv.includes('--dry-run');
if (!/^[a-z0-9-]+-\d+$/u.test(bucket)) throw new Error(`--bucket must be <name>-<APPID>; received ${bucket}`);
if (!/^[a-z]+-[a-z]+$/u.test(region)) throw new Error(`--region must be a COS region; received ${region}`);
const secretId = process.env.TENCENTCLOUD_SECRET_ID;
const secretKey = process.env.TENCENTCLOUD_SECRET_KEY;
if (!dryRun && (!secretId || !secretKey))
  throw new Error('TENCENTCLOUD_SECRET_ID and TENCENTCLOUD_SECRET_KEY must be set');
const host = `${bucket}.cos.${region}.myqcloud.com`;

/**
 * COS XML API request signature (q-sign-algorithm=sha1), signing only the host header. The path signed is the object's
 * key as it is (`/05_green leaf.pptx`); the request line carries it percent-encoded.
 */
function cosAuthorization(method, objectPath) {
  const now = Math.floor(Date.now() / 1000);
  const keyTime = `${now - 60};${now + 3600}`;
  const signKey = createHmac('sha1', secretKey).update(keyTime).digest('hex');
  const httpString = `${method.toLowerCase()}\n${objectPath}\n\nhost=${encodeURIComponent(host.toLowerCase())}\n`;
  const stringToSign = `sha1\n${keyTime}\n${createHash('sha1').update(httpString).digest('hex')}\n`;
  const signature = createHmac('sha1', signKey).update(stringToSign).digest('hex');
  return `q-sign-algorithm=sha1&q-ak=${secretId}&q-sign-time=${keyTime}&q-key-time=${keyTime}&q-header-list=host&q-url-param-list=&q-signature=${signature}`;
}

// ---- _headers: the Cache-Control a path gets ---------------------------------------------------------------------
const cacheRules = [];
{
  let pattern = null;
  for (const raw of readFileSync(path.join(dist, '_headers'), 'utf8').split('\n')) {
    if (raw.startsWith('#') || raw.trim() === '') continue;
    if (!/^\s/u.test(raw)) {
      pattern = raw.trim();
      continue;
    }
    const match = /^\s+Cache-Control:\s*(.+)$/iu.exec(raw);
    if (pattern && match) cacheRules.push([pattern, match[1].trim()]);
  }
}
const globToRegExp = (glob) =>
  new RegExp(
    `^${glob
      .split('*')
      .map((part) => part.replace(/[.+?^${}()|[\]\\]/gu, '\\$&'))
      .join('.*')}$`,
    'u',
  );
const cacheControlFor = (urlPath) => {
  for (const [pattern, value] of cacheRules) if (globToRegExp(pattern).test(urlPath)) return value;
  return 'no-cache';
};

const TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.ico': 'image/x-icon',
  '.webp': 'image/webp',
  '.woff2': 'font/woff2',
  '.woff': 'font/woff',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.wasm': 'application/wasm',
  '.txt': 'text/plain; charset=utf-8',
  '.md': 'text/markdown; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
  '.webmanifest': 'application/manifest+json',
  '.map': 'application/json',
  '.pdf': 'application/pdf',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};
const COMPRESSIBLE = new Set([
  '.html',
  '.js',
  '.mjs',
  '.css',
  '.json',
  '.svg',
  '.txt',
  '.md',
  '.xml',
  '.map',
  '.webmanifest',
  '.wasm',
  '.ttf',
  '.otf',
  '.ico',
  '.bin',
]);

/** The objects to store: [key, source file, headers]. */
function plan() {
  const objects = [];
  const walk = (dir) => {
    for (const name of readdirSync(dir)) {
      const file = path.join(dir, name);
      if (statSync(file).isDirectory()) walk(file);
      else objects.push(file);
    }
  };
  walk(dist);
  const out = [];
  for (const file of objects) {
    const rel = path.relative(dist, file).split(path.sep).join('/');
    if (rel === '_headers' || rel === '_redirects') continue;
    const keys = rel === 'editor.html' ? [rel, 'editor'] : rel === 'history.html' ? [rel, 'history'] : [rel];
    for (const key of keys) {
      const urlPath = `/${key}`;
      const ext = path.extname(key).toLowerCase();
      const headers = { 'Cache-Control': cacheControlFor(urlPath) };
      let encoding = null;
      if (key.endsWith('.wasm.br')) {
        headers['Content-Type'] = 'application/octet-stream';
        encoding = 'br';
      } else if (key.startsWith('fonts/')) {
        headers['Content-Type'] = 'font/ttf';
        encoding = 'gzip';
      } else {
        headers['Content-Type'] =
          key === 'editor' || key === 'history' ? TYPES['.html'] : (TYPES[ext] ?? 'application/octet-stream');
        if (COMPRESSIBLE.has(ext) || key === 'editor' || key === 'history') encoding = 'gzip';
      }
      const entry = /(^|\/)(index|editor|history)(\.html)?$|^sw\.js$|\.html$/u.test(key);
      out.push({ key, file, headers, encoding, entry });
    }
  }
  // Entry points last.
  return [...out.filter((o) => !o.entry), ...out.filter((o) => o.entry)];
}

/** fetch with retries on a network failure (mainland to Hong Kong drops connections) and on 5xx / 429. */
async function request(url, init, label) {
  for (let attempt = 1; ; attempt += 1) {
    try {
      const response = await fetch(url, { ...init, signal: AbortSignal.timeout(180_000) });
      if (response.ok || attempt >= 6 || (response.status < 500 && response.status !== 429)) return response;
    } catch (error) {
      if (attempt >= 6)
        throw new Error(`publish_cos_network_failed:${label}:${error?.cause?.code ?? error?.message ?? error}`);
    }
    await new Promise((resolve) => setTimeout(resolve, Math.min(30_000, 1000 * 2 ** attempt)));
  }
}

async function head(key) {
  const objectPath = `/${encodeURI(key)}`;
  // Signed afresh on every try: the signature carries its own time window.
  const response = await request(
    `https://${host}${objectPath}`,
    {
      method: 'HEAD',
      get headers() {
        return { Authorization: cosAuthorization('HEAD', `/${key}`) };
      },
    },
    `head:${key}`,
  );
  return response.ok ? response.headers.get('x-cos-meta-sha256') : null;
}

async function put(object) {
  const source = readFileSync(object.file);
  const sha256 = createHash('sha256').update(source).digest('hex');
  if ((await head(object.key)) === sha256) return { skipped: true, bytes: 0 };
  let body = source;
  const headers = { ...object.headers, 'x-cos-meta-sha256': sha256 };
  if (object.encoding === 'gzip') {
    const zipped = gzipSync(source, { level: 9 });
    // Only when it pays: a store of already-compressed bytes (png, fonts that do not shrink) stays as it is.
    if (zipped.length < source.length * 0.95) {
      body = zipped;
      headers['Content-Encoding'] = 'gzip';
    }
  } else if (object.encoding === 'br') {
    headers['Content-Encoding'] = 'br';
  }
  const objectPath = `/${encodeURI(object.key)}`;
  const response = await request(
    `https://${host}${objectPath}`,
    {
      method: 'PUT',
      get headers() {
        return { ...headers, Authorization: cosAuthorization('PUT', `/${object.key}`) };
      },
      body,
    },
    `put:${object.key}`,
  );
  if (!response.ok)
    throw new Error(
      `publish_cos_upload_failed:${object.key}:${response.status}:${(await response.text()).slice(0, 200)}`,
    );
  return { skipped: false, bytes: body.length };
}

const objects = plan();
console.log(`publish_cos bucket=${bucket} objects=${objects.length} origin=${origin}${dryRun ? ' (dry run)' : ''}`);
if (dryRun) {
  for (const o of objects.filter((x) =>
    /^(editor|sw\.js|fonts\/282|sdkjs\/common\/wasm\/x2t\/x2t\.wasm\.br|web-apps\/apps\/api\/documents\/api\.js)$/u.test(
      x.key,
    ),
  ))
    console.log(o.key, JSON.stringify(o.headers), o.encoding ?? '-');
  process.exit(0);
}
let uploaded = 0;
let skipped = 0;
let bytes = 0;
const queue = objects.filter((o) => !o.entry);
const run = async () => {
  for (let o = queue.shift(); o; o = queue.shift()) {
    const result = await put(o);
    if (result.skipped) skipped += 1;
    else {
      uploaded += 1;
      bytes += result.bytes;
    }
    if ((uploaded + skipped) % 200 === 0)
      console.log(
        `publish_cos progress ${uploaded + skipped}/${objects.length} uploaded=${uploaded} MB=${(bytes / 1048576).toFixed(1)}`,
      );
  }
};
await Promise.all(Array.from({ length: 8 }, run));
for (const o of objects.filter((x) => x.entry)) {
  const result = await put(o);
  if (result.skipped) skipped += 1;
  else {
    uploaded += 1;
    bytes += result.bytes;
  }
}
console.log(`publish_cos uploaded=${uploaded} skipped=${skipped} MB=${(bytes / 1048576).toFixed(1)}`);

// Read the entry back through the public origin.
const check = await fetch(`${origin}/editor?embed=1`, { headers: { 'Cache-Control': 'no-cache' } });
const text = await check.text();
if (!check.ok || !text.includes('<html')) throw new Error(`publish_cos_editor_not_served:${check.status}`);
console.log(`publish_cos_ready ${origin}/editor (content-type ${check.headers.get('content-type')})`);
