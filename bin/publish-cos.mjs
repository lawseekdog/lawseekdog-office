#!/usr/bin/env node
// Publish dist/ to a COS bucket served at its own origin. The engine is served from the root of its origin:
// x2t's worker and the service worker use root paths.
//
//   TENCENTCLOUD_SECRET_ID=… TENCENTCLOUD_SECRET_KEY=… node bin/publish-cos.mjs \
//     --bucket my-office-bucket-<APPID> --region ap-guangzhou --origin https://office.example.com \
//     [--dist dist] [--embed-only] [--site-title "Document Engine"] [--host-url https://app.example.com] \
//     [--source-url https://github.com/lawseekdog/lawseekdog-office] [--prune] [--dry-run]
//
// COS serves an object as it is stored, so what a host (Cloudflare Pages, _headers) would do per request is done here per
// object:
//   - Cache-Control from dist/_headers (hashed assets and fonts immutable; everything else revalidates through its ETag);
//   - text and catalog files stored gzip-compressed with Content-Encoding: gzip (COS does not compress); x2t.wasm.br is
//     already brotli and is declared so, its type left as application/octet-stream (see CLAUDE.md: the .br name and the
//     missing Content-Type rule are load-bearing);
//   - `editor` (no extension) holds editor.html, the address the embedding host opens (`<origin>/editor?embed=1…`).
//   - With `--embed-only`, upstream marketing/SEO pages are omitted, `index.html` is replaced with a minimal 200 OK
//     embedded-engine license notice (keeping Service Worker `./` precaching intact), and `robots.txt` disallows crawling.
//   - With `--prune`, stale non-hashed objects no longer in the publish plan are deleted from the bucket after entry
//     points finish uploading (`assets/*` hashed bundles are never pruned so open tabs keep working).
// Every object records the sha256 of its source bytes (x-cos-meta-sha256); a re-run uploads only what changed. Entry
// points (the HTML and sw.js) go last, so a new page never names an asset that is not there yet.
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
const embedOnly = process.argv.includes('--embed-only');
const prune = process.argv.includes('--prune');
const dryRun = process.argv.includes('--dry-run');
const siteTitle = argument('site-title', 'Document Engine');
const hostUrl = argument('host-url', '').trim();
const sourceUrl = argument('source-url', 'https://github.com/lawseekdog/lawseekdog-office').trim();
if (!/^[a-z0-9-]+-\d+$/u.test(bucket)) throw new Error(`--bucket must be <name>-<APPID>; received ${bucket}`);
if (!/^[a-z]+-[a-z]+$/u.test(region)) throw new Error(`--region must be a COS region; received ${region}`);
const secretId = process.env.TENCENTCLOUD_SECRET_ID;
const secretKey = process.env.TENCENTCLOUD_SECRET_KEY;
if (!dryRun && (!secretId || !secretKey))
  throw new Error('TENCENTCLOUD_SECRET_ID and TENCENTCLOUD_SECRET_KEY must be set');
const host = `${bucket}.cos.${region}.myqcloud.com`;

const rfc3986Encode = (value) =>
  encodeURIComponent(String(value)).replace(/[!'()*]/gu, (ch) => `%${ch.charCodeAt(0).toString(16).toUpperCase()}`);

const escapeHtml = (value) =>
  String(value).replace(/&/gu, '&amp;').replace(/</gu, '&lt;').replace(/>/gu, '&gt;').replace(/"/gu, '&quot;');

const unescapeXml = (value) =>
  String(value)
    .replace(/&lt;/gu, '<')
    .replace(/&gt;/gu, '>')
    .replace(/&quot;/gu, '"')
    .replace(/&apos;/gu, "'")
    .replace(/&amp;/gu, '&');

/**
 * COS XML API request signature (q-sign-algorithm=sha1), signing the host header and any query parameters.
 * The path signed is the object's key as it is (`/05_green leaf.pptx`); the request line carries it percent-encoded.
 */
function cosAuthorization(method, objectPath, query = {}) {
  const now = Math.floor(Date.now() / 1000);
  const keyTime = `${now - 60};${now + 3600}`;
  const signKey = createHmac('sha1', secretKey).update(keyTime).digest('hex');
  const params = Object.entries(query)
    .map(([k, v]) => [rfc3986Encode(k.toLowerCase()), rfc3986Encode(v)])
    .sort(([a], [b]) => a.localeCompare(b));
  const urlParamList = params.map(([k]) => k).join(';');
  const httpParams = params.map(([k, v]) => `${k}=${v}`).join('&');
  const httpString = `${method.toLowerCase()}\n${objectPath}\n${httpParams}\nhost=${encodeURIComponent(host.toLowerCase())}\n`;
  const stringToSign = `sha1\n${keyTime}\n${createHash('sha1').update(httpString).digest('hex')}\n`;
  const signature = createHmac('sha1', signKey).update(stringToSign).digest('hex');
  return `q-sign-algorithm=sha1&q-ak=${secretId}&q-sign-time=${keyTime}&q-key-time=${keyTime}&q-header-list=host&q-url-param-list=${urlParamList}&q-signature=${signature}`;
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

const EMBED_ONLY_ROOT_FILES = new Set([
  'editor.html',
  'manifest.json',
  'theme-presentation.js',
  'sw.js',
  'sw-register.js',
  'document_editor_service_worker.js',
  'build-identity.json',
  'app-tokens.css',
  'LICENSE',
  'NOTICE',
]);
const EMBED_ONLY_PREFIXES = [
  'assets/',
  'fonts/',
  'ran-fonts/',
  'ranui-iife/',
  'libs/',
  'icons/',
  'sdkjs/',
  'web-apps/',
  'licenses/',
];
const isEmbedOnlyDistFile = (rel) =>
  EMBED_ONLY_ROOT_FILES.has(rel) ||
  /^ran-tokens\.[^/]+\.css$/u.test(rel) ||
  EMBED_ONLY_PREFIXES.some((prefix) => rel.startsWith(prefix));

function renderEmbedIndexHtml() {
  const title = escapeHtml(siteTitle);
  const safeSource = escapeHtml(sourceUrl);
  const safeHost = hostUrl ? escapeHtml(hostUrl) : '';
  const hostLink = safeHost ? `<a class="primary" href="${safeHost}" rel="noopener noreferrer">前往主应用</a>` : '';
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="robots" content="noindex, nofollow" />
  <title>${title}</title>
  <style>
    :root { color-scheme: light dark; --bg: #f6f7f9; --card: #ffffff; --ink: #181a1f; --muted: #5a6270; --line: rgba(24,26,31,0.12); --accent: #0d61f2; }
    @media (prefers-color-scheme: dark) {
      :root { --bg: #15171a; --card: #1f2228; --ink: #eef1f5; --muted: #9aa3b2; --line: rgba(255,255,255,0.14); --accent: #4d8dff; }
    }
    * { box-sizing: border-box; }
    body { margin: 0; min-height: 100vh; display: grid; place-items: center; padding: 24px; background: var(--bg); color: var(--ink); font: 14px/1.6 -apple-system, BlinkMacSystemFont, "PingFang SC", "Segoe UI", sans-serif; }
    main { width: 100%; max-width: 560px; padding: 28px; background: var(--card); border: 1px solid var(--line); border-radius: 12px; }
    h1 { margin: 0 0 8px; font-size: 20px; line-height: 1.3; }
    p { margin: 0 0 14px; color: var(--muted); }
    .actions { display: flex; flex-wrap: wrap; gap: 10px; margin: 18px 0 20px; }
    a { color: var(--accent); text-decoration: none; }
    a:hover { text-decoration: underline; }
    a.primary { display: inline-flex; align-items: center; height: 34px; padding: 0 14px; border-radius: 6px; background: var(--accent); color: #fff; font-weight: 500; text-decoration: none; }
    a.secondary { display: inline-flex; align-items: center; height: 34px; padding: 0 12px; border-radius: 6px; border: 1px solid var(--line); color: var(--ink); text-decoration: none; }
    footer { padding-top: 14px; border-top: 1px solid var(--line); font-size: 12px; color: var(--muted); }
    footer .tm { margin-top: 6px; }
  </style>
</head>
<body>
  <main>
    <h1>${title}</h1>
    <p>该域名仅用于文档编辑器运行时嵌入服务，不提供独立的公开站点。</p>
    <p>This origin hosts the embedded browser document engine runtime.</p>
    <div class="actions">
      ${hostLink}
      <a class="secondary" href="${safeSource}" target="_blank" rel="noopener noreferrer">开源代码（AGPL-3.0）</a>
      <a class="secondary" href="/LICENSE" target="_blank" rel="noopener noreferrer">LICENSE</a>
      <a class="secondary" href="/NOTICE" target="_blank" rel="noopener noreferrer">NOTICE</a>
    </div>
    <footer>
      <div>This modified editor engine is distributed under the GNU Affero General Public License v3.0 (AGPL-3.0), WITHOUT ANY WARRANTY.</div>
      <div class="tm">ONLYOFFICE is a trademark of Ascensio System SIA. This service is not an official ONLYOFFICE product and is not affiliated with, sponsored by, or endorsed by Ascensio System SIA.</div>
    </footer>
  </main>
</body>
</html>
`;
}

const EMBED_ROBOTS_TXT = 'User-agent: *\nDisallow: /\n';

/** The objects to store: { key, file?, content?, headers, encoding, entry }. */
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
  let excluded = 0;
  for (const file of objects) {
    const rel = path.relative(dist, file).split(path.sep).join('/');
    if (rel === '_headers' || rel === '_redirects') continue;
    if (embedOnly && !isEmbedOnlyDistFile(rel)) {
      excluded += 1;
      continue;
    }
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
      } else if (key === 'LICENSE' || key === 'NOTICE') {
        headers['Content-Type'] = TYPES['.txt'];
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
  if (embedOnly) {
    out.push({
      key: 'robots.txt',
      content: Buffer.from(EMBED_ROBOTS_TXT, 'utf8'),
      headers: { 'Cache-Control': 'no-cache', 'Content-Type': TYPES['.txt'] },
      encoding: null,
      entry: false,
    });
    out.push({
      key: 'index.html',
      content: Buffer.from(renderEmbedIndexHtml(), 'utf8'),
      headers: { 'Cache-Control': 'no-cache', 'Content-Type': TYPES['.html'] },
      encoding: 'gzip',
      entry: true,
    });
  }
  // Entry points last.
  return {
    objects: [...out.filter((o) => !o.entry), ...out.filter((o) => o.entry)],
    excluded,
  };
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
  return response.ok
    ? { sha256: response.headers.get('x-cos-meta-sha256'), contentType: response.headers.get('content-type') }
    : null;
}

async function put(object) {
  const source = object.content ?? readFileSync(object.file);
  const sha256 = createHash('sha256').update(source).digest('hex');
  const existing = await head(object.key);
  if (existing?.sha256 === sha256 && existing?.contentType === object.headers['Content-Type']) {
    return { skipped: true, bytes: 0 };
  }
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

async function listBucketKeys() {
  const keys = [];
  let token = null;
  for (;;) {
    const query = { 'list-type': '2', 'max-keys': '1000', ...(token ? { 'continuation-token': token } : {}) };
    const qs = Object.entries(query)
      .map(([k, v]) => `${rfc3986Encode(k)}=${rfc3986Encode(v)}`)
      .join('&');
    const response = await request(
      `https://${host}/?${qs}`,
      {
        method: 'GET',
        get headers() {
          return { Authorization: cosAuthorization('GET', '/', query) };
        },
      },
      `list:${keys.length}`,
    );
    if (!response.ok)
      throw new Error(`publish_cos_list_failed:${response.status}:${(await response.text()).slice(0, 200)}`);
    const xml = await response.text();
    for (const match of xml.matchAll(/<Key>([\s\S]*?)<\/Key>/gu)) {
      keys.push(unescapeXml(match[1]));
    }
    const truncated = /<IsTruncated>true<\/IsTruncated>/iu.test(xml);
    const nextMatch = /<NextContinuationToken>([\s\S]*?)<\/NextContinuationToken>/u.exec(xml);
    if (!truncated || !nextMatch) break;
    token = unescapeXml(nextMatch[1]);
  }
  return keys;
}

async function removeObject(key) {
  const objectPath = `/${encodeURI(key)}`;
  const response = await request(
    `https://${host}${objectPath}`,
    {
      method: 'DELETE',
      get headers() {
        return { Authorization: cosAuthorization('DELETE', `/${key}`) };
      },
    },
    `delete:${key}`,
  );
  if (!response.ok && response.status !== 404)
    throw new Error(`publish_cos_delete_failed:${key}:${response.status}:${(await response.text()).slice(0, 200)}`);
}

const { objects, excluded } = plan();
const plannedKeys = new Set(objects.map((o) => o.key));
console.log(
  `publish_cos bucket=${bucket} objects=${objects.length} excluded=${excluded} embedOnly=${embedOnly} prune=${prune} origin=${origin}${dryRun ? ' (dry run)' : ''}`,
);
if (dryRun) {
  for (const o of objects.filter((x) =>
    /^(index\.html|robots\.txt|LICENSE|NOTICE|editor|sw\.js|fonts\/282|sdkjs\/common\/wasm\/x2t\/x2t\.wasm\.br|web-apps\/apps\/api\/documents\/api\.js)$/u.test(
      x.key,
    ),
  ))
    console.log(o.key, JSON.stringify(o.headers), o.encoding ?? '-');
  if (prune && secretId && secretKey) {
    const existing = await listBucketKeys();
    const stale = existing.filter((key) => !plannedKeys.has(key) && !key.startsWith('assets/'));
    console.log(`publish_cos prune preview stale=${stale.length}`);
    for (const key of stale.slice(0, 40)) console.log(`  delete ${key}`);
    if (stale.length > 40) console.log(`  ... and ${stale.length - 40} more`);
  }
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

if (prune) {
  const existing = await listBucketKeys();
  const stale = existing.filter((key) => !plannedKeys.has(key) && !key.startsWith('assets/'));
  let deleted = 0;
  const delQueue = [...stale];
  const delWorker = async () => {
    for (let key = delQueue.shift(); key; key = delQueue.shift()) {
      await removeObject(key);
      deleted += 1;
    }
  };
  await Promise.all(Array.from({ length: 8 }, delWorker));
  console.log(`publish_cos pruned=${deleted}`);
}

// Read the entry back through the public origin.
const check = await fetch(`${origin}/editor?embed=1`, { headers: { 'Cache-Control': 'no-cache' } });
const text = await check.text();
if (!check.ok || !text.includes('<html')) throw new Error(`publish_cos_editor_not_served:${check.status}`);
console.log(`publish_cos_ready ${origin}/editor (content-type ${check.headers.get('content-type')})`);
if (embedOnly) {
  const rootCheck = await fetch(`${origin}/`, { headers: { 'Cache-Control': 'no-cache' } });
  const rootText = await rootCheck.text();
  if (!rootCheck.ok || !rootText.includes('AGPL-3.0'))
    throw new Error(`publish_cos_index_not_served:${rootCheck.status}`);
  console.log(`publish_cos_root_ready ${origin}/ (status ${rootCheck.status})`);
}
