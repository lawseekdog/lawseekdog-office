#!/usr/bin/env node
// Publish dist/ to a COS bucket served at its own origin. The engine is served from the root of its origin:
// x2t's worker and the service worker use root paths.
//
//   TENCENTCLOUD_SECRET_ID=… TENCENTCLOUD_SECRET_KEY=… node bin/publish-cos.mjs \
//     --bucket my-office-bucket-<APPID> --region ap-guangzhou --origin https://office.example.com \
//     [--dist dist] [--embed-only --embed-origins "https://*.example.com"] [--site-title "Document Engine"] [--host-url https://app.example.com] \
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
//     `--embed-origins` states the VITE_ALLOWED_EMBED_ORIGINS the build must have been made with: a build without it
//     answers any page that embeds it, and nothing else shows the difference.
//   - With `--prune`, stale non-hashed objects no longer in the publish plan are deleted from the bucket after entry
//     points finish uploading (`assets/*` hashed bundles are never pruned so open tabs keep working).
// Every object records the sha256 of its source bytes (x-cos-meta-sha256); a re-run uploads only what changed. Entry
// points (the HTML and sw.js) go last, so a new page never names an asset that is not there yet.
import { createHash, createHmac } from 'node:crypto';
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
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
const embedOrigins = embedOnly ? argument('embed-origins').trim() : '';
const prune = process.argv.includes('--prune');
const dryRun = process.argv.includes('--dry-run');
const purgeCdn = !process.argv.includes('--no-purge-cdn');
const siteTitle = argument('site-title', 'Document Engine');
const hostUrl = argument('host-url', '').trim();
const hostLabel = argument('host-label', '前往主应用').trim();
const sourceRepo = 'https://github.com/lawseekdog/lawseekdog-office';
const identityFile = path.join(dist, 'build-identity.json');
const revision = existsSync(identityFile) ? JSON.parse(readFileSync(identityFile, 'utf8')).revision : '';
const sourceUrl = argument(
  'source-url',
  /^(?:[0-9a-f]{40}|[0-9a-f]{64})$/u.test(revision) ? sourceRepo + '/tree/' + revision : sourceRepo,
).trim();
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

// The editor loads both root catalogs even when no plugins or themes are configured.
const EMBED_EDITOR_CATALOGS = new Set(['plugins.json', 'themes.json']);
const EMBED_ONLY_ROOT_FILES = new Set([
  ...EMBED_EDITOR_CATALOGS,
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
  const safeHostLabel = escapeHtml(hostLabel);
  const hostLink = safeHost
    ? `<div class="actions"><a class="primary" href="${safeHost}" rel="noopener noreferrer">${safeHostLabel}<span class="arrow" aria-hidden="true">↗</span></a></div>`
    : '';
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="robots" content="noindex, nofollow" />
  <link rel="icon" type="image/svg+xml" href="/icons/document-light.svg" />
  <title>${title}</title>
  <style>
    :root {
      color-scheme: light dark;
      --bg: #f5f7fa;
      --card: #ffffff;
      --ink: #171a1f;
      --muted: #5c6472;
      --subtle: #7c8594;
      --line: rgba(23, 26, 31, 0.1);
      --badge-bg: rgba(13, 97, 242, 0.08);
      --badge-ink: #0d61f2;
      --accent: #0d61f2;
      --accent-hover: #0a53d1;
      --shadow: 0 10px 30px rgba(15, 23, 42, 0.06), 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    @media (prefers-color-scheme: dark) {
      :root {
        --bg: #131519;
        --card: #1d2026;
        --ink: #eef1f6;
        --muted: #9da6b5;
        --subtle: #7c8594;
        --line: rgba(255, 255, 255, 0.11);
        --badge-bg: rgba(77, 141, 255, 0.14);
        --badge-ink: #7aaaff;
        --accent: #3b82f6;
        --accent-hover: #2563eb;
        --shadow: 0 12px 32px rgba(0, 0, 0, 0.35);
      }
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      display: grid;
      place-items: center;
      padding: 24px;
      background: var(--bg);
      color: var(--ink);
      font: 14px/1.65 -apple-system, BlinkMacSystemFont, "PingFang SC", "Helvetica Neue", "Segoe UI", sans-serif;
      -webkit-font-smoothing: antialiased;
    }
    main {
      width: 100%;
      max-width: 520px;
      padding: 32px 32px 26px;
      background: var(--card);
      border: 1px solid var(--line);
      border-radius: 16px;
      box-shadow: var(--shadow);
    }
    .head {
      display: flex;
      align-items: center;
      gap: 12px;
      margin-bottom: 18px;
    }
    .mark {
      width: 40px;
      height: 40px;
      flex: 0 0 auto;
      display: grid;
      place-items: center;
      border-radius: 10px;
      background: var(--badge-bg);
      color: var(--badge-ink);
    }
    .title-group { min-width: 0; }
    h1 {
      margin: 0;
      font-size: 19px;
      font-weight: 600;
      line-height: 1.3;
      letter-spacing: -0.01em;
    }
    .pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      margin-top: 4px;
      font-size: 12px;
      line-height: 1.2;
      color: var(--subtle);
    }
    .pill::before {
      content: "";
      width: 6px;
      height: 6px;
      border-radius: 50%;
      background: #16a34a;
    }
    p { margin: 0 0 8px; color: var(--muted); }
    p.en { margin-bottom: 0; font-size: 13px; color: var(--subtle); }
    .actions { margin-top: 22px; }
    a { color: var(--accent); text-decoration: none; }
    a:hover { text-decoration: underline; }
    a.primary {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      height: 38px;
      padding: 0 16px;
      border-radius: 8px;
      background: var(--accent);
      color: #fff;
      font-weight: 500;
      text-decoration: none;
      transition: background-color 140ms ease;
    }
    a.primary:hover { background: var(--accent-hover); text-decoration: none; }
    a.primary:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
    .arrow { font-size: 13px; opacity: 0.9; }
    footer {
      margin-top: 24px;
      padding-top: 16px;
      border-top: 1px solid var(--line);
      font-size: 12px;
      line-height: 1.6;
      color: var(--subtle);
    }
    .links {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 8px;
      margin-bottom: 10px;
      font-size: 12.5px;
    }
    .links .sep { color: var(--line); user-select: none; }
    footer .tm { margin-top: 6px; }
  </style>
</head>
<body>
  <main>
    <div class="head">
      <div class="mark" aria-hidden="true">
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
          <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
          <polyline points="14 2 14 8 20 8"/>
          <line x1="8" y1="13" x2="16" y2="13"/>
          <line x1="8" y1="17" x2="13" y2="17"/>
        </svg>
      </div>
      <div class="title-group">
        <h1>${title}</h1>
        <div class="pill">Embedded Runtime · AGPL-3.0</div>
      </div>
    </div>
    <p>该域名仅用于文档编辑器运行时嵌入服务，不提供独立的公开站点。</p>
    <p class="en">This origin hosts the embedded browser document engine runtime.</p>
    ${hostLink}
    <footer>
      <div class="links">
        <a href="${safeSource}" target="_blank" rel="noopener noreferrer">开源代码（AGPL-3.0）</a>
        <span class="sep" aria-hidden="true">·</span>
        <a href="/LICENSE" target="_blank" rel="noopener noreferrer">LICENSE</a>
        <span class="sep" aria-hidden="true">·</span>
        <a href="/NOTICE" target="_blank" rel="noopener noreferrer">NOTICE</a>
      </div>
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
        // COS serves objects verbatim regardless of Accept-Encoding; keep JS/CSS gzip-compressed (never pre-compressed
        // brotli) so corporate inspection proxies that strip `br` from Accept-Encoding never fail to decode sdkjs/web-apps.
        if (COMPRESSIBLE.has(ext) || key === 'editor' || key === 'history') {
          encoding = 'gzip';
        }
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
    ? {
        sha256: response.headers.get('x-cos-meta-sha256'),
        contentType: response.headers.get('content-type'),
        cacheControl: response.headers.get('cache-control'),
        contentEncoding: response.headers.get('content-encoding'),
      }
    : null;
}

const normalizeHeader = (value) =>
  (value ?? '')
    .split(',')
    .map((part) => part.trim().toLowerCase())
    .filter(Boolean)
    .sort()
    .join(',');

async function put(object) {
  const source = object.content ?? readFileSync(object.file);
  const sha256 = createHash('sha256').update(source).digest('hex');
  const existing = await head(object.key);
  const expectedEncoding = object.encoding === 'br' ? 'br' : object.encoding === 'gzip' ? 'gzip' : null;
  if (
    existing?.sha256 === sha256 &&
    existing?.contentType === object.headers['Content-Type'] &&
    normalizeHeader(existing?.cacheControl) === normalizeHeader(object.headers['Cache-Control']) &&
    (existing?.contentEncoding ?? null) === expectedEncoding
  ) {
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
  if (
    existing?.sha256 === sha256 &&
    existing?.contentType === headers['Content-Type'] &&
    normalizeHeader(existing?.cacheControl) === normalizeHeader(headers['Cache-Control']) &&
    (existing?.contentEncoding ?? null) === (headers['Content-Encoding'] ?? null)
  ) {
    return { skipped: true, bytes: 0 };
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
if (embedOnly) {
  for (const key of EMBED_EDITOR_CATALOGS) {
    if (!plannedKeys.has(key)) throw new Error(`publish_cos_missing_editor_catalog:${key}`);
  }
  const built = objects.some(
    ({ key, file }) => /^assets\/.+\.js$/u.test(key) && readFileSync(file, 'utf8').includes(embedOrigins),
  );
  if (!embedOrigins || !built) throw new Error(`publish_cos_embed_origins_not_built:${embedOrigins}`);
}
console.log(
  `publish_cos bucket=${bucket} objects=${objects.length} excluded=${excluded} embedOnly=${embedOnly} prune=${prune} origin=${origin}${dryRun ? ' (dry run)' : ''}`,
);
if (dryRun) {
  for (const o of objects.filter(
    (x) =>
      EMBED_EDITOR_CATALOGS.has(x.key) ||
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
async function purgeCdnUrls(keys) {
  const targets = [...new Set(keys)].filter(
    (key) => key.startsWith('sdkjs/') || key.startsWith('web-apps/') || EMBED_EDITOR_CATALOGS.has(key),
  );
  if (!purgeCdn || !targets.length || !/^https:\/\/[^/]+$/iu.test(origin)) return;
  const cdnHost = 'cdn.tencentcloudapi.com';
  const service = 'cdn';
  const action = 'PurgeUrlsCache';
  const version = '2018-06-06';
  const taskIds = [];
  for (let i = 0; i < targets.length; i += 100) {
    const urls = targets.slice(i, i + 100).map((key) => `${origin}/${encodeURI(key)}`);
    const payload = JSON.stringify({ Urls: urls });
    const ts = Math.floor(Date.now() / 1000);
    const date = new Date(ts * 1000).toISOString().slice(0, 10);
    const ct = 'application/json; charset=utf-8';
    const canonicalHeaders = `content-type:${ct}\nhost:${cdnHost}\nx-tc-action:${action.toLowerCase()}\n`;
    const signedHeaders = 'content-type;host;x-tc-action';
    const hashedPayload = createHash('sha256').update(payload).digest('hex');
    const canonicalRequest = `POST\n/\n\n${canonicalHeaders}\n${signedHeaders}\n${hashedPayload}`;
    const scope = `${date}/${service}/tc3_request`;
    const stringToSign = `TC3-HMAC-SHA256\n${ts}\n${scope}\n${createHash('sha256').update(canonicalRequest).digest('hex')}`;
    const sign = (key, msg) => createHmac('sha256', key).update(msg).digest();
    const sig = createHmac('sha256', sign(sign(sign(`TC3${secretKey}`, date), service), 'tc3_request'))
      .update(stringToSign)
      .digest('hex');
    const authorization = `TC3-HMAC-SHA256 Credential=${secretId}/${scope}, SignedHeaders=${signedHeaders}, Signature=${sig}`;
    const response = await request(
      `https://${cdnHost}/`,
      {
        method: 'POST',
        headers: {
          Authorization: authorization,
          'Content-Type': ct,
          Host: cdnHost,
          'X-TC-Action': action,
          'X-TC-Timestamp': String(ts),
          'X-TC-Version': version,
        },
        body: payload,
      },
      `cdn_purge:${i}`,
    );
    const json = await response.json();
    if (!response.ok || json?.Response?.Error) {
      throw new Error(`publish_cos_cdn_purge_failed:${JSON.stringify(json?.Response?.Error ?? response.status)}`);
    }
    if (json?.Response?.TaskId) taskIds.push(json.Response.TaskId);
  }
  console.log(`publish_cos cdn_purged=${targets.length} tasks=${taskIds.join(',')}`);
}

let uploaded = 0;
let skipped = 0;
let bytes = 0;
const mutatedKeys = [];
const queue = objects.filter((o) => !o.entry);
const run = async () => {
  for (let o = queue.shift(); o; o = queue.shift()) {
    const result = await put(o);
    if (result.skipped) skipped += 1;
    else {
      uploaded += 1;
      bytes += result.bytes;
      mutatedKeys.push(o.key);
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
    mutatedKeys.push(o.key);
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
      mutatedKeys.push(key);
    }
  };
  await Promise.all(Array.from({ length: 8 }, delWorker));
  console.log(`publish_cos pruned=${deleted}`);
}

await purgeCdnUrls(mutatedKeys);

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
