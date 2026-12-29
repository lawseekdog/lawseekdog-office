import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

/**
 * Inlines the tiny render/parser-blocking shell assets (`theme-presentation.js` and `app-tokens.css`) into the built
 * `editor.html` so opening an embedded or standalone editor avoids two serial `no-cache` round-trips before JS boots.
 * Must run BEFORE `bin/editor-csp.mjs` so the inlined bootstrap script's exact SHA-256 hash is stamped into the CSP.
 */
export function inlineEditorShellHtml(html, themeJs, appTokensCss) {
  let out = html;
  const safeJs = themeJs.replace(/<\/script>/gi, '<\\/script>').trim();
  const safeCss = appTokensCss.replace(/<\/style>/gi, '<\\/style>').trim();
  out = out.replace(
    /<script\b[^>]*\bsrc=["']\.?\/theme-presentation\.js["'][^>]*><\/script>/i,
    () => `<script>\n${safeJs}\n</script>`,
  );
  out = out.replace(
    /<link\b[^>]*\bhref=["']\.?\/app-tokens\.css["'][^>]*\/?>/i,
    () => `<style>\n${safeCss}\n</style>`,
  );
  return out;
}

export async function inlineEditorShell(directory) {
  const editorPath = join(directory, 'editor.html');
  const [html, themeJs, appTokensCss] = await Promise.all([
    readFile(editorPath, 'utf8'),
    readFile(join(directory, 'theme-presentation.js'), 'utf8'),
    readFile(join(directory, 'app-tokens.css'), 'utf8'),
  ]);
  const updated = inlineEditorShellHtml(html, themeJs, appTokensCss);
  if (updated !== html) {
    await writeFile(editorPath, updated);
  }
}

if (process.argv[1]?.endsWith('/inline-editor-shell.mjs')) {
  await inlineEditorShell(process.argv[2] ?? 'dist');
}
