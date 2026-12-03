import { afterEach, describe, expect, it, vi } from 'vitest';
import { handleOfficeMessage, setOfficePoster } from '../../lib/lawseekdog/host';
import { isSiteDark, resetHostThemeForTests, resolveEditorUiTheme } from '../../lib/editor-theme';

const html = document.documentElement;

afterEach(() => {
  resetHostThemeForTests();
  html.removeAttribute('data-ran-theme');
  html.removeAttribute('theme');
  for (const k of ['ran-theme', 'ui-theme-id', 'ui-theme-site-driven']) window.localStorage.removeItem(k);
});

describe('office:theme', () => {
  it("makes the embedding page's appearance the site's, over this origin's stored intent", async () => {
    const post = vi.fn();
    setOfficePoster(post);
    window.localStorage.setItem('ran-theme', 'light');
    await handleOfficeMessage('office:theme', { theme: 'dark' }, 't1');
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, theme: 'dark' }, 't1');
    expect(html.getAttribute('data-ran-theme')).toBe('dark');
    expect(isSiteDark()).toBe(true);
    expect(resolveEditorUiTheme('theme-classic-light')).toBe('theme-dark');

    await handleOfficeMessage('office:theme', { theme: 'light' }, 't2');
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, theme: 'light' }, 't2');
    expect(resolveEditorUiTheme('theme-classic-light')).toBe('theme-classic-light');
  });

  it('rejects anything but light or dark and leaves the appearance alone', async () => {
    const post = vi.fn();
    setOfficePoster(post);
    html.setAttribute('data-ran-theme', 'light');
    await handleOfficeMessage('office:theme', { theme: 'system' }, 't3');
    expect(post).toHaveBeenCalledWith(
      'office:result',
      expect.objectContaining({ ok: false, code: 'BAD_ARGUMENT' }),
      't3',
    );
    expect(html.getAttribute('data-ran-theme')).toBe('light');
  });
});

describe('editor.html boot', () => {
  it('applies ?theme= before the stored intent', async () => {
    const { readFileSync } = await import('node:fs');
    const { resolve } = await import('node:path');
    const page = readFileSync(resolve(process.cwd(), 'editor.html'), 'utf8');
    const script = /<script>\s*(try \{[\s\S]*?ran-theme[\s\S]*?\} catch \(e\) \{\})\s*<\/script>/.exec(page)?.[1];
    expect(script).toBeTruthy();
    window.localStorage.setItem('ran-theme', 'light');
    window.history.replaceState(null, '', '/editor?embed=1&theme=dark');
    new Function(script!)();
    expect(html.getAttribute('data-ran-theme')).toBe('dark');
    window.history.replaceState(null, '', '/editor?embed=1');
    html.removeAttribute('data-ran-theme');
    new Function(script!)();
    expect(html.getAttribute('data-ran-theme')).toBe('light');
  });
});

describe('a stale editor theme from an earlier mount', () => {
  it('does not pin the embedded editor light once the host sets dark (the compact embed resolves twice per mount)', async () => {
    // An earlier light mount of the compact embed left the editor's own copy of the theme behind.
    window.localStorage.setItem('ui-theme-id', 'theme-white');
    window.localStorage.setItem('ui-theme-site-driven', 'theme-white');
    const post = vi.fn();
    setOfficePoster(post);
    await handleOfficeMessage('office:theme', { theme: 'dark' }, 't4');
    // onlyoffice-editor.ts resolves the classic default, then the compact embed's white one, for the same mount.
    resolveEditorUiTheme('theme-classic-light');
    expect(resolveEditorUiTheme('theme-white')).toBe('theme-dark');
    // The vendor boots from this key before its frame parameter: it must hold what we pass.
    expect(window.localStorage.getItem('ui-theme-id')).toBe('theme-dark');
  });
});
