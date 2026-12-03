import { expect, test } from './lib/l0';
import { buildDocx, toBase64 } from './lib/ooxml';
import { waitForEditorReady } from './actions/editor';
import { openCompact } from './lib/compact-embed';

/**
 * The embedding page's appearance (`office:theme`): the mounted editor's interface turns dark at once and back, the
 * next document mounts in the chosen theme, and the document page itself stays light.
 */

async function open(page: import('@playwright/test').Page, fileName: string, text: string) {
  await page.evaluate(
    async ({ fileName, b64 }) => {
      await post('document:open-buffer', { fileName, base64: b64, readonly: false });
    },
    { fileName, b64: toBase64(buildDocx(text)) },
  );
  await waitForEditorReady(page);
}

const editorTheme = (page: import('@playwright/test').Page) =>
  page.evaluate(() => {
    const win = window.__ooFrames.find(
      (w) =>
        typeof (w as unknown as { Common?: { UI?: { Themes?: { currentThemeId?: unknown } } } }).Common?.UI?.Themes
          ?.currentThemeId === 'function',
    ) as unknown as {
      Common: { UI: { Themes: { currentThemeId(): string } } };
      uitheme?: { iscontentdark?: boolean };
    } | null;
    return win ? { id: win.Common.UI.Themes.currentThemeId(), contentDark: !!win.uitheme?.iscontentdark } : null;
  });

test.describe('host theme (real editor)', () => {
  test.describe.configure({ timeout: 240_000 });

  test('office:theme drives the editor interface; the page stays light', async ({ page }) => {
    await page.goto('/embed-demo.html');
    await expect(page.locator('#status')).toHaveText('ready', { timeout: 60_000 });
    await open(page, 'theme.docx', 'Party A pays the fee.');
    expect((await editorTheme(page))?.id).not.toBe('theme-dark');

    const dark = await page.evaluate(() => post('office:theme', { theme: 'dark' }));
    expect(dark).toMatchObject({ ok: true, theme: 'dark' });
    await expect.poll(async () => (await editorTheme(page))?.id, { timeout: 15_000 }).toBe('theme-dark');
    expect((await editorTheme(page))?.contentDark).toBe(false);

    await open(page, 'next.docx', 'Party B signs.');
    expect((await editorTheme(page))?.id).toBe('theme-dark');

    await page.evaluate(() => post('office:theme', { theme: 'light' }));
    await expect.poll(async () => (await editorTheme(page))?.id, { timeout: 15_000 }).not.toBe('theme-dark');

    const bad = await page.evaluate(() => post('office:theme', { theme: 'sepia' }));
    expect(bad).toMatchObject({ ok: false, code: 'BAD_ARGUMENT' });
  });

  test('the compact chrome (guard 19) and the canvas turn with the interface', async ({ page }) => {
    const frame = await openCompact(page, 'chrome.docx', buildDocx('Party A pays the fee.'), 'documenteditor');
    const look = () =>
      frame.evaluate(() => {
        const card = document.querySelector('#lsw .lsw-card');
        const skin = (window as unknown as { AscCommon?: { GlobalSkin?: { BackgroundColor?: string } } }).AscCommon
          ?.GlobalSkin;
        return {
          card: card ? getComputedStyle(card).backgroundColor : null,
          canvas: skin?.BackgroundColor ?? null,
          dark: document.body.classList.contains('theme-type-dark'),
        };
      });
    const setTheme = (theme: string) =>
      page.evaluate(
        (theme) =>
          (document.getElementById('f') as HTMLIFrameElement).contentWindow!.postMessage(
            { id: `t-${theme}`, type: 'office:theme', payload: { theme } },
            '*',
          ),
        theme,
      );

    expect(await look()).toMatchObject({ card: 'rgb(255, 255, 255)', canvas: '#F3F5F7', dark: false });
    await setTheme('dark');
    await expect
      .poll(look, { timeout: 15_000 })
      .toMatchObject({ card: 'rgb(42, 43, 47)', canvas: '#1C1D20', dark: true });
    await setTheme('light');
    await expect
      .poll(look, { timeout: 15_000 })
      .toMatchObject({ card: 'rgb(255, 255, 255)', canvas: '#F3F5F7', dark: false });
  });

  test('a stale editor theme from an earlier light mount does not pin the compact embed light', async ({ page }) => {
    // What a browser that used the embed before carries: the editor's own copy of the compact embed's white theme.
    // An init script runs in every frame the page loads, the editor's own included: seed once, before the first.
    await page.addInitScript(() => {
      try {
        if (sessionStorage.getItem('stale-seeded')) return;
        sessionStorage.setItem('stale-seeded', '1');
        localStorage.setItem('ui-theme-id', 'theme-white');
        localStorage.setItem('ui-theme-site-driven', 'theme-white');
      } catch {
        /* storage may be unavailable */
      }
    });
    const frame = await openCompact(
      page,
      'stale.docx',
      buildDocx('Party A pays the fee.'),
      'documenteditor',
      false,
      '&theme=dark',
    );
    const theme = () =>
      frame.evaluate(() =>
        (
          window as unknown as { Common: { UI: { Themes: { currentThemeId(): string } } } }
        ).Common.UI.Themes.currentThemeId(),
      );
    expect(await theme()).toBe('theme-dark');
    await page.evaluate(() =>
      (document.getElementById('f') as HTMLIFrameElement).contentWindow!.postMessage(
        { id: 't-light', type: 'office:theme', payload: { theme: 'light' } },
        '*',
      ),
    );
    // Back to the theme the compact embed mounts in, not the classic one.
    await expect.poll(theme, { timeout: 15_000 }).toBe('theme-white');
  });
});
