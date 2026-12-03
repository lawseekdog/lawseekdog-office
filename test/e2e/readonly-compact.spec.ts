import type { Page } from '@playwright/test';
import { buildDocx, buildXlsx } from './lib/ooxml';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';

/**
 * A readonly document in the compact embed (guard 19) is read without the toolbar: every control on it edits, and the
 * lawseekdog host shows every Office file it previews read-only in this engine. The lawyer's own toolbar choice is not
 * stored over, and the toolbar comes back when the document is unlocked.
 */
const DOCS = [
  { name: 'read.docx', app: 'documenteditor', bytes: () => buildDocx('read only') },
  { name: 'read.xlsx', app: 'spreadsheeteditor', bytes: () => buildXlsx({ rows: [['read', 1]] }) },
] as const;

const setReadonly = (page: Page, readonly: boolean) =>
  page.evaluate(
    (value) =>
      new Promise<void>((resolve) => {
        const id = `ro-${String(value)}`;
        addEventListener('message', (e) => {
          if ((e.data as { id?: string } | null)?.id === id) resolve();
        });
        (document.getElementById('f') as HTMLIFrameElement).contentWindow!.postMessage(
          { id, type: 'document:set-readonly', payload: { readonly: value } },
          '*',
        );
      }),
    readonly,
  );

test.describe('readonly in the compact embed (guard 19)', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const doc of DOCS) {
    test(`${doc.name}: no toolbar while readonly, the lawyer's toolbar again when unlocked`, async ({ page }) => {
      const ed = await openCompact(page, doc.name, doc.bytes(), doc.app);
      const state = () =>
        ed.evaluate(() => ({
          mode: document.getElementById('lsw')?.dataset.mode,
          readonly: document.body.classList.contains('lsd-compact-readonly'),
          showButton: getComputedStyle(document.getElementById('lsw-show')!).display,
          stored: localStorage.getItem('lsd-compact-toolbar-mode'),
        }));
      const before = await state();
      expect(before.mode).toBe('minimal');

      await setReadonly(page, true);
      await expect.poll(state).toMatchObject({ mode: 'hidden', readonly: true, showButton: 'none' });
      expect((await state()).stored).toBe(before.stored);

      await setReadonly(page, false);
      await expect.poll(state).toMatchObject({ mode: 'minimal', readonly: false });
    });

    test(`${doc.name}: opened readonly, it is read without the toolbar from the start`, async ({ page }) => {
      const ed = await openCompact(page, doc.name, doc.bytes(), doc.app, true);
      await expect
        .poll(() =>
          ed.evaluate(() => ({
            mode: document.getElementById('lsw')?.dataset.mode,
            readonly: document.body.classList.contains('lsd-compact-readonly'),
          })),
        )
        .toEqual({ mode: 'hidden', readonly: true });
    });
  }
});
