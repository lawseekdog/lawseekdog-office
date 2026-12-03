import { buildDocx, buildXlsx } from './lib/ooxml';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';

/**
 * Cmd/Ctrl+S in the embedded editor saves where the host keeps the file. The engine's own save had no host request to
 * answer, so it downloaded the file to the lawyer's disk ("保存到本地" on a keyboard save in the desktop app). Guard 19
 * hands the shortcut to the host as `office:save-requested` instead.
 */
const DOCS = [
  { name: 'save.docx', app: 'documenteditor', bytes: () => buildDocx('save shortcut') },
  { name: 'save.xlsx', app: 'spreadsheeteditor', bytes: () => buildXlsx({ rows: [['save', 1]] }) },
] as const;

test.describe('the save shortcut in the embedded editor goes to the host (guard 19)', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const doc of DOCS) {
    test(`${doc.name}: Cmd/Ctrl+S posts office:save-requested and downloads nothing`, async ({ page }) => {
      const ed = await openCompact(page, doc.name, doc.bytes(), doc.app);
      const downloads: string[] = [];
      page.on('download', (d) => downloads.push(d.suggestedFilename()));
      // Focus the document the way a lawyer does: a click into it.
      const canvas = ed.locator(doc.app === 'spreadsheeteditor' ? '#ws-canvas-overlay' : '#id_viewer_overlay');
      await canvas.click({ position: { x: 200, y: 120 }, force: true });
      await page.keyboard.press('ControlOrMeta+s');
      await expect
        .poll(() =>
          page.evaluate(
            () =>
              (window as unknown as { __engineMessages: { type?: string }[] }).__engineMessages.filter(
                (m) => m?.type === 'office:save-requested',
              ).length,
          ),
        )
        .toBe(1);
      await page.waitForTimeout(3000);
      expect(downloads).toEqual([]);
    });
  }
});
