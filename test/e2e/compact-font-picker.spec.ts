import { buildDocx, buildPptx, buildXlsx } from './lib/ooxml';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';

/**
 * Guard 19's font field opens a compact text font list: a note when the document names fonts the catalog
 * only stands in for, a search box, the document's fonts, then every font -- as text. The vendor's list it replaces
 * drew each name as a bitmap tile (soft on a screen whose scale is not the tile's) inside a dropdown our toolbar card
 * clipped to one row in the spreadsheet ribbon.
 */
const DOCS = [
  { name: 'picker.xlsx', app: 'spreadsheeteditor', bytes: () => buildXlsx({ rows: [['font', 1]] }) },
  { name: 'picker.docx', app: 'documenteditor', bytes: () => buildDocx('font picker') },
  { name: 'picker.pptx', app: 'presentationeditor', bytes: () => buildPptx('font picker') },
] as const;

test.describe('the embedded font field opens a compact font list (guard 19)', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const doc of DOCS) {
    test(`${doc.name}: text rows, not clipped, search applies the font, missing fonts listed`, async ({
      page,
      context,
    }) => {
      // The spreadsheet ribbon is where the vendor list was clipped to a row.
      await context.addInitScript(() => {
        try {
          localStorage.setItem('lsd-compact-toolbar-mode', 'ribbon');
        } catch {
          /* storage may be unavailable */
        }
      });
      const ed = await openCompact(page, doc.name, doc.bytes(), doc.app);
      if (doc.app === 'presentationeditor') {
        // A slide's font field is live only with text selected.
        await ed.evaluate(() => {
          const api = (window as unknown as { Asc: { editor: Record<string, (...a: unknown[]) => unknown> } }).Asc
            .editor;
          const ld = (api.WordControl as unknown as { m_oLogicDocument: Record<string, () => void> }).m_oLogicDocument;
          ld.SelectAll?.();
        });
        await expect
          .poll(() => ed.evaluate(() => document.querySelector<HTMLElement>('#lsw .lsw-field')?.dataset.off))
          .toBe('false');
      }
      const field = ed.locator('#lsw .lsw-field').first();
      await field.click();

      const box = ed.locator('.lsw-font');
      await expect(box).toBeVisible();
      const geometry = await box.evaluate((el) => {
        const r = el.getBoundingClientRect();
        return { top: r.top, bottom: r.bottom, height: r.height, vh: document.documentElement.clientHeight };
      });
      expect(geometry.height).toBeGreaterThan(240);
      expect(geometry.bottom).toBeLessThanOrEqual(geometry.vh);
      await expect(box.locator('.lsw-font-head')).toHaveText(['已使用字体', '所有字体']);
      await expect(box.locator('.lsw-font-row[data-on="true"]').first()).toBeVisible();
      await expect(box.locator('canvas, img')).toHaveCount(0);
      // One row per name a lawyer reads, though the catalog carries 黑体 as SimHei and as 黑体.
      const all = await box.locator('.lsw-font-row').allTextContents();
      const listed = all.slice(all.indexOf('宋体'));
      expect(listed.filter((t) => t === '黑体')).toHaveLength(1);

      await ed.locator('.lsw-font-search input').fill('黑体');
      await expect(box.locator('.lsw-font-row[data-active="true"]')).toHaveText('黑体');
      await ed.locator('.lsw-font-search input').press('Enter');
      await expect(box).toHaveCount(0);
      await expect(field).toHaveText('黑体');

      // The document now names SimHei, which the catalog renders with Noto Sans SC: a missing font.
      await field.click();
      await ed.locator('.lsw-font-note a').click();
      const dialog = ed.locator('.lsw-dialog');
      await expect(dialog).toContainText('缺失字体列表');
      await expect(dialog.locator('tr', { hasText: '黑体' })).toContainText('思源黑体');
      await dialog.locator('.lsw-dialog-ok').click();
      await expect(dialog).toHaveCount(0);
    });
  }
});
