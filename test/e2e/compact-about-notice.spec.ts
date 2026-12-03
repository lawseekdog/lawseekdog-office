import { buildDocx, buildPptx, buildXlsx } from './lib/ooxml';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';

/**
 * Guard 19 + Guard 12: AGPL-3.0 legal and source notices remain reachable in compact embed mode (`ui=compact`)
 * across Word, Sheets, and Slides — both from the top 菜单 dropdown in edit mode and from the statusbar 关于 button
 * in edit and read-only modes.
 */
test.describe('compact embed About & AGPL-3.0 legal notices (guard 12 + guard 19)', () => {
  test.describe.configure({ timeout: 120_000 });

  test('Word edit mode: 菜单 -> 关于文档引擎 opens full legal notice and closes cleanly', async ({
    page,
  }, testInfo) => {
    const ed = await openCompact(page, 'about-edit.docx', buildDocx('合同条款正文'), 'documenteditor');

    // Open via top 菜单 dropdown.
    await ed.locator('#lsw .lsw-btn', { hasText: '菜单' }).first().click();
    const aboutItem = ed.locator('.lsw-menu .lsw-item', { hasText: '关于文档引擎' });
    await expect(aboutItem).toBeVisible();
    await aboutItem.click();

    const panel = ed.locator('#about-menu-panel');
    await expect(panel).toBeVisible();
    await expect(panel.locator('#oo-source-notice')).toBeVisible({ timeout: 30_000 });
    await expect(panel.locator('#oo-source-notice')).toContainText('Ascensio System SIA');
    await expect(panel.locator('#oo-source-notice')).toContainText('WITHOUT ANY WARRANTY');
    await expect(
      panel.locator('#oo-source-notice a[href="https://github.com/lawseekdog/lawseekdog-office"]'),
    ).toBeVisible();
    await expect(panel.locator('#oo-source-notice a[href="/LICENSE"]')).toBeVisible();
    await expect(panel.locator('#oo-source-notice a[href="/NOTICE"]')).toBeVisible();
    await expect(panel.locator('#lsw-about-close')).toBeVisible();
    await expect(ed.locator('#lsw-outline')).toBeHidden();

    await page.screenshot({ path: testInfo.outputPath('compact-about-word-edit.png') });

    await panel.locator('#lsw-about-close').click();
    await expect(panel).toBeHidden();
    await expect(ed.locator('#lsw-outline')).toBeVisible();
  });

  test('Word read-only mode: statusbar 关于 button opens About when toolbar is hidden, Escape closes it', async ({
    page,
  }, testInfo) => {
    const ed = await openCompact(page, 'about-ro.docx', buildDocx('只读合同预览'), 'documenteditor', true);

    const statusAbout = ed.locator('#lsw-about-btn');
    await expect(statusAbout).toBeVisible();
    await statusAbout.click();

    const panel = ed.locator('#about-menu-panel');
    await expect(panel).toBeVisible();
    await expect(panel.locator('#oo-source-notice')).toBeVisible({ timeout: 30_000 });
    await expect(
      panel.locator('#oo-source-notice a[href="https://github.com/lawseekdog/lawseekdog-office"]'),
    ).toBeVisible();

    await page.screenshot({ path: testInfo.outputPath('compact-about-word-readonly.png') });

    await ed.locator('#lsw-about-close').focus();
    await page.keyboard.press('Escape');
    await expect(panel).toBeHidden();
  });

  for (const spec of [
    {
      name: 'about.xlsx',
      app: 'spreadsheeteditor',
      bytes: () => buildXlsx({ rows: [['科目', 100]] }),
      shot: 'compact-about-sheets.png',
    },
    {
      name: 'about.pptx',
      app: 'presentationeditor',
      bytes: () => buildPptx('演示文稿标题'),
      shot: 'compact-about-slides.png',
    },
  ] as const) {
    test(`${spec.name}: statusbar 关于 button opens About cleanly without overlapping edge controls`, async ({
      page,
    }, testInfo) => {
      const ed = await openCompact(page, spec.name, spec.bytes(), spec.app);
      const statusAbout = ed.locator('#lsw-about-btn');
      await expect(statusAbout).toBeVisible();
      await statusAbout.click();

      const panel = ed.locator('#about-menu-panel');
      await expect(panel).toBeVisible();
      await expect(panel.locator('#oo-source-notice')).toBeVisible({ timeout: 30_000 });
      await expect(ed.locator('#lsw-left-collapse')).toBeHidden();

      await page.screenshot({ path: testInfo.outputPath(spec.shot) });

      await panel.locator('#lsw-about-close').click();
      await expect(panel).toBeHidden();
    });
  }
});
