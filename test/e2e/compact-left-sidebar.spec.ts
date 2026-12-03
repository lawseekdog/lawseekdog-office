import { buildDocx, buildPptx, buildXlsx } from './lib/ooxml';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';

/**
 * Guard 19 unified left-sidebar chrome across Word, Slides, and Sheets:
 * - Collapsed navigation tabs (`大纲` in Word, `幻灯片` in Slides) sit vertically on the left edge.
 * - Expanded panels never waste a dedicated 40px `.tool-menu-btns` icon column; the collapse control sits cleanly on
 *   the panel edge (and Word's panel header close button continues to collapse the panel too).
 */
test.describe('unified left sidebar and vertical edge tabs (guard 19)', () => {
  test.describe.configure({ timeout: 120_000 });

  test('Word (.docx): vertical 大纲 tab, no 40px icon rail when expanded, collapses via edge handle or header close', async ({
    page,
  }, testInfo) => {
    const docx = buildDocx(
      '正文内容',
      [
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>一、诉讼请求</w:t></w:r></w:p>',
        '<w:p><w:r><w:t>请求依法判令被告支付合同款项。</w:t></w:r></w:p>',
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>二、事实与理由</w:t></w:r></w:p>',
        '<w:p><w:r><w:t>双方于2025年签署设备采购合同。</w:t></w:r></w:p>',
      ].join(''),
    );
    const ed = await openCompact(page, 'outline.docx', docx, 'documenteditor');

    const collapsed = await ed.evaluate(() => {
      const outline = document.getElementById('lsw-outline')!;
      const collapse = document.getElementById('lsw-left-collapse')!;
      const leftMenu = document.getElementById('left-menu')!;
      const editor = document.getElementById('editor-container')!;
      const r = outline.getBoundingClientRect();
      return {
        text: outline.textContent?.trim(),
        writingMode: getComputedStyle(outline).writingMode,
        vertical: r.height > r.width,
        tabLeft: Math.round(r.left),
        tabWidth: Math.round(r.width),
        leftMenuWidth: Math.round(leftMenu.getBoundingClientRect().width),
        editorLeft: Math.round(editor.getBoundingClientRect().left),
        collapseDisplay: getComputedStyle(collapse).display,
      };
    });
    expect(collapsed.text).toBe('大纲');
    expect(collapsed.writingMode).toBe('vertical-rl');
    expect(collapsed.vertical).toBe(true);
    expect(collapsed.tabLeft).toBe(0);
    expect(collapsed.tabWidth).toBeLessThanOrEqual(30);
    expect(collapsed.leftMenuWidth).toBe(0);
    expect(collapsed.editorLeft).toBe(0);
    expect(collapsed.collapseDisplay).toBe('none');

    await page.screenshot({ path: testInfo.outputPath('word-collapsed.png') });

    await ed.locator('#lsw-outline').click();
    await expect
      .poll(() =>
        ed.evaluate(() => {
          const nav = document.getElementById('left-panel-navigation');
          const rail = document.querySelector<HTMLElement>('#left-menu .tool-menu-btns');
          const collapse = document.getElementById('lsw-left-collapse');
          const outline = document.getElementById('lsw-outline');
          const leftMenu = document.getElementById('left-menu');
          return {
            navWidth: Math.round(nav?.getBoundingClientRect().width ?? 0),
            navLeft: Math.round(nav?.getBoundingClientRect().left ?? 999),
            railRight: Math.round(rail?.getBoundingClientRect().right ?? 999),
            outlineDisplay: outline ? getComputedStyle(outline).display : '',
            collapseDisplay: collapse ? getComputedStyle(collapse).display : '',
            collapseLeft: Math.round(collapse?.getBoundingClientRect().left ?? -1),
            menuRight: Math.round(leftMenu?.getBoundingClientRect().right ?? -2),
          };
        }),
      )
      .toMatchObject({
        outlineDisplay: 'none',
        collapseDisplay: 'flex',
      });

    const expanded = await ed.evaluate(() => {
      const nav = document.getElementById('left-panel-navigation')!;
      const rail = document.querySelector<HTMLElement>('#left-menu .tool-menu-btns')!;
      const collapse = document.getElementById('lsw-left-collapse')!;
      const navRect = nav.getBoundingClientRect();
      return {
        navWidth: Math.round(navRect.width),
        navLeft: Math.round(navRect.left),
        navRight: Math.round(navRect.right),
        railRight: Math.round(rail.getBoundingClientRect().right),
        collapseLeft: Math.round(collapse.getBoundingClientRect().left),
      };
    });
    expect(expanded.navWidth).toBeGreaterThan(180);
    expect(expanded.navLeft).toBeLessThanOrEqual(16);
    expect(expanded.railRight).toBeLessThanOrEqual(0);
    expect(Math.abs(expanded.collapseLeft - expanded.navRight)).toBeLessThanOrEqual(2);

    await page.screenshot({ path: testInfo.outputPath('word-expanded.png') });

    // Collapse via the unified edge handle.
    await ed.locator('#lsw-left-collapse').click();
    await expect
      .poll(() =>
        ed.evaluate(() => ({
          leftMenuWidth: Math.round(document.getElementById('left-menu')!.getBoundingClientRect().width),
          editorLeft: Math.round(document.getElementById('editor-container')!.getBoundingClientRect().left),
          outlineDisplay: getComputedStyle(document.getElementById('lsw-outline')!).display,
          collapseDisplay: getComputedStyle(document.getElementById('lsw-left-collapse')!).display,
        })),
      )
      .toEqual({
        leftMenuWidth: 0,
        editorLeft: 0,
        outlineDisplay: 'flex',
        collapseDisplay: 'none',
      });

    // Re-open and collapse via the panel's own header close button.
    await ed.locator('#lsw-outline').click();
    await expect.poll(() => ed.evaluate(() => document.body.classList.contains('lsd-compact-outline-open'))).toBe(true);
    await ed.locator('#navigation-btn-close button').click();
    await expect
      .poll(() =>
        ed.evaluate(() => ({
          open: document.body.classList.contains('lsd-compact-outline-open'),
          leftMenuWidth: Math.round(document.getElementById('left-menu')!.getBoundingClientRect().width),
        })),
      )
      .toEqual({ open: false, leftMenuWidth: 0 });
  });

  test('Slides (.pptx): no 40px icon rail, thumbnails collapse to vertical 幻灯片 tab and expand cleanly', async ({
    page,
  }, testInfo) => {
    const ed = await openCompact(page, 'deck.pptx', buildPptx('案件汇报演示稿'), 'presentationeditor');

    await expect
      .poll(() =>
        ed.evaluate(() => {
          const thumbs = document.getElementById('id_panel_thumbnails') ?? document.getElementById('id_thumbnails');
          const collapse = document.getElementById('lsw-left-collapse');
          return {
            thumbsWidth: Math.round(thumbs?.getBoundingClientRect().width ?? 0),
            collapseDisplay: collapse ? getComputedStyle(collapse).display : '',
          };
        }),
      )
      .toMatchObject({ collapseDisplay: 'flex' });

    const initial = await ed.evaluate(() => {
      const leftMenu = document.getElementById('left-menu')!;
      const rail = document.querySelector<HTMLElement>('#left-menu .tool-menu-btns')!;
      const editor = document.getElementById('editor-container')!;
      const thumbs = (document.getElementById('id_panel_thumbnails') ?? document.getElementById('id_thumbnails'))!;
      const collapse = document.getElementById('lsw-left-collapse')!;
      const tab = document.getElementById('lsw-thumbs-tab')!;
      const tr = thumbs.getBoundingClientRect();
      return {
        leftMenuWidth: Math.round(leftMenu.getBoundingClientRect().width),
        railRight: Math.round(rail.getBoundingClientRect().right),
        editorLeft: Math.round(editor.getBoundingClientRect().left),
        thumbsLeft: Math.round(tr.left),
        thumbsRight: Math.round(tr.right),
        thumbsWidth: Math.round(tr.width),
        collapseLeft: Math.round(collapse.getBoundingClientRect().left),
        tabDisplay: getComputedStyle(tab).display,
      };
    });
    expect(initial.leftMenuWidth).toBe(0);
    expect(initial.railRight).toBeLessThanOrEqual(0);
    expect(initial.editorLeft).toBe(0);
    expect(initial.thumbsLeft).toBeLessThanOrEqual(2);
    expect(initial.thumbsWidth).toBeGreaterThan(80);
    expect(Math.abs(initial.collapseLeft - initial.thumbsRight)).toBeLessThanOrEqual(2);
    expect(initial.tabDisplay).toBe('none');

    await page.screenshot({ path: testInfo.outputPath('slides-expanded.png') });

    // Collapse thumbnails via edge handle -> vertical 幻灯片 tab appears at left edge.
    await ed.locator('#lsw-left-collapse').click();
    await expect
      .poll(() =>
        ed.evaluate(() => {
          const thumbs = document.getElementById('id_panel_thumbnails') ?? document.getElementById('id_thumbnails');
          const tab = document.getElementById('lsw-thumbs-tab')!;
          const collapse = document.getElementById('lsw-left-collapse')!;
          const r = tab.getBoundingClientRect();
          return {
            thumbsWidth: Math.round(thumbs?.getBoundingClientRect().width ?? 0),
            tabDisplay: getComputedStyle(tab).display,
            tabText: tab.textContent?.trim(),
            writingMode: getComputedStyle(tab).writingMode,
            vertical: r.height > r.width,
            collapseDisplay: getComputedStyle(collapse).display,
          };
        }),
      )
      .toMatchObject({
        thumbsWidth: 0,
        tabDisplay: 'flex',
        tabText: '幻灯片',
        writingMode: 'vertical-rl',
        vertical: true,
        collapseDisplay: 'none',
      });

    await page.screenshot({ path: testInfo.outputPath('slides-collapsed.png') });

    // Expand thumbnails back via vertical tab.
    await ed.locator('#lsw-thumbs-tab').click();
    await expect
      .poll(() =>
        ed.evaluate(() => {
          const thumbs = document.getElementById('id_panel_thumbnails') ?? document.getElementById('id_thumbnails');
          return {
            thumbsWidth: Math.round(thumbs?.getBoundingClientRect().width ?? 0),
            tabDisplay: getComputedStyle(document.getElementById('lsw-thumbs-tab')!).display,
            collapseDisplay: getComputedStyle(document.getElementById('lsw-left-collapse')!).display,
          };
        }),
      )
      .toMatchObject({
        tabDisplay: 'none',
        collapseDisplay: 'flex',
      });
  });

  test('Sheets (.xlsx): zero left rail and clean full-width grid', async ({ page }, testInfo) => {
    const ed = await openCompact(
      page,
      'sheet.xlsx',
      buildXlsx({
        rows: [
          ['项目', '金额'],
          ['货款', 12000],
        ],
      }),
      'spreadsheeteditor',
    );

    const state = await ed.evaluate(() => ({
      leftMenuWidth: Math.round(document.getElementById('left-menu')!.getBoundingClientRect().width),
      outline: document.getElementById('lsw-outline'),
      thumbsTab: document.getElementById('lsw-thumbs-tab'),
      collapseDisplay: getComputedStyle(document.getElementById('lsw-left-collapse')!).display,
    }));
    expect(state.leftMenuWidth).toBe(0);
    expect(state.outline).toBeNull();
    expect(state.thumbsTab).toBeNull();
    expect(state.collapseDisplay).toBe('none');

    await page.screenshot({ path: testInfo.outputPath('sheets-default.png') });
  });
});
