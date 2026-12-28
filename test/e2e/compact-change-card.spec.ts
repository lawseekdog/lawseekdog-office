import type { Frame, Page } from '@playwright/test';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';
import { buildDocx } from './lib/ooxml';

/**
 * The card of a tracked change stands beside the text, as in Word, and never on it, while the page stays in the middle of
 * the view (guard: markup-area). The change is far down the document, so its card must not lose the place either.
 */
const change = (id: number, text: string) =>
  `<w:p><w:r><w:t>Fee </w:t></w:r><w:ins w:id="${id}" w:author="Reviewer" w:date="2026-01-23T09:17:00Z"><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;
const contract = () =>
  buildDocx('', change(1, 'due') + '<w:p><w:r><w:t>Unchanged</w:t></w:r></w:p>'.repeat(90) + change(2, 'late'));

const post = (page: Page, id: string, type: string, payload: object) =>
  page.evaluate(
    ([id, type, payload]) =>
      new Promise<any>((resolve) => {
        addEventListener('message', (e) => {
          if (e.data?.id === id) resolve(e.data.payload);
        });
        (document.getElementById('f') as HTMLIFrameElement).contentWindow!.postMessage({ id, type, payload }, '*');
      }),
    [id, type, payload] as const,
  );

const look = (frame: Frame) =>
  frame.evaluate(() => {
    const control = (window as any).Asc.editor.WordControl;
    const page = control.m_oDrawingDocument.m_arrPages[Math.max(0, control.m_oDrawingDocument.m_lDrawingFirst)];
    const px = ((96 / 25.4) * control.m_nZoomValue) / 100;
    const from = document.getElementById('id_viewer')!.getBoundingClientRect().left;
    const card = document.getElementById('id-popover');
    const box = card?.getBoundingClientRect();
    return {
      shown: !!card && box!.width > 0 && getComputedStyle(card).visibility === 'visible',
      left: box?.left ?? 0,
      right: box?.right ?? 0,
      text: [
        from + page.drawingPage.left + page.margin_left * px,
        from + page.drawingPage.left + page.margin_right * px,
      ],
      /** How far the page stands from the middle of the view. */
      off: Math.abs(
        (page.drawingPage.left + page.drawingPage.right) / 2 -
          control.m_oEditor.HtmlElement.getBoundingClientRect().width / 2,
      ),
      view: from + control.m_oEditor.HtmlElement.getBoundingClientRect().width,
      scrollY: control.m_dScrollY,
    };
  });

async function showLast(page: Page) {
  const { changes } = await post(page, 'list', 'office:revisions', {});
  expect(await post(page, 'show', 'office:revision-show', { id: changes.at(-1).id })).toMatchObject({ ok: true });
}

test.describe('the card of a tracked change (compact chrome)', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const width of [1400, 900, 820])
    test(`stands right of the text at ${width} px, with the text whole`, async ({ page }) => {
      await page.setViewportSize({ width, height: 800 });
      const frame = await openCompact(page, 'changes.docx', contract(), 'documenteditor');
      await expect.poll(async () => (await look(frame)).off).toBeLessThan(3);
      await showLast(page);
      await expect.poll(async () => (await look(frame)).scrollY).toBeGreaterThan(500);
      // The card grows into its place and a narrow view makes way for it: judged once both have come to rest.
      await expect
        .poll(async () => {
          const at = await look(frame);
          return {
            shown: at.shown,
            besideText: at.left >= at.text[1],
            inView: at.right <= at.view,
            textWhole: at.text[0] >= 0,
          };
        })
        .toEqual({ shown: true, besideText: true, inView: true, textWhole: true });
      if (width === 1400) expect((await look(frame)).off).toBeLessThan(3);
      // Away from the change the card closes and the page is back in the middle.
      await frame.evaluate(() => (window as any).Asc.editor.WordControl.m_oLogicDocument.MoveCursorToStartPos(false));
      await frame.evaluate(() =>
        (window as any).Asc.editor.WordControl.m_oLogicDocument.Document_UpdateInterfaceState(),
      );
      await expect.poll(async () => (await look(frame)).off).toBeLessThan(3);
    });

  test('does not open over the text where there is no room for both', async ({ page }) => {
    await page.setViewportSize({ width: 640, height: 800 });
    const frame = await openCompact(page, 'changes.docx', contract(), 'documenteditor');
    await showLast(page);
    await expect.poll(async () => (await look(frame)).scrollY).toBeGreaterThan(500);
    expect((await look(frame)).shown).toBe(false);
  });
});
