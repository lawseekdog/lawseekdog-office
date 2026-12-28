import type { Frame, Page } from '@playwright/test';
import { expect, test } from './lib/l0';
import { openCompact } from './lib/compact-embed';
import { buildDocx } from './lib/ooxml';

/**
 * The A4 page stays fitted to the viewport width (never shrunk or shifted aside for cards), and an open tracked-change
 * or comment card stands strictly outside the right edge of the A4 page in a horizontally scrollable markup area.
 */
const change = (id: number, text: string) =>
  `<w:p><w:r><w:t>Fee </w:t></w:r><w:ins w:id="${id}" w:author="Reviewer" w:date="2026-01-23T09:17:00Z"><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;
const insertedParagraph = (paraId: number, textId: number, text: string) =>
  `<w:p><w:pPr><w:rPr><w:ins w:id="${paraId}" w:author="Reviewer" w:date="2026-01-23T09:17:00Z"/></w:rPr></w:pPr><w:ins w:id="${textId}" w:author="Reviewer" w:date="2026-01-23T09:17:00Z"><w:r><w:t>${text}</w:t></w:r></w:ins></w:p>`;
const contract = () =>
  buildDocx('', change(1, 'due') + '<w:p><w:r><w:t>Unchanged</w:t></w:r></w:p>'.repeat(90) + change(2, 'late'));
const insertedClauseContract = () =>
  buildDocx(
    '',
    '<w:p><w:r><w:t>First clause stands unchanged.</w:t></w:r></w:p>' +
      insertedParagraph(10, 11, 'Second clause was inserted as a whole tracked paragraph.') +
      insertedParagraph(12, 13, 'Third clause was also inserted right below it.') +
      '<w:p><w:r><w:t>Signatures follow below.</w:t></w:r></w:p>',
  );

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
    const viewer = document.getElementById('id_viewer')!.getBoundingClientRect();
    const card = document.getElementById('id-popover');
    const winBox = card?.closest<HTMLElement>('.asc-window')?.getBoundingClientRect();
    const box = winBox ?? card?.getBoundingClientRect();
    return {
      zoom: control.m_nZoomValue,
      zoomType: control.m_nZoomType,
      shown: !!card && (box?.width ?? 0) > 0 && getComputedStyle(card).display !== 'none',
      cardLeft: box?.left ?? 0,
      cardRight: box?.right ?? 0,
      pageLeft: viewer.left + page.drawingPage.left,
      pageRight: viewer.left + page.drawingPage.right,
      viewerLeft: viewer.left,
      viewerRight: viewer.right,
      scrollX: control.m_dScrollX,
      maxScrollX: control.m_dScrollX_max,
      horScrollVisible: !!control.m_bIsHorScrollVisible,
      off: Math.abs(
        (page.drawingPage.left + page.drawingPage.right) / 2 -
          control.m_oEditor.HtmlElement.getBoundingClientRect().width / 2,
      ),
      scrollY: control.m_dScrollY,
    };
  });

async function showLast(page: Page) {
  const { changes } = await post(page, 'list', 'office:revisions', {});
  expect(await post(page, 'show', 'office:revision-show', { id: changes.at(-1).id })).toMatchObject({ ok: true });
}

test.describe('fit-to-width A4 page with right-side scrollable markup card (compact chrome)', () => {
  test.describe.configure({ timeout: 120_000 });

  for (const width of [1047, 820, 640])
    test(`keeps the full A4 page fitted to ${width} px and scrolls sideways to reveal the card outside A4`, async ({
      page,
    }) => {
      await page.setViewportSize({ width, height: 800 });
      const frame = await openCompact(page, 'changes.docx', contract(), 'documenteditor');

      // Initial state: whole A4 page fits cleanly inside the viewport, centered with zero clipping.
      await expect
        .poll(async () => {
          const at = await look(frame);
          return {
            fitToWidth: at.zoomType === 1,
            centred: at.off < 3,
            pageWhole: at.pageLeft >= at.viewerLeft && at.pageRight <= at.viewerRight,
            noHorScroll: !at.horScrollVisible,
          };
        })
        .toEqual({ fitToWidth: true, centred: true, pageWhole: true, noHorScroll: true });

      const baseZoom = (await look(frame)).zoom;

      // Open the tracked change card far down the document: A4 zoom & centered position stay untouched!
      await showLast(page);
      await expect.poll(async () => (await look(frame)).scrollY).toBeGreaterThan(500);
      await expect
        .poll(async () => {
          const at = await look(frame);
          return {
            shown: at.shown,
            sameZoom: at.zoom === baseZoom,
            centred: at.off < 3,
            pageWhole: at.pageLeft >= at.viewerLeft && at.pageRight <= at.viewerRight,
            outsideA4: at.cardLeft >= at.pageRight + 8,
            canScrollRight: at.horScrollVisible && at.maxScrollX > 150,
            scrollStillAtZero: at.scrollX === 0,
          };
        })
        .toEqual({
          shown: true,
          sameZoom: true,
          centred: true,
          pageWhole: true,
          outsideA4: true,
          canScrollRight: true,
          scrollStillAtZero: true,
        });

      // Scrolling right brings the entire card into the viewport while staying strictly outside the A4 page.
      await frame.evaluate(() => {
        const control = (window as any).Asc.editor.WordControl;
        control.m_oScrollHorApi.scrollToX(control.m_dScrollX_max);
      });
      await expect
        .poll(async () => {
          const at = await look(frame);
          return {
            outsideA4: at.cardLeft >= at.pageRight + 8,
            cardInView: at.cardLeft >= at.viewerLeft && at.cardRight <= at.viewerRight,
          };
        })
        .toEqual({ outsideA4: true, cardInView: true });

      // Moving away closes the card, hides the horizontal scrollbar, and returns the centered A4 page.
      await frame.evaluate(() => (window as any).Asc.editor.WordControl.m_oLogicDocument.MoveCursorToStartPos(false));
      await frame.evaluate(() =>
        (window as any).Asc.editor.WordControl.m_oLogicDocument.Document_UpdateInterfaceState(),
      );
      await expect
        .poll(async () => {
          const at = await look(frame);
          return { noHorScroll: !at.horScrollVisible, scrollReset: at.scrollX === 0, centred: at.off < 3 };
        })
        .toEqual({ noHorScroll: true, scrollReset: true, centred: true });
    });

  test('hides trailing tracked pilcrows, merges redundant paragraph-inserted card items, and draws a dashed connector line', async ({
    page,
  }, testInfo) => {
    await page.setViewportSize({ width: 1047, height: 800 });
    const frame = await openCompact(page, 'inserted-clause.docx', insertedClauseContract(), 'documenteditor');

    // Guard suppresses non-printing pilcrow drawing on tracked paragraphs while ShowParaMarks is off.
    await expect
      .poll(() =>
        frame.evaluate(() => ({
          patched: Boolean((window as any).__ooReviewParaMarksPatched),
          showMarks: Boolean((window as any).Asc?.editor?.get_ShowParaMarks?.()),
        })),
      )
      .toEqual({ patched: true, showMarks: false });

    // Open the first inserted paragraph's tracked change.
    const { changes } = await post(page, 'list-inserted', 'office:revisions', {});
    const firstTextChange = changes.find((item: { text?: string }) => item.text?.includes('Second clause'));
    expect(firstTextChange).toBeDefined();
    expect(await post(page, 'show-inserted', 'office:revision-show', { id: firstTextChange.id })).toMatchObject({
      ok: true,
    });

    // Scroll right so the card and dashed connector line are both completely visible.
    await expect.poll(async () => (await look(frame)).horScrollVisible).toBe(true);
    await frame.evaluate(() => {
      const control = (window as any).Asc.editor.WordControl;
      control.m_oScrollHorApi.scrollToX(control.m_dScrollX_max);
    });

    const cardState = await expect
      .poll(() =>
        frame.evaluate(() => {
          const items = [...document.querySelectorAll<HTMLElement>('#id-review-popover .user-comment-item')].filter(
            (el) => getComputedStyle(el).display !== 'none',
          );
          const svg = document.getElementById('lsw-markup-connector') as SVGSVGElement | null;
          const path = svg?.querySelector<SVGPathElement>('[data-lsw-connector="line"]');
          const dot = svg?.querySelector<SVGCircleElement>('[data-lsw-connector="dot"]');
          return {
            itemCount: items.length,
            texts: items.map((el) => el.innerText.trim()),
            connectorVisible: !!svg && getComputedStyle(svg).display !== 'none',
            pathD: path?.getAttribute('d') ?? '',
            dotCx: Number(dot?.getAttribute('cx') ?? 0),
          };
        }),
      )
      .toMatchObject({
        itemCount: 1,
        connectorVisible: true,
      });
    void cardState;

    const details = await frame.evaluate(() => {
      const items = [...document.querySelectorAll<HTMLElement>('#id-review-popover .user-comment-item')];
      const svg = document.getElementById('lsw-markup-connector')!;
      const path = svg.querySelector('[data-lsw-connector="line"]')!;
      const dot = svg.querySelector('[data-lsw-connector="dot"]')!;
      const control = (window as any).Asc.editor.WordControl;
      const pageObj = control.m_oDrawingDocument.m_arrPages[Math.max(0, control.m_oDrawingDocument.m_lDrawingFirst)];
      return {
        text: items[0]?.innerText ?? '',
        d: path.getAttribute('d') ?? '',
        strokeDasharray: path.getAttribute('stroke-dasharray'),
        dotCx: Number(dot.getAttribute('cx')),
        pageRight: pageObj.drawingPage.right,
      };
    });
    expect(details.text).toContain('Second clause');
    expect(details.text).not.toContain('Paragraph Inserted');
    expect(details.text).not.toContain('段落已插入');
    expect(details.d).toMatch(/^M \d+ \d+\.5 L /);
    expect(details.strokeDasharray).toBe('3 2');
    // The connector must start at the actual text end inside the A4 page, not just at the page's outer border.
    expect(details.dotCx).toBeLessThan(details.pageRight - 40);
    await page.screenshot({ path: testInfo.outputPath('review-polish-connector.png') });

    // Clicking Reject on the single merged card removes both the inserted text and the paragraph cleanly,
    // without leaving a blank paragraph or losing the next inserted paragraph's revision.
    await frame.locator('#id-review-popover .btn-reject').first().click();
    await expect
      .poll(async () => {
        const res = await post(page, `after-reject-${Date.now()}`, 'office:revisions', {});
        const texts = (res.changes as { text?: string }[]).map((c) => c.text ?? '');
        return {
          hasSecond: texts.some((t) => t.includes('Second clause')),
          hasThird: texts.some((t) => t.includes('Third clause')),
          paraCount: await frame.evaluate(() => (window as any).Asc.editor.WordControl.m_oLogicDocument.Content.length),
        };
      })
      .toEqual({ hasSecond: false, hasThird: true, paraCount: 3 });
  });
});
