import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { installMarkupArea, markupLayout, type MarkupControl } from '../../lib/onlyoffice/guards/markup-area';

const PX = 96 / 25.4;

/** An A4 page (210 mm) centered in `view` at `zoom` (1.0 = 100%). */
const a4Right = (view: number, zoom: number) => {
  const width = Math.round(210 * PX * zoom);
  return Math.trunc(view / 2) - (width >> 1) + width;
};

describe('markup card layout strictly outside the A4 page', () => {
  it('stands outside the white A4 right edge and adds no horizontal scroll when room already exists', () => {
    // Wide view zoomed out to 80%: plenty of grey ground beside the A4 sheet.
    const pageRight = a4Right(1400, 0.8);
    const natural = Math.round(210 * PX * 0.8) + 40;
    const layout = markupLayout(1400, pageRight, natural, 0);
    expect(layout.left).toBeGreaterThan(pageRight);
    expect(layout.left + layout.width).toBeLessThan(1400);
    expect(layout.maxScrollX).toBe(0);
    expect(layout.documentWidth).toBe(natural);
  });

  it('expands horizontal scroll to the right on fit-to-width viewports without shrinking or overlapping the A4 page', () => {
    for (const [view, zoom] of [
      [1047, 1.27],
      [820, 0.98],
      [640, 0.75],
    ] as const) {
      const pageRight = a4Right(view, zoom);
      const natural = Math.round(210 * PX * zoom) + 40;
      const atZero = markupLayout(view, pageRight, natural, 0);
      expect(atZero.left).toBeGreaterThan(pageRight);
      expect(atZero.maxScrollX).toBeGreaterThan(0);

      // Scrolling all the way right brings the entire 240px card cleanly inside the viewport while staying right of A4.
      const atEnd = markupLayout(view, pageRight, natural, atZero.maxScrollX);
      expect(atEnd.left).toBeGreaterThan(pageRight - atZero.maxScrollX);
      expect(atEnd.left + atEnd.width).toBeLessThan(view);
      expect(atEnd.width).toBe(240);
    }
  });
});

/** Mirrors OnlyOffice WordControl's horizontal scroll, sizing and page-placement loop. */
function openView(width: number, zoom: number) {
  const page = { width_mm: 210, margin_left: 25, margin_right: 185, drawingPage: { left: 0, right: 0 } };
  let horToggles = 0;
  const control = {
    m_nZoomValue: zoom,
    m_dDocumentWidth: Math.round((210 * PX * zoom) / 100) + 40,
    m_dScrollX: 0,
    m_dScrollX_max: 0,
    m_dScrollY: 0,
    m_bIsHorScrollVisible: false,
    m_oEditor: { HtmlElement: { width } },
    m_oDrawingDocument: { m_arrPages: [page], m_lDrawingFirst: 0, m_lDrawingEnd: 0 },
    m_oScrollHorApi: {
      scrollToX(x: number) {
        control.m_dScrollX = Math.max(0, Math.min(x, control.m_dScrollX_max));
        control.OnScroll();
      },
    },
    CalculateDocumentSize() {
      this.m_dDocumentWidth = Math.round((210 * PX * this.m_nZoomValue) / 100) + 40;
      this.checkNeedHorScroll();
      this.UpdateScrolls();
      this.OnScroll();
    },
    checkNeedHorScroll() {
      const prev = this.m_bIsHorScrollVisible;
      this.m_bIsHorScrollVisible = this.m_dDocumentWidth > width;
      if (this.m_bIsHorScrollVisible !== prev) {
        horToggles += 1;
        this.m_dScrollX = 0;
        this.UpdateScrolls();
        this.OnScroll();
        return true;
      }
      return false;
    },
    UpdateScrolls() {
      this.m_dScrollX_max = Math.max(0, this.m_dDocumentWidth - width);
      if (this.m_dScrollX > this.m_dScrollX_max) this.m_dScrollX = this.m_dScrollX_max;
    },
    OnCalculatePagesPlace() {
      const wide = this.m_dScrollX !== 0 || this.m_dDocumentWidth > width;
      const centre = Math.trunc(wide ? this.m_dDocumentWidth / 2 - this.m_dScrollX : width / 2);
      const size = Math.round((210 * PX * this.m_nZoomValue) / 100);
      page.drawingPage.left = centre - (size >> 1);
      page.drawingPage.right = page.drawingPage.left + size;
    },
    OnScroll() {
      this.OnCalculatePagesPlace();
    },
  };
  const onLayout = vi.fn();
  const area = installMarkupArea(window, control as unknown as MarkupControl, onLayout)!;
  control.CalculateDocumentSize();
  const centred = () => Math.abs(page.drawingPage.left + page.drawingPage.right - width) < 3;
  return { control, area, onLayout, page: page.drawingPage, centred, getHorToggles: () => horToggles };
}

describe('a document view whose markup card opens, scrolls and closes', () => {
  beforeEach(() => vi.useFakeTimers());
  afterEach(() => vi.useRealTimers());

  it('keeps the full A4 page centered at scrollX = 0 and lets the user scroll right to view the card', () => {
    const view = openView(1047, 126);
    expect(view.centred()).toBe(true);
    expect(view.control.m_bIsHorScrollVisible).toBe(false);
    const initialLeft = view.page.left;
    const initialRight = view.page.right;

    // Opening a card never shifts or clips the A4 page at scrollX = 0; it enables horizontal scroll on the right.
    const card0 = view.area.open()!;
    expect(view.control.m_dScrollX).toBe(0);
    expect(view.page.left).toBe(initialLeft);
    expect(view.page.right).toBe(initialRight);
    expect(view.centred()).toBe(true);
    expect(view.control.m_bIsHorScrollVisible).toBe(true);
    expect(view.control.m_dScrollX_max).toBeGreaterThan(200);
    expect(card0.left).toBeGreaterThan(view.page.right);

    // Scrolling right moves the page left and glides the full card into view strictly right of the A4 page.
    view.control.m_oScrollHorApi.scrollToX(view.control.m_dScrollX_max);
    expect(view.onLayout).toHaveBeenCalled();
    const cardScrolled = view.area.open()!;
    expect(cardScrolled.left).toBeGreaterThan(view.page.right);
    expect(cardScrolled.left + cardScrolled.width).toBeLessThan(1047);

    // Closing restores natural width, hides horizontal scroll, and returns the centered A4 page.
    view.area.close();
    vi.runAllTimers();
    expect(view.control.m_bIsHorScrollVisible).toBe(false);
    expect(view.control.m_dScrollX).toBe(0);
    expect(view.centred()).toBe(true);
  });

  it('keeps narrow 640px viewports unclipped with full A4 width and scrollable markup card', () => {
    const view = openView(640, 75);
    expect(view.page.left).toBeGreaterThan(0);
    expect(view.page.right).toBeLessThan(640);

    const card = view.area.open()!;
    expect(card.left).toBeGreaterThan(view.page.right);
    expect(view.page.left).toBeGreaterThan(0);
    expect(view.control.m_bIsHorScrollVisible).toBe(true);

    // reveal() scrolls right so a focused comment textarea is fully visible without overlapping A4.
    view.area.reveal();
    const revealed = view.area.open()!;
    expect(revealed.left).toBeGreaterThan(view.page.right);
    expect(revealed.left + revealed.width).toBeLessThan(640);
  });

  it('keeps the horizontal scroll area stable when switching directly from one card to the next', () => {
    const view = openView(900, 108);
    view.area.open();
    const docWidth = view.control.m_dDocumentWidth;
    view.area.close();
    vi.advanceTimersByTime(100);
    view.area.open();
    vi.runAllTimers();
    expect(view.control.m_dDocumentWidth).toBe(docWidth);
    expect(view.control.m_bIsHorScrollVisible).toBe(true);
  });

  it('defers horizontal scrollbar toggling while vertically scrolling past a tracked-change card', () => {
    const view = openView(640, 75);
    view.area.open();
    expect(view.control.m_bIsHorScrollVisible).toBe(true);
    const togglesAfterOpen = view.getHorToggles();

    // Simulate continuous vertical scroll passing out of and back into the selected change.
    for (let step = 1; step <= 10; step += 1) {
      view.control.m_dScrollY = step * 80;
      view.control.OnScroll();
      if (step === 2) view.area.close();
      vi.advanceTimersByTime(80);
    }
    // Zero horizontal-scrollbar flips while the user is still scrolling vertically.
    expect(view.getHorToggles()).toBe(togglesAfterOpen);
    expect(view.control.m_bIsHorScrollVisible).toBe(true);

    // Scrolling back into view cancels the pending close cleanly with zero scrollbar flips.
    view.area.open();
    vi.advanceTimersByTime(500);
    expect(view.getHorToggles()).toBe(togglesAfterOpen);
    expect(view.control.m_bIsHorScrollVisible).toBe(true);

    // Scrolling away and resting eventually restores the natural width once scrolling settles.
    for (let step = 1; step <= 4; step += 1) {
      view.control.m_dScrollY = 900 + step * 80;
      view.control.OnScroll();
      if (step === 1) view.area.close();
      vi.advanceTimersByTime(60);
    }
    expect(view.getHorToggles()).toBe(togglesAfterOpen);
    vi.advanceTimersByTime(400);
    expect(view.control.m_bIsHorScrollVisible).toBe(false);
    expect(view.getHorToggles()).toBe(togglesAfterOpen + 1);
  });

  it('defers opening horizontal scroll during active vertical scroll and flushes immediately on reveal', () => {
    const view = openView(640, 75);
    const initialToggles = view.getHorToggles();

    // Start an active vertical scroll gesture.
    view.control.m_dScrollY = 120;
    view.control.OnScroll();
    vi.advanceTimersByTime(40);
    view.control.m_dScrollY = 240;
    view.control.OnScroll();

    // Popover enters view mid-scroll: card still gets placed outside A4 without toggling the scrollbar mid-scroll.
    const card = view.area.open()!;
    expect(card.left).toBeGreaterThan(view.page.right);
    expect(view.getHorToggles()).toBe(initialToggles);
    expect(view.control.m_bIsHorScrollVisible).toBe(false);

    // Focusing an input calls reveal(), which flushes width expansion immediately and scrolls horizontally to the card.
    view.area.reveal();
    expect(view.control.m_bIsHorScrollVisible).toBe(true);
    expect(view.control.m_dScrollX).toBeGreaterThan(0);

    vi.advanceTimersByTime(500);
  });

  it('pins the markup track steadily for the all-markup rail even when single cards close', () => {
    const view = openView(900, 108);
    expect(view.control.m_bIsHorScrollVisible).toBe(false);

    // measure() reports geometry without opening horizontal scroll on its own.
    const measured = view.area.measure()!;
    expect(measured.left).toBeGreaterThan(view.page.right);
    expect(view.control.m_bIsHorScrollVisible).toBe(false);

    // Pinning expands the track and ignores close() calls until unpinned.
    view.area.setPinned(true);
    expect(view.control.m_bIsHorScrollVisible).toBe(true);
    view.area.close();
    vi.runAllTimers();
    expect(view.control.m_bIsHorScrollVisible).toBe(true);

    // Unpinning restores natural width cleanly.
    view.area.setPinned(false);
    expect(view.control.m_bIsHorScrollVisible).toBe(false);
  });
});
