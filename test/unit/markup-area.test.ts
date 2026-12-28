import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { cardPlace, installMarkupArea, type MarkupControl } from '../../lib/onlyoffice/guards/markup-area';

const PX = 96 / 25.4;
/** The text of an A4 page with 25 mm margins, the page centred in the view. */
const textAt = (view: number, zoom: number) => {
  const left = (view - 210 * PX * zoom) / 2;
  return { left: left + 25 * PX * zoom, right: left + 185 * PX * zoom };
};

describe('the place of a card beside the text', () => {
  it('takes the width that is free there, and leaves the page alone', () => {
    const text = textAt(954, 1);
    const card = cardPlace(954, text)!;
    expect(card.shift).toBe(0);
    expect(card.left).toBeGreaterThan(text.right);
    expect(card.left + card.width).toBeLessThan(954);
    expect(cardPlace(1600, textAt(1600, 1))!.width).toBe(240);
  });

  it('asks the page to move only as far as the card needs, and never past the start of the text', () => {
    const text = textAt(799, 0.95);
    const card = cardPlace(799, text)!;
    expect(card.shift).toBeGreaterThan(0);
    expect(text.right - card.shift).toBeLessThan(card.left);
    expect(text.left - card.shift).toBeGreaterThanOrEqual(0);
    expect(card.left + card.width).toBeLessThan(799);
  });

  it('has none where text and card do not both fit', () => {
    expect(cardPlace(640, textAt(640, 0.85))).toBeNull();
    expect(cardPlace(954, textAt(954, 1.5))).toBeNull();
  });
});

/** The vendor's view as far as it places pages: the page centred in the view, or in the width that slides under it. */
function openView(width: number, zoom: number) {
  const page = { margin_left: 25, margin_right: 185, drawingPage: { left: 0, right: 0 } };
  const control = {
    m_nZoomValue: zoom,
    m_dDocumentWidth: Math.floor((210 * PX * zoom) / 100) + 40,
    m_dScrollX: 0,
    m_oEditor: { HtmlElement: { width } },
    m_oDrawingDocument: { m_arrPages: [page], m_lDrawingFirst: 0, m_lDrawingEnd: 0 },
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
  const moved = vi.fn();
  const area = installMarkupArea(window, control as unknown as MarkupControl, moved)!;
  control.OnScroll();
  const textRight = () => page.drawingPage.left + (185 * PX * control.m_nZoomValue) / 100;
  const centred = () => Math.abs(page.drawingPage.left + page.drawingPage.right - width) < 3;
  return { control, area, moved, page: page.drawingPage, textRight, centred };
}

describe('a document view whose card opens and closes', () => {
  beforeEach(() => vi.useFakeTimers());
  afterEach(() => vi.useRealTimers());

  it('keeps the page in the middle where its margin holds the card', () => {
    const view = openView(954, 100);
    expect(view.area.open()).toMatchObject({ ready: true });
    vi.runAllTimers();
    expect(view.centred()).toBe(true);
    expect(view.moved).not.toHaveBeenCalled();
  });

  it('moves the page aside for the open card, and back to the middle once it has closed', () => {
    const view = openView(799, 95);
    expect(view.centred()).toBe(true);
    expect(view.area.open()).toMatchObject({ ready: false });
    vi.advanceTimersByTime(400);
    expect(view.moved).toHaveBeenCalledOnce();
    const card = view.area.open()!;
    expect(card.ready).toBe(true);
    expect(card.left).toBeGreaterThan(view.textRight());
    expect(card.left + card.width).toBeLessThan(799);
    expect(view.control.m_dScrollX).toBe(0);
    view.area.close();
    vi.runAllTimers();
    expect(view.centred()).toBe(true);
  });

  it('stays aside while one card closes and the next one opens', () => {
    const view = openView(799, 95);
    view.area.open();
    vi.advanceTimersByTime(400);
    const before = view.page.left;
    view.area.close();
    vi.advanceTimersByTime(100);
    view.area.open();
    vi.runAllTimers();
    expect(view.page.left).toBe(before);
  });

  it('never moves the page where there is no place for a card', () => {
    const view = openView(640, 85);
    const before = { ...view.page };
    expect(view.area.open()).toBeNull();
    vi.runAllTimers();
    expect(view.page).toEqual(before);
  });
});
