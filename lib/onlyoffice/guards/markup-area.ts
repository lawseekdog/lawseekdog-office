/**
 * 21. Where the card of a tracked change or a comment stands: right of the text, as in Word, never on it.
 *
 * The page stays in the middle of the view. Its own margin and the ground beside it are the card's place, and the card is as
 * wide as they allow. Where they are too narrow for a readable card, the page glides aside while the card is open and
 * returns to the middle once it has closed. In a view that cannot hold text and card side by side the page never moves, a
 * change opens no card (its colours show it; the context menu accepts and rejects), and a comment, which can be read nowhere
 * else, opens inside the frame.
 */
const WIDEST = 240;
const NARROWEST = 152;
/** The card's width beside a page that had to move: wider would only push the page further. */
const BESIDE_MOVED = 176;
/** Between the text and the card, and between either and the frame. */
const GAP = 8;
const PX_PER_MM = 96 / 25.4;
const GLIDE_MS = 160;
/** A card that closes while the next one opens leaves the page where it is. */
const REST_AFTER_MS = 280;

export interface CardPlace {
  readonly left: number;
  readonly width: number;
  /** How far the page has to move to the left for it. */
  readonly shift: number;
}

/** The card's place, all in pixels of the view, for text that rests between `left` and `right`. */
export function cardPlace(view: number, text: { left: number; right: number }): CardPlace | null {
  const free = view - text.right - 2 * GAP;
  if (free >= NARROWEST) return { left: text.right + GAP, width: Math.min(WIDEST, Math.floor(free)), shift: 0 };
  const width = Math.min(BESIDE_MOVED, Math.floor(view - (text.right - text.left) - 3 * GAP));
  if (width < NARROWEST) return null;
  const left = view - GAP - width;
  return { left, width, shift: text.right + GAP - left };
}

type Page = { margin_left: number; margin_right: number; drawingPage: { left: number; right: number } };
/** The vendor's document view, as far as placing pages goes. */
export interface MarkupControl {
  m_nZoomValue: number;
  m_dDocumentWidth: number;
  m_dScrollX: number;
  m_oEditor: { HtmlElement: { width: number } };
  m_oDrawingDocument: { m_arrPages: Page[]; m_lDrawingFirst: number; m_lDrawingEnd: number };
  OnCalculatePagesPlace: () => void;
  OnScroll: () => void;
}

export interface MarkupArea {
  /** The open card's place, or null when it has none beside the text. `ready` is false while the page still moves aside. */
  open(): (Pick<CardPlace, 'left' | 'width'> & { ready: boolean }) | null;
  /** The card has closed. */
  close(): void;
}

/** `moved` is called when the page has come to rest beside the card. */
export function installMarkupArea(
  win: Window,
  control: MarkupControl | undefined,
  moved: () => void,
): MarkupArea | undefined {
  const place = control?.OnCalculatePagesPlace;
  if (!control || typeof place !== 'function') return undefined;
  const ratio = () =>
    (win as unknown as { AscCommon?: { AscBrowser?: { retinaPixelRatio?: number } } }).AscCommon?.AscBrowser
      ?.retinaPixelRatio ?? 1;
  const view = () => control.m_oEditor.HtmlElement.width / ratio();

  let shift = 0;
  let target = 0;
  let glide = 0;
  let later: number | undefined;

  // The vendor centres pages in the view, or, once scrolled or wider than it, in the width that slides under it.
  control.OnCalculatePagesPlace = function (this: MarkupControl) {
    if (shift === 0) return place.call(this);
    const scroll = this.m_dScrollX;
    const wide = scroll !== 0 || this.m_dDocumentWidth > view();
    const centre = wide ? this.m_dDocumentWidth / 2 - scroll : view() / 2;
    this.m_dScrollX = this.m_dDocumentWidth / 2 - centre + shift || 0.01;
    try {
      place.call(this);
    } finally {
      this.m_dScrollX = scroll;
    }
  };

  const moveTo = (to: number) => {
    if (to === target) return;
    target = to;
    win.cancelAnimationFrame(glide);
    const from = shift;
    const still = win.matchMedia?.('(prefers-reduced-motion: reduce)').matches;
    let start: number | undefined;
    const step = (now: number) => {
      start ??= now;
      const part = still ? 1 : Math.min(1, (now - start) / GLIDE_MS);
      shift = part === 1 ? to : Math.round(from + (to - from) * (1 - (1 - part) ** 3));
      control.OnScroll();
      if (part < 1) glide = win.requestAnimationFrame(step);
      else if (to !== 0) moved();
    };
    glide = win.requestAnimationFrame(step);
  };

  /** Where the text on the pages in view stands with the page at rest. */
  const text = () => {
    const { m_arrPages: pages, m_lDrawingFirst: first, m_lDrawingEnd: end } = control.m_oDrawingDocument;
    const seen = pages.slice(Math.max(0, first), Math.max(0, first, end) + 1);
    const px = (PX_PER_MM * control.m_nZoomValue) / 100;
    return seen.length === 0
      ? null
      : {
          left: shift + Math.min(...seen.map((page) => page.drawingPage.left + page.margin_left * px)),
          right: shift + Math.max(...seen.map((page) => page.drawingPage.left + page.margin_right * px)),
        };
  };

  return {
    open() {
      win.clearTimeout(later);
      later = undefined;
      const at = text();
      const card = at && cardPlace(view(), at);
      moveTo(card ? Math.round(card.shift) : 0);
      return card && { left: Math.round(card.left), width: card.width, ready: shift === target };
    },
    close() {
      if (target === 0 || later !== undefined) return;
      later = win.setTimeout(() => {
        later = undefined;
        moveTo(0);
      }, REST_AFTER_MS);
    },
  };
}
