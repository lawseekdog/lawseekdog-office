/**
 * 21. Where the card of a tracked change or a comment stands: strictly outside the right edge of the A4 page, never
 * covering the page or forcing the page to shrink or shift aside.
 *
 * The page keeps its own fit-to-width zoom and centered resting position (scrollX = 0). Whenever an open card extends
 * beyond the right edge of the editor viewport, the horizontal canvas width expands to the right only so the native
 * horizontal scrollbar lets the reader pan sideways into the markup area and back to the whole page, without ever
 * narrowing or overlapping the page itself.
 */
const CARD_WIDTH = 240;
/** Space between the page's right edge and the card, and between the card and the far right scroll boundary. */
const GAP = 12;
/** A card that closes while the next one opens keeps the horizontal scroll area steady. */
const REST_AFTER_MS = 280;
/** Wait until active vertical scrolling settles before toggling horizontal scroll width (avoids mid-scroll OnResize). */
const SCROLL_SETTLE_MS = 360;
/** Consecutive vertical scroll ticks within this window mark an active scroll gesture. */
const SCROLL_GESTURE_WINDOW_MS = 260;

export interface CardLayout {
  /** Card left edge in editor-viewport CSS pixels (always strictly greater than the page's right edge). */
  readonly left: number;
  readonly width: number;
  /** Visible width of the editor viewport in CSS pixels. */
  readonly viewWidth: number;
  /** Total horizontal document width needed so the user can scroll to see the whole card. */
  readonly documentWidth: number;
  /** Maximum horizontal scroll offset (0 when the whole page and card already fit in view). */
  readonly maxScrollX: number;
}

/**
 * Pure geometry for the markup card and right-side horizontal scroll extent.
 * - `pageRightAtZero`: right edge of the A4 page when horizontal scroll is 0.
 * - `scrollX`: current horizontal scroll offset (>= 0).
 * - `naturalDocWidth`: the vendor's document width without markup extension.
 */
export function markupLayout(
  viewWidth: number,
  pageRightAtZero: number,
  naturalDocWidth: number,
  scrollX = 0,
): CardLayout {
  const cardLeftAtZero = Math.round(pageRightAtZero + GAP);
  const needed = Math.ceil(cardLeftAtZero + CARD_WIDTH + GAP);
  const documentWidth = needed > viewWidth ? Math.max(naturalDocWidth, needed) : naturalDocWidth;
  const maxScrollX = Math.max(0, documentWidth - viewWidth);
  const clampedScroll = Math.max(0, Math.min(scrollX, maxScrollX));
  return {
    left: Math.round(cardLeftAtZero - clampedScroll),
    width: CARD_WIDTH,
    viewWidth: Math.round(viewWidth),
    documentWidth,
    maxScrollX,
  };
}

type Page = {
  width_mm?: number;
  margin_left: number;
  margin_right: number;
  drawingPage: { left: number; right: number };
};

/** The vendor's document view, as far as placing pages and horizontal scrolling go. */
export interface MarkupControl {
  m_nZoomValue: number;
  m_dDocumentWidth: number;
  m_dScrollX: number;
  m_dScrollX_max?: number;
  m_dScrollY?: number;
  m_oEditor: { HtmlElement: { width: number } };
  m_oDrawingDocument: { m_arrPages: Page[]; m_lDrawingFirst: number; m_lDrawingEnd: number };
  m_oScrollHorApi?: { scrollToX?: (x: number) => void };
  CalculateDocumentSize?: () => void;
  checkNeedHorScroll?: () => boolean;
  UpdateScrolls?: () => void;
  OnCalculatePagesPlace: () => void;
  OnScroll: (arg?: unknown) => void;
}

export interface MarkupArea {
  /** Place the open card strictly right of the page and expand horizontal scroll on the right if needed. */
  open():
    | (Pick<CardLayout, 'left' | 'width' | 'viewWidth'> & { readonly pageLeft: number; readonly pageRight: number })
    | null;
  /** Measure current page and right-margin card geometry without toggling card state. */
  measure():
    | (Pick<CardLayout, 'left' | 'width' | 'viewWidth'> & { readonly pageLeft: number; readonly pageRight: number })
    | null;
  /** Keep the right-side markup track expanded steadily for the all-markup balloon rail. */
  setPinned(pinned: boolean): void;
  /** Scroll horizontally just enough to bring an actively edited card (e.g. new comment textarea) into view. */
  reveal(): void;
  /** The card has closed: restore the natural document width and scroll state after a brief settle window. */
  close(): void;
}

/** `onLayout` is called whenever scrolling or resizing moves the page so the open card tracks its right edge. */
export function installMarkupArea(
  win: Window,
  control: MarkupControl | undefined,
  onLayout: () => void,
): MarkupArea | undefined {
  const place = control?.OnCalculatePagesPlace;
  if (!control || typeof place !== 'function') return undefined;
  const ratio = () =>
    (win as unknown as { AscCommon?: { AscBrowser?: { retinaPixelRatio?: number } } }).AscCommon?.AscBrowser
      ?.retinaPixelRatio ?? 1;
  const view = () => control.m_oEditor.HtmlElement.width / ratio();

  let cardOpen = false;
  let pinned = false;
  let naturalDocWidth = control.m_dDocumentWidth;
  let recalculatingSize = false;
  let syncing = false;
  let closeTimer: number | undefined;
  let lastScrollY = control.m_dScrollY;
  let lastVertMoveAt = -Infinity;
  let scrollingVertically = false;
  let scrollSettleTimer: number | undefined;
  let pendingOpenSync = false;
  let pendingClose = false;

  const visiblePages = (): Page[] => {
    const { m_arrPages: pages, m_lDrawingFirst: first, m_lDrawingEnd: end } = control.m_oDrawingDocument;
    return pages.slice(Math.max(0, first), Math.max(0, first, end) + 1);
  };

  const pageWidthPx = (): number => {
    const seen = visiblePages();
    const drawn = seen.reduce((max, page) => Math.max(max, page.drawingPage.right - page.drawingPage.left), 0);
    if (drawn > 0) return drawn;
    return Math.max(0, naturalDocWidth - 40);
  };

  const naturalCenter = (viewWidth: number): number =>
    naturalDocWidth > viewWidth ? naturalDocWidth / 2 : viewWidth / 2;

  const pageRightAtZero = (viewWidth: number): number => {
    const width = pageWidthPx();
    return Math.trunc(naturalCenter(viewWidth)) - (width >> 1) + width;
  };

  const desiredDocumentWidth = (): number => {
    if (!cardOpen || pendingOpenSync) return naturalDocWidth;
    const vw = view();
    if (!(vw > 0)) return naturalDocWidth;
    return markupLayout(vw, pageRightAtZero(vw), naturalDocWidth, control.m_dScrollX).documentWidth;
  };

  const calcSize = control.CalculateDocumentSize;
  if (typeof calcSize === 'function') {
    control.CalculateDocumentSize = function (this: MarkupControl) {
      recalculatingSize = true;
      try {
        return calcSize.call(this);
      } finally {
        recalculatingSize = false;
      }
    };
  }

  const checkHor = control.checkNeedHorScroll;
  if (typeof checkHor === 'function') {
    control.checkNeedHorScroll = function (this: MarkupControl) {
      if (recalculatingSize || (!cardOpen && !syncing)) {
        naturalDocWidth = this.m_dDocumentWidth;
      }
      this.m_dDocumentWidth = desiredDocumentWidth();
      return checkHor.call(this);
    };
  }

  const updateScrolls = control.UpdateScrolls;
  if (typeof updateScrolls === 'function') {
    control.UpdateScrolls = function (this: MarkupControl) {
      if (recalculatingSize && typeof checkHor !== 'function') {
        naturalDocWidth = this.m_dDocumentWidth;
      }
      this.m_dDocumentWidth = desiredDocumentWidth();
      return updateScrolls.call(this);
    };
  }

  // Keep the A4 page anchored at its natural centered position (scrollX = 0) even while extra width is added on the
  // right for the markup card; scrolling right slides the page left and brings the card smoothly into view.
  control.OnCalculatePagesPlace = function (this: MarkupControl) {
    const vw = view();
    const extra = this.m_dDocumentWidth - naturalDocWidth;
    if (!cardOpen || pendingOpenSync || extra <= 0 || !(vw > 0)) return place.call(this);
    const realScroll = this.m_dScrollX;
    const center = naturalCenter(vw);
    this.m_dScrollX = this.m_dDocumentWidth / 2 - center + realScroll;
    try {
      place.call(this);
    } finally {
      this.m_dScrollX = realScroll;
    }
  };

  const syncCanvasWidth = (resetScrollWhenFit: boolean) => {
    const nextWidth = desiredDocumentWidth();
    const changed = control.m_dDocumentWidth !== nextWidth;
    const needsScrollReset = resetScrollWhenFit && naturalDocWidth <= view() && control.m_dScrollX > 0;
    if (!changed && !needsScrollReset) return;
    syncing = true;
    try {
      control.m_dDocumentWidth = nextWidth;
      const toggled = control.checkNeedHorScroll?.() ?? false;
      if (!toggled) {
        if (changed) control.UpdateScrolls?.();
        if (needsScrollReset) {
          if (typeof control.m_oScrollHorApi?.scrollToX === 'function') control.m_oScrollHorApi.scrollToX(0);
          else control.m_dScrollX = 0;
        }
        control.OnScroll?.();
      }
    } finally {
      syncing = false;
    }
  };

  const onScrollSettled = () => {
    scrollSettleTimer = undefined;
    scrollingVertically = false;
    if (pendingClose) {
      pendingClose = false;
      pendingOpenSync = false;
      if (cardOpen) {
        cardOpen = false;
        syncCanvasWidth(true);
      }
      return;
    }
    if (pendingOpenSync) {
      pendingOpenSync = false;
      if (cardOpen) syncCanvasWidth(false);
    }
  };

  const markVerticalScroll = (fromWheel: boolean) => {
    const now = Date.now();
    if (fromWheel || now - lastVertMoveAt <= SCROLL_GESTURE_WINDOW_MS) {
      scrollingVertically = true;
    }
    lastVertMoveAt = now;
    if (scrollingVertically) {
      if (closeTimer !== undefined) {
        win.clearTimeout(closeTimer);
        closeTimer = undefined;
        pendingClose = true;
      }
      win.clearTimeout(scrollSettleTimer);
      scrollSettleTimer = win.setTimeout(onScrollSettled, SCROLL_SETTLE_MS);
    }
  };

  if (typeof win.addEventListener === 'function') {
    win.addEventListener(
      'wheel',
      (event) => {
        const wheel = event as WheelEvent;
        if (Math.abs(wheel.deltaY) > 0 && Math.abs(wheel.deltaY) >= Math.abs(wheel.deltaX)) {
          markVerticalScroll(true);
        }
      },
      { capture: true, passive: true },
    );
  }

  const origOnScroll = control.OnScroll;
  if (typeof origOnScroll === 'function') {
    control.OnScroll = function (this: MarkupControl, arg?: unknown) {
      const nextY = this.m_dScrollY;
      if (typeof nextY === 'number') {
        if (typeof lastScrollY === 'number' && nextY !== lastScrollY && !syncing) {
          lastScrollY = nextY;
          markVerticalScroll(false);
        } else {
          lastScrollY = nextY;
        }
      }
      const result = origOnScroll.call(this, arg);
      if (cardOpen && !syncing) onLayout();
      return result;
    };
  }

  const measureLayout = () => {
    const seen = visiblePages();
    if (seen.length === 0) return null;
    const vw = view();
    const pageLeft = Math.min(...seen.map((page) => page.drawingPage.left));
    const pageRight = Math.max(...seen.map((page) => page.drawingPage.right));
    return {
      left: Math.round(pageRight + GAP),
      width: CARD_WIDTH,
      viewWidth: Math.round(vw),
      pageLeft: Math.round(pageLeft),
      pageRight: Math.round(pageRight),
    };
  };

  return {
    open() {
      win.clearTimeout(closeTimer);
      closeTimer = undefined;
      pendingClose = false;
      if (!cardOpen) {
        naturalDocWidth = control.m_dDocumentWidth;
        cardOpen = true;
        if (scrollingVertically) {
          // Defer horizontal-scrollbar toggle until vertical scroll settles to prevent mid-scroll OnResize jumps.
          pendingOpenSync = true;
        } else {
          pendingOpenSync = false;
          syncCanvasWidth(false);
        }
      }
      return measureLayout();
    },
    measure() {
      return measureLayout();
    },
    setPinned(next: boolean) {
      if (pinned === next) return;
      pinned = next;
      win.clearTimeout(closeTimer);
      closeTimer = undefined;
      pendingClose = false;
      if (pinned) {
        if (!cardOpen) {
          naturalDocWidth = control.m_dDocumentWidth;
          cardOpen = true;
        }
        pendingOpenSync = false;
        syncCanvasWidth(false);
      } else {
        cardOpen = false;
        pendingOpenSync = false;
        syncCanvasWidth(true);
      }
    },
    reveal() {
      if (!cardOpen) return;
      if (pendingOpenSync) {
        pendingOpenSync = false;
        syncCanvasWidth(false);
      }
      const vw = view();
      if (!(vw > 0)) return;
      const layout = markupLayout(vw, pageRightAtZero(vw), naturalDocWidth, control.m_dScrollX);
      if (layout.maxScrollX <= 0) return;
      const targetScroll = layout.maxScrollX;
      if (control.m_dScrollX >= targetScroll - 1) return;
      if (typeof control.m_oScrollHorApi?.scrollToX === 'function') {
        control.m_oScrollHorApi.scrollToX(Math.round(targetScroll));
      } else {
        control.m_dScrollX = Math.round(targetScroll);
        control.OnScroll?.();
      }
    },
    close() {
      if (pinned) return;
      pendingOpenSync = false;
      if (!cardOpen) return;
      if (scrollingVertically) {
        pendingClose = true;
        return;
      }
      if (closeTimer !== undefined) return;
      closeTimer = win.setTimeout(() => {
        closeTimer = undefined;
        if (pinned) return;
        if (scrollingVertically) {
          pendingClose = true;
          return;
        }
        cardOpen = false;
        syncCanvasWidth(true);
      }, REST_AFTER_MS);
    },
  };
}
