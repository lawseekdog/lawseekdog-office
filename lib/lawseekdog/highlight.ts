/**
 * Mark a passage in the open document for the lawyer to see: the editor's own search highlight.
 *
 * A host shows a cited passage in a file the lawyer reads (the passage a citation card quotes). A selection is the wrong
 * tool for it: it is drawn on an overlay that is cleared whenever the document is laid out again -- fonts arriving after
 * the open, the frame settling into its pane -- and a frame nobody types in does not draw it back, so the passage showed
 * about half the time; and it goes away at the lawyer's first click. The search highlight is part of how the pages are
 * drawn: it survives every relayout, works in a readonly document, and stays until the host clears it or another search
 * replaces it. The search also selects the first match; going to it is ours (`reveal`), see there.
 *
 * Runs in the host page, not in a tool body: the plugin sandbox a tool runs in cannot reach the editor's search.
 */
import { waitForDocumentContentReady } from '../onlyoffice/open-state';

type SearchSettings = { put_Text: (text: string) => void; put_MatchCase: (value: boolean) => void };
type Paragraph = {
  IsRecalculated?: () => boolean;
  Get_XYByContentPos?: (pos: unknown) => { Y: number; PageNum: number };
  SearchResults?: Record<string, { StartPos: unknown } | undefined>;
};
type WordControl = {
  m_oLogicDocument?: { SearchEngine?: { CurId: number; Elements?: Record<string, Paragraph | undefined> } };
  m_oDrawingDocument?: { m_lCountCalculatePages: number };
  m_oEditor?: { HtmlElement: { height: number } };
  m_oScrollVerApi?: { scrollToY: (y: number, silent: boolean) => void };
  m_dScrollY_max: number;
  m_dDocumentHeight: number;
  m_bIsUpdateTargetNoAttack: boolean;
  GetVerticalScrollTo?: (y: number, page: number) => number;
  OnScroll?: () => void;
};
type SearchFrame = Window & {
  AscCommon?: { CSearchSettings?: new () => SearchSettings; AscBrowser?: { retinaPixelRatio: number } };
  Asc?: {
    editor?: {
      asc_findText?: (settings: SearchSettings, next: boolean) => number;
      asc_selectSearchingResults?: (value: boolean) => void;
      asc_endFindText?: () => void;
      WordControl?: WordControl;
    };
  };
};

/** How long a passage on a page not yet laid out is waited for, and how often it is looked for again. */
const REVEAL_TRIES = 20;
const REVEAL_EVERY_MS = 250;
let revealing: ReturnType<typeof setTimeout> | undefined;

function stopRevealing(): void {
  if (revealing !== undefined) clearTimeout(revealing);
  revealing = undefined;
}

/**
 * Where the current match starts: the page it is on and how far down that page (mm); null while it is not laid out yet.
 *
 * Read from the search's own result, not from the selection the search makes: a selection made just as the document turns
 * readonly is at times put back to the document's start, while the search keeps its results.
 */
function matchAt(control: WordControl): { y: number; page: number } | null {
  const search = control.m_oLogicDocument?.SearchEngine;
  const elements = search?.Elements ?? {};
  const id = elements[String(search?.CurId)] === undefined ? Object.keys(elements)[0] : String(search?.CurId);
  const paragraph = id === undefined ? undefined : elements[id];
  const start = id === undefined ? undefined : paragraph?.SearchResults?.[id]?.StartPos;
  if (paragraph?.Get_XYByContentPos === undefined || start === undefined || paragraph.IsRecalculated?.() === false)
    return null;
  const at = paragraph.Get_XYByContentPos(start);
  return { y: at.Y, page: at.PageNum };
}

/**
 * Scrolls the current match to the upper third of the view; false while it is not laid out yet.
 *
 * The search itself does not scroll to a match on the page in view, nor to one below the view's lower edge on that page, and
 * the editor's own "scroll to it" (`ScrollToPosition`) moves only as far as the match's lower edge: a passage read for its
 * context should sit near the top, with what follows it below. Word documents only; elsewhere the search's own going-to stays.
 */
function reveal(win: SearchFrame): boolean {
  const control = win.Asc?.editor?.WordControl;
  if (control === undefined) return true;
  const at = matchAt(control);
  if (at === null || at.page >= (control.m_oDrawingDocument?.m_lCountCalculatePages ?? 0)) return false;
  const ratio = win.AscCommon?.AscBrowser?.retinaPixelRatio ?? 1;
  const view = (control.m_oEditor?.HtmlElement.height ?? 0) / ratio;
  const range = control.m_dDocumentHeight - view;
  if (typeof control.GetVerticalScrollTo !== 'function' || control.m_oScrollVerApi === undefined || !(range > 0))
    return true;
  const top = Math.max(0, Math.min(range, control.GetVerticalScrollTo(at.y, at.page) - view / 3));
  control.m_bIsUpdateTargetNoAttack = true;
  control.m_oScrollVerApi.scrollToY(Math.round((top * control.m_dScrollY_max) / range), false);
  control.OnScroll?.();
  return true;
}

function revealSoon(win: SearchFrame, tries: number): void {
  if (reveal(win) || tries <= 1) return;
  revealing = setTimeout(() => revealSoon(win, tries - 1), REVEAL_EVERY_MS);
}

function searchFrame(): SearchFrame | null {
  for (let i = 0; i < window.frames.length; i++) {
    try {
      const win = window.frames[i] as SearchFrame;
      if (typeof win.Asc?.editor?.asc_findText === 'function' && typeof win.AscCommon?.CSearchSettings === 'function')
        return win;
    } catch {
      // cross-origin frame -- not the editor
    }
  }
  return null;
}

/** The next frame the page lays out, or a tenth of a second where it draws none (a tab in the background). */
const nextFrame = () =>
  new Promise<void>((resolve) => {
    requestAnimationFrame(() => resolve());
    setTimeout(resolve, 100);
  });

/**
 * `highlightText` once the document is ready to be read: the host is told the document is open a moment before the editor
 * finishes opening it, and that finishing -- the readonly lock, fitting the page to the pane -- puts the view back to the
 * top and the selection back to the start; a highlight made before it is scrolled away.
 */
export async function highlightTextWhenReady(text: string): Promise<number> {
  await waitForDocumentContentReady();
  await nextFrame();
  await nextFrame();
  return highlightText(text);
}

/** Highlights every occurrence of `text` and goes to the first; the number found (0 when none, or no document). */
export function highlightText(text: string): number {
  const win = searchFrame();
  const trimmed = text.trim();
  if (win === null || trimmed === '') return 0;
  const api = win.Asc!.editor!;
  const settings = new win.AscCommon!.CSearchSettings!();
  settings.put_Text(trimmed);
  settings.put_MatchCase(false);
  const found = api.asc_findText!(settings, true);
  const count = typeof found === 'number' ? found : 0;
  stopRevealing();
  if (count > 0) {
    api.asc_selectSearchingResults?.(true);
    revealSoon(win, REVEAL_TRIES);
  } else clearHighlight();
  return count;
}

/** Takes the highlight away. */
export function clearHighlight(): void {
  stopRevealing();
  const api = searchFrame()?.Asc?.editor;
  try {
    api?.asc_selectSearchingResults?.(false);
    api?.asc_endFindText?.();
  } catch {
    // Nothing was highlighted.
  }
}
