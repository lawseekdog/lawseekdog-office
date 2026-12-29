import { requireEditorContext } from '../agent-plugin/editor-bridge';
import { getReadonlyMode } from '../onlyoffice/readonly';
import { AiEditError, type Assistant } from './ai-edits';

interface WordApi {
  isViewMode?: boolean;
  canEdit?(): boolean;
  DocInfo?: {
    get_UserInfo(): {
      get_FullName(): string;
      put_FullName(value: string): void;
      get_Id(): string;
      put_Id(value: string): void;
    };
  };
  WordControl?: {
    m_oLogicDocument?: {
      TrackRevisionsManager?: {
        Get_AllChanges?: () => Record<
          string,
          {
            IsValid?: () => boolean;
            GetUserName?: () => string | null;
            SetUserName?: (name: string) => void;
          }[]
        >;
      };
      Content?: {
        GetReviewInfo?: () => { GetUserName?: () => string | null; SetUserName?: (name: string) => void } | null;
      }[];
      UpdateInterface?: (force: boolean) => void;
    };
    m_nZoomValue?: number;
    m_nZoomType?: number;
    calculate_zoom_FitToWidth?(): number;
    m_oDrawingDocument?: { ClearCachePages(): void; FirePaint(): void };
  };
  asc_SetLocalTrackRevisions(enabled: boolean | null): void;
  asc_GetLocalTrackRevisions(): boolean | null;
  asc_IsTrackRevisions(): boolean;
  asc_SetDisplayModeInReview(mode: number): void;
  zoomFitToWidth?(): void;
  zoom?(percent: number): void;
}
type Run = { GetReviewType(): number; GetReviewColor(): unknown };
type WordWindow = {
  Asc: { editor: WordApi; c_oAscDisplayModeInReview: { Edit: number } };
  AscWord: { Run: { prototype: Run } };
  AscCommonWord: { CDocumentColor: new (r: number, g: number, b: number) => unknown };
  __lsdMarkupRail?: { refresh?: () => void };
};
let configured: AbortSignal | null = null;

// Word 9.3 normally paints both insertions and deletions in the author's color.
// Override only the drawing lookup in this document's own realm. In particular,
// assigning text properties here would permanently recolor accepted text in DOCX.
function reviewInk(win: WordWindow, signal: AbortSignal) {
  const proto = win.AscWord.Run.prototype;
  const original = proto.GetReviewColor;
  const Color = win.AscCommonWord.CDocumentColor;
  const deleted = new Color(185, 28, 28);
  const inserted = new Color(4, 120, 87);
  const paint = function (this: Run) {
    const type = this.GetReviewType();
    if (type === 1) return deleted; // reviewtype_Remove
    if (type === 2) return inserted; // reviewtype_Add
    return original.call(this);
  };
  proto.GetReviewColor = paint;
  signal.addEventListener(
    'abort',
    () => {
      if (proto.GetReviewColor === paint) proto.GetReviewColor = original;
    },
    { once: true },
  );
  const drawing = win.Asc.editor.WordControl?.m_oDrawingDocument;
  drawing?.ClearCachePages();
  drawing?.FirePaint();
}

/**
 * Beside the findings there is often less room than a sheet needs: fit the A4 page to the viewport width when narrow
 * (< 100%), and cap at 100% when wide so the page never blows up past actual size. Yields immediately once the lawyer
 * manually picks a custom zoom level.
 */
function fitSheet(win: Window, api: WordApi, signal: AbortSignal) {
  const control = api.WordControl;
  if (!control?.calculate_zoom_FitToWidth || !api.zoomFitToWidth || !api.zoom) return;
  let set = control.m_nZoomValue;
  let narrow = false;
  let initialized = false;
  const stop = new AbortController();
  signal.addEventListener('abort', () => stop.abort(), { once: true });
  const fit = () => {
    const room = control.calculate_zoom_FitToWidth!();
    if (!(room > 0)) return;
    if (room < 100) {
      if (control.m_nZoomType !== 1 || Math.abs((control.m_nZoomValue ?? 0) - room) >= 2) {
        api.zoomFitToWidth!();
      }
      narrow = true;
    } else if (narrow || !initialized || control.m_nZoomType === 1) {
      if (control.m_nZoomType !== 0 || control.m_nZoomValue !== 100) {
        api.zoom!(100);
      }
      narrow = false;
    }
    initialized = true;
    set = control.m_nZoomValue;
  };
  let timer: ReturnType<typeof setTimeout> | undefined;
  win.addEventListener(
    'resize',
    () => {
      // Following the width (type 1) the editor changes the zoom itself on every resize.
      if (narrow ? control.m_nZoomType !== 1 : control.m_nZoomValue !== set) return stop.abort();
      clearTimeout(timer);
      timer = setTimeout(() => {
        if (!stop.signal.aborted) fit();
      }, 120);
    },
    { signal: stop.signal },
  );
  fit();
}

function reauthorTrackedChanges(api: WordApi, fromAuthors: readonly string[], toName: string): number {
  const match = new Set(fromAuthors.map((name) => name.trim()).filter(Boolean));
  if (match.size === 0 || !toName.trim()) return 0;
  const logic = api.WordControl?.m_oLogicDocument;
  const map = logic?.TrackRevisionsManager?.Get_AllChanges?.();
  let updated = 0;
  if (map) {
    for (const list of Object.values(map)) {
      if (!Array.isArray(list)) continue;
      for (const change of list) {
        if (typeof change.IsValid === 'function' && !change.IsValid()) continue;
        const current = change.GetUserName?.()?.trim() ?? '';
        if (!match.has(current) || current === toName) continue;
        if (typeof change.SetUserName === 'function') {
          change.SetUserName(toName);
          updated += 1;
        }
      }
    }
  }
  for (const para of logic?.Content ?? []) {
    const info = para.GetReviewInfo?.();
    const current = info?.GetUserName?.()?.trim() ?? '';
    if (info && match.has(current) && current !== toName && typeof info.SetUserName === 'function') {
      info.SetUserName(toName);
    }
  }
  if (updated > 0) {
    api.WordControl?.m_oDrawingDocument?.ClearCachePages();
    api.WordControl?.m_oDrawingDocument?.FirePaint();
    logic?.UpdateInterface?.(true);
  }
  return updated;
}

/** Opt-in Word review session. Do not change the file's global tracking setting. */
export function configureWordReview(name: unknown, signal: AbortSignal, assistantId: string, reauthorFrom?: unknown) {
  if (
    name !== undefined &&
    (typeof name !== 'string' || !name.trim() || name.trim().length > 64 || /[\p{Cc}\p{Cf}]/u.test(name))
  ) {
    throw new AiEditError('invalid reviewer name', 'BAD_ARGUMENT');
  }
  const api = requireEditorContext().api as unknown as WordApi;
  if (!api.WordControl?.m_oLogicDocument || !api.asc_SetLocalTrackRevisions)
    throw new AiEditError('open a Word document first', 'NOT_WORD');
  if (getReadonlyMode() || api.isViewMode || api.canEdit?.() === false)
    throw new AiEditError('document is read-only', 'READ_ONLY');
  const user = api.DocInfo?.get_UserInfo();
  if (!user || user.get_Id() === assistantId) throw new AiEditError('reviewer unavailable', 'NOT_READY');
  const win = document.querySelector<HTMLIFrameElement>('iframe[name="frameEditor"]')
    ?.contentWindow as unknown as WordWindow | null;
  if (configured !== signal) {
    if (win?.Asc?.editor !== api || !win.AscWord?.Run?.prototype?.GetReviewColor || !win.AscCommonWord?.CDocumentColor)
      throw new AiEditError('review colors unavailable', 'NOT_READY');
    const initialName = user.get_FullName();
    const initialId = user.get_Id();
    signal.addEventListener(
      'abort',
      () => {
        user.put_Id(initialId);
        user.put_FullName(initialName);
        if (configured === signal) configured = null;
      },
      { once: true },
    );
    api.asc_SetLocalTrackRevisions(true);
    api.asc_SetDisplayModeInReview(win.Asc.c_oAscDisplayModeInReview.Edit);
    reviewInk(win, signal);
    fitSheet(win as unknown as Window, api, signal);
    configured = signal;
  }
  let reauthored = 0;
  const previousName = user.get_FullName();
  if (typeof name === 'string') {
    const nextName = name.trim();
    if (nextName !== previousName) {
      // Word coalesces adjacent changes by local author id. Keep earlier signatures
      // intact even when the next keystroke is adjacent to the last revision.
      user.put_Id(crypto.randomUUID());
      user.put_FullName(nextName);
    }
    const fromList =
      typeof reauthorFrom === 'string'
        ? [reauthorFrom]
        : Array.isArray(reauthorFrom)
          ? reauthorFrom.filter((v): v is string => typeof v === 'string')
          : [];
    if (fromList.length > 0) {
      reauthored = reauthorTrackedChanges(api, fromList, nextName);
      if (reauthored > 0) win?.__lsdMarkupRail?.refresh?.();
    }
  }
  return {
    reviewerName: user.get_FullName(),
    tracking: api.asc_IsTrackRevisions(),
    ...(reauthored > 0 ? { reauthored } : {}),
  };
}

/** The lawyer whose name the open document's own revisions carry: a review suggestion is written as theirs. */
export function currentReviewer(): Assistant {
  const user = (requireEditorContext().api as unknown as WordApi).DocInfo?.get_UserInfo();
  if (!configured || !user) throw new AiEditError('start the Word review first', 'NOT_READY');
  return { id: user.get_Id(), name: user.get_FullName() };
}
