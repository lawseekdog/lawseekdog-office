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
    m_oLogicDocument?: unknown;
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
 * Keep the A4 sheet fitted to the editor viewport width across both narrow and wide containers,
 * yielding immediately if the lawyer manually picks a fixed zoom level.
 */
function fitSheet(api: WordApi) {
  const control = api.WordControl;
  if (!control || !api.zoomFitToWidth) return;
  if (control.m_nZoomType !== 1) api.zoomFitToWidth();
}

/** Opt-in Word review session. Do not change the file's global tracking setting. */
export function configureWordReview(name: unknown, signal: AbortSignal, assistantId: string) {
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
  if (configured !== signal) {
    const win = document.querySelector<HTMLIFrameElement>('iframe[name="frameEditor"]')
      ?.contentWindow as unknown as WordWindow | null;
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
    fitSheet(api);
    configured = signal;
  }
  if (typeof name === 'string' && name.trim() !== user.get_FullName()) {
    // Word coalesces adjacent changes by local author id. Keep earlier signatures
    // intact even when the next keystroke is adjacent to the last revision.
    user.put_Id(crypto.randomUUID());
    user.put_FullName(name.trim());
  }
  return { reviewerName: user.get_FullName(), tracking: api.asc_IsTrackRevisions() };
}

/** The lawyer whose name the open document's own revisions carry: a review suggestion is written as theirs. */
export function currentReviewer(): Assistant {
  const user = (requireEditorContext().api as unknown as WordApi).DocInfo?.get_UserInfo();
  if (!configured || !user) throw new AiEditError('start the Word review first', 'NOT_READY');
  return { id: user.get_Id(), name: user.get_FullName() };
}
