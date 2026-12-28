/**
 * 22. Word tracked-changes presentation polish (Scheme A):
 *
 *  1) Hide non-printing paragraph marks (`¶`) on tracked-change paragraphs while the toolbar's formatting-marks toggle
 *     (`ShowParaMarks`) is off. ONLYOFFICE's `handleParagraphMark` draws `CRunParagraphMark` whenever
 *     `ShowParaMarks || (!sectionPr && reviewColor)`, littering every inserted clause with a trailing green `¶` even
 *     though formatting marks are turned off. The underlying OOXML `<w:pPr><w:rPr><w:ins/></w:rPr></w:pPr>` is left
 *     intact so exported `.docx` files remain valid in Word/WPS and rejecting an inserted clause removes its newline.
 *  2) Collapse redundant "Paragraph Inserted" / "Paragraph Deleted" (`ParaAdd` / `ParaRem`) cards when the same
 *     paragraph already carries a matching `TextAdd` / `TextRem` card by the same author, and accept/reject the paired
 *     paragraph mark together when the user clicks Accept (`✓`) or Reject (`×`).
 *  3) Capture the exact in-document revision/comment anchor coordinates from `ReviewPopover.setLeftTop` so the
 *     right-side markup card draws a subtle dashed SVG connector line back to its spot in the A4 page (matching Word /
 *     WPS review ergonomics) while keeping the card strictly outside the page.
 */

/** Pure geometry for the dashed connector linking a text anchor on the A4 page to the markup card beside it. */
export interface ConnectorInput {
  readonly anchorX: number;
  readonly anchorY: number;
  readonly pageRight: number;
  readonly cardLeft: number;
  readonly cardTop: number;
  readonly cardBottom: number;
  readonly viewWidth: number;
  readonly viewHeight: number;
}

export interface ConnectorLayout {
  readonly visible: boolean;
  readonly startX: number;
  readonly startY: number;
  readonly elbowX: number;
  readonly endX: number;
  readonly endY: number;
  readonly path: string;
}

const CARD_ATTACH_INSET = 14;
const ELBOW_MARGIN = 2;

/**
 * Computes a crisp Word/WPS-style dashed connector path from the revision anchor `(anchorX, anchorY)` horizontally to
 * the A4 page's right edge and smoothly across the gap to the card's left border. All coordinates are in `#id_viewer`
 * CSS pixels.
 */
export function connectorGeometry(input: ConnectorInput): ConnectorLayout {
  const { anchorX, anchorY, pageRight, cardLeft, cardTop, cardBottom, viewWidth, viewHeight } = input;
  const hidden: ConnectorLayout = {
    visible: false,
    startX: 0,
    startY: 0,
    elbowX: 0,
    endX: 0,
    endY: 0,
    path: '',
  };
  if (
    !Number.isFinite(anchorX) ||
    !Number.isFinite(anchorY) ||
    viewWidth <= 0 ||
    viewHeight <= 0 ||
    cardLeft <= 0 ||
    cardLeft >= viewWidth ||
    cardBottom <= 0 ||
    cardTop >= viewHeight ||
    anchorY < 0 ||
    anchorY > viewHeight
  ) {
    return hidden;
  }

  const endX = Math.round(cardLeft);
  const startX = Math.round(Math.max(0, Math.min(anchorX, endX - 4)));
  const startY = Math.round(anchorY) + 0.5;
  const minAttach = cardTop + Math.min(CARD_ATTACH_INSET, Math.max(0, (cardBottom - cardTop) / 2));
  const maxAttach = Math.max(
    minAttach,
    cardBottom - Math.min(CARD_ATTACH_INSET, Math.max(0, (cardBottom - cardTop) / 2)),
  );
  const endY = Math.round(Math.max(minAttach, Math.min(anchorY, maxAttach))) + 0.5;
  const elbowX = Math.max(startX, Math.min(Math.round(pageRight) + ELBOW_MARGIN, endX - 6));

  const path =
    Math.abs(startY - endY) < 0.5
      ? `M ${startX} ${startY} L ${endX} ${endY}`
      : `M ${startX} ${startY} L ${elbowX} ${startY} C ${Math.round((elbowX + endX) / 2)} ${startY} ${Math.round((elbowX + endX) / 2)} ${endY} ${endX} ${endY}`;

  return { visible: true, startX, startY, elbowX, endX, endY, path };
}

export interface ReviewChangeDataLike {
  get_Type?: () => number;
  GetType?: () => number;
  get_MoveType?: () => number;
  get_Paragraph?: () => unknown;
  GetElement?: () => unknown;
  get_UserId?: () => string | null;
  GetUserId?: () => string | null;
  get_UserName?: () => string | null;
  GetUserName?: () => string | null;
  IsValid?: () => boolean;
}

export interface ReviewChangeModelLike {
  get(attr: string): unknown;
}

export interface RevisionTypeCodes {
  readonly TextAdd: number;
  readonly TextRem: number;
  readonly ParaAdd: number;
  readonly ParaRem: number;
  readonly NoMove: number;
}

function changeParagraph(data: ReviewChangeDataLike | undefined): unknown {
  if (!data) return undefined;
  return typeof data.get_Paragraph === 'function' ? data.get_Paragraph() : data.GetElement?.();
}

function isPlainMove(data: ReviewChangeDataLike | undefined, noMove: number): boolean {
  if (!data || typeof data.get_MoveType !== 'function') return true;
  return data.get_MoveType() === noMove;
}

/**
 * Hides redundant `ParaAdd` / `ParaRem` entries when a matching `TextAdd` / `TextRem` from the same author on the same
 * paragraph is already shown in the popover, returning both the kept models and a map from each text change to its
 * paired paragraph change so Accept / Reject settles both cleanly.
 */
export function collapseRedundantParaChanges<T extends ReviewChangeModelLike>(
  models: readonly T[],
  types: RevisionTypeCodes,
): { readonly visible: T[]; readonly paired: Map<ReviewChangeDataLike, ReviewChangeDataLike> } {
  const paired = new Map<ReviewChangeDataLike, ReviewChangeDataLike>();
  const hidden = new Set<T>();
  const claimedText = new Set<ReviewChangeDataLike>();

  const tryPair = (paraModel: T, wantedTextType: number) => {
    const paraData = paraModel.get('changedata') as ReviewChangeDataLike | undefined;
    if (!paraData || !isPlainMove(paraData, types.NoMove)) return;
    const paraUser = paraModel.get('userid');
    const paraEditable = Boolean(paraModel.get('editable'));
    const paraElem = changeParagraph(paraData);

    const match = models.find((candidate) => {
      if (candidate === paraModel || candidate.get('type') !== wantedTextType) return false;
      if (candidate.get('userid') !== paraUser || Boolean(candidate.get('editable')) !== paraEditable) return false;
      const textData = candidate.get('changedata') as ReviewChangeDataLike | undefined;
      if (!textData || claimedText.has(textData) || !isPlainMove(textData, types.NoMove)) return false;
      const textElem = changeParagraph(textData);
      if (paraElem !== undefined && textElem !== undefined) return paraElem === textElem;
      return true;
    });
    if (!match) return;
    const textData = match.get('changedata') as ReviewChangeDataLike;
    claimedText.add(textData);
    paired.set(textData, paraData);
    hidden.add(paraModel);
  };

  for (const model of models) {
    const type = model.get('type');
    if (type === types.ParaAdd) tryPair(model, types.TextAdd);
    else if (type === types.ParaRem) tryPair(model, types.TextRem);
  }

  return {
    visible: models.filter((model) => !hidden.has(model)),
    paired,
  };
}

interface SelectionBoundPoint {
  readonly X: number;
  readonly Y: number;
  readonly W?: number;
  readonly H?: number;
  readonly Page: number;
}

interface ParagraphLike {
  IsParagraph?: () => boolean;
  IsEmpty?: () => boolean;
  GetReviewType?: () => number;
  GetSelectionBounds?: () => {
    Start?: SelectionBoundPoint | null;
    End?: SelectionBoundPoint | null;
    Direction?: number;
  } | null;
  Get_ParentTextTransform?: () => { TransformPointY?: (x: number, y: number) => number } | null;
}

interface ReviewSdkWindow {
  AscWord?: {
    CRunParagraphMark?: {
      prototype?: {
        Draw?: (this: { SectionEnd?: unknown }, x: number, y: number, g: unknown) => unknown;
      };
    };
  };
  AscCommon?: {
    loadSdk?: (kind: string, onLoad?: () => void, onError?: () => void) => unknown;
  };
  Asc?: {
    c_oAscRevisionsChangeType?: Record<string, number>;
    c_oAscRevisionsMove?: Record<string, number>;
    editor?: {
      ShowParaMarks?: boolean;
      get_ShowParaMarks?: () => boolean;
      asc_AcceptChanges?: (change: unknown) => void;
      asc_RejectChanges?: (change: unknown) => void;
      WordControl?: {
        m_dScrollY?: number;
        OnRePaintAttack?: () => void;
        m_oDrawingDocument?: {
          m_arrPages?: { drawingPage: { left: number; right: number } }[];
          m_lDrawingFirst?: number;
          m_lDrawingEnd?: number;
          ConvertCoordsToCursorWR?: (x: number, y: number, page: number) => { X: number; Y: number } | null;
        };
        m_oLogicDocument?: {
          Content?: ParagraphLike[];
          StartAction?: (description: number) => void;
          FinalizeAction?: () => void;
          Internal_Content_Remove?: (at: number, count: number) => void;
          Recalculate?: () => void;
          UpdateInterface?: (force: boolean) => void;
          TrackRevisionsManager?: {
            SelectedChanges?: ReviewChangeDataLike[];
            Get_AllChanges?: () => Record<string, ReviewChangeDataLike[]>;
          };
        };
      };
    };
  };
  Common?: {
    Views?: {
      ReviewPopover?: {
        prototype?: {
          arrowPosX?: number;
          arrowPosY?: number;
          leftX?: number;
          setLeftTop?: (t?: number, e?: number, i?: number, n?: boolean, o?: boolean) => unknown;
        };
      };
    };
    Controllers?: {
      ReviewChanges?: {
        prototype?: {
          api?: {
            asc_AcceptChanges?: (change: unknown) => void;
            asc_RejectChanges?: (change: unknown) => void;
          };
          readSDKChange?: (changes: unknown[]) => ReviewChangeModelLike[];
          onAcceptClick?: (changeData: unknown, menuItem?: unknown, third?: unknown) => unknown;
          onRejectClick?: (changeData: unknown, menuItem?: unknown, third?: unknown) => unknown;
        };
      };
    };
  };
  __ooReviewParaMarksPatched?: boolean;
  __ooReviewParaMarksLoadHooked?: boolean;
  __ooReviewPopoverPolished?: boolean;
}

/** AscDFH.historydescription_Document_RejectRevisionChange */
const REJECT_REVISION = 298;
/** reviewtype_Add on a Word paragraph. */
const REVIEW_TYPE_ADD = 2;

function isShowParaMarks(ascWin: ReviewSdkWindow): boolean {
  const api = ascWin.Asc?.editor;
  if (!api) return false;
  return typeof api.get_ShowParaMarks === 'function' ? Boolean(api.get_ShowParaMarks()) : Boolean(api.ShowParaMarks);
}

function patchParaMarkDraw(ascWin: ReviewSdkWindow): boolean {
  if (ascWin.__ooReviewParaMarksPatched) return true;
  const proto = ascWin.AscWord?.CRunParagraphMark?.prototype;
  const origDraw = proto?.Draw;
  if (!proto || typeof origDraw !== 'function') return false;
  proto.Draw = function (this: { SectionEnd?: unknown }, x: number, y: number, g: unknown) {
    if (!this.SectionEnd && !isShowParaMarks(ascWin)) return;
    return origDraw.call(this, x, y, g);
  };
  ascWin.__ooReviewParaMarksPatched = true;
  ascWin.Asc?.editor?.WordControl?.OnRePaintAttack?.();
  return true;
}

/**
 * Suppresses ONLYOFFICE's forced drawing of colored `¶` paragraph marks on tracked-change paragraphs whenever the
 * editor's `ShowParaMarks` toggle is off. Handles both eager and lazy-loaded (`sdk-all.js`) Word runtimes.
 */
export function installHiddenReviewParaMarksGuard(win: Window): boolean {
  const ascWin = win as unknown as ReviewSdkWindow;
  if (patchParaMarkDraw(ascWin)) return true;
  const common = ascWin.AscCommon;
  if (common && typeof common.loadSdk === 'function' && !ascWin.__ooReviewParaMarksLoadHooked) {
    const origLoadSdk = common.loadSdk;
    common.loadSdk = function (kind: string, onLoad?: () => void, onError?: () => void) {
      return origLoadSdk.call(
        this,
        kind,
        () => {
          try {
            patchParaMarkDraw(ascWin);
          } catch {
            /* best effort */
          }
          onLoad?.();
        },
        onError,
      );
    };
    ascWin.__ooReviewParaMarksLoadHooked = true;
  }
  return Boolean(ascWin.__ooReviewParaMarksPatched);
}

export interface PopoverAnchor {
  readonly rawX: number;
  readonly rawY: number;
  readonly pageLeftAtSet: number | null;
  readonly scrollYAtSet: number | null;
}

export interface ReviewPopoverPolish {
  /** Latest in-document anchor in `#editor_sdk` CSS pixels (exact text-end when available, else popover anchor). */
  liveAnchor(): { readonly x: number; readonly y: number; readonly live: boolean } | null;
  /** Raw anchor reported by ONLYOFFICE `setLeftTop` (fallback for comments or unmeasured ranges). */
  anchor(): PopoverAnchor | null;
  /** Re-sync anchor reference when scrolling horizontally or vertically. */
  currentPageLeft(): number | null;
  currentScrollY(): number | null;
}

function liveChangesOf(ascWin: ReviewSdkWindow): ReviewChangeDataLike[] {
  const map = ascWin.Asc?.editor?.WordControl?.m_oLogicDocument?.TrackRevisionsManager?.Get_AllChanges?.();
  if (!map) return [];
  const out: ReviewChangeDataLike[] = [];
  for (const list of Object.values(map)) {
    if (Array.isArray(list)) out.push(...list);
  }
  return out;
}

function changeTypeOf(data: ReviewChangeDataLike | undefined): number | undefined {
  if (!data) return undefined;
  return typeof data.GetType === 'function' ? data.GetType() : data.get_Type?.();
}

function changeUserIdOf(data: ReviewChangeDataLike | undefined): string | null | undefined {
  if (!data) return undefined;
  return typeof data.GetUserId === 'function' ? data.GetUserId() : data.get_UserId?.();
}

function findLiveParaChange(
  ascWin: ReviewSdkWindow,
  paraData: ReviewChangeDataLike | undefined,
  paraElem: unknown,
  paraType: number | undefined,
  userId?: string | null,
): ReviewChangeDataLike | null {
  if (paraData && typeof paraData.IsValid === 'function' && paraData.IsValid()) return paraData;
  if (paraElem === undefined || paraType === undefined) return null;
  return (
    liveChangesOf(ascWin).find(
      (item) =>
        (typeof item.IsValid !== 'function' || item.IsValid()) &&
        changeTypeOf(item) === paraType &&
        changeParagraph(item) === paraElem &&
        (userId === undefined || changeUserIdOf(item) === userId),
    ) ?? null
  );
}

/**
 * Resolves the exact character-end pixel coordinate (in `#editor_sdk` CSS pixels) of the currently selected tracked
 * change, using ONLYOFFICE's own `Paragraph.GetSelectionBounds()` and `ConvertCoordsToCursorWR()`.
 */
function resolveSelectedChangeTextAnchor(ascWin: ReviewSdkWindow): { readonly x: number; readonly y: number } | null {
  const wc = ascWin.Asc?.editor?.WordControl;
  const drawing = wc?.m_oDrawingDocument;
  const selected = wc?.m_oLogicDocument?.TrackRevisionsManager?.SelectedChanges;
  if (!drawing || typeof drawing.ConvertCoordsToCursorWR !== 'function' || !selected?.length) return null;
  const first = selected[0];
  const para = changeParagraph(first) as ParagraphLike | undefined;
  if (!para || typeof para.GetSelectionBounds !== 'function') return null;
  const bounds = para.GetSelectionBounds();
  const end = bounds?.End;
  const start = bounds?.Start;
  if (!end || !Number.isFinite(end.X) || !Number.isFinite(end.Y) || !Number.isFinite(end.Page)) return null;

  const xMm = end.X + (typeof end.W === 'number' && Number.isFinite(end.W) ? end.W : 0);
  let yMm =
    typeof end.H === 'number' && end.H > 0
      ? end.Y + end.H / 2
      : start && Number.isFinite(start.Y) && start.Page === end.Page
        ? (start.Y + end.Y) / 2
        : end.Y;
  const transform = para.Get_ParentTextTransform?.();
  if (transform && typeof transform.TransformPointY === 'function') {
    yMm = transform.TransformPointY(xMm, yMm);
  }
  const pt = drawing.ConvertCoordsToCursorWR(xMm, yMm, end.Page);
  if (!pt || !Number.isFinite(pt.X) || !Number.isFinite(pt.Y)) return null;
  return { x: pt.X, y: pt.Y };
}

/**
 * Installs popover anchor tracking (for the dashed SVG connector) and redundant `ParaAdd`/`ParaRem` collapsing on a
 * Word (`DE`) editor window. Idempotent per window.
 */
export function installReviewPopoverPolish(win: Window, onAnchor: () => void): ReviewPopoverPolish {
  const ascWin = win as unknown as ReviewSdkWindow;

  const currentPageLeft = (): number | null => {
    const doc = ascWin.Asc?.editor?.WordControl?.m_oDrawingDocument;
    if (!doc?.m_arrPages?.length) return null;
    const first = Math.max(0, doc.m_lDrawingFirst ?? 0);
    const page = doc.m_arrPages[first] ?? doc.m_arrPages[0];
    return page ? page.drawingPage.left : null;
  };

  const currentScrollY = (): number | null => {
    const y = ascWin.Asc?.editor?.WordControl?.m_dScrollY;
    return typeof y === 'number' && Number.isFinite(y) ? y : null;
  };

  let latestAnchor: PopoverAnchor | null = null;
  let pairedParas = new WeakMap<ReviewChangeDataLike, ReviewChangeDataLike>();

  const patchOnce = () => {
    if (ascWin.__ooReviewPopoverPolished) return;

    const popoverProto = ascWin.Common?.Views?.ReviewPopover?.prototype;
    const origSetLeftTop = popoverProto?.setLeftTop;
    if (popoverProto && typeof origSetLeftTop === 'function') {
      popoverProto.setLeftTop = function (t?: number, e?: number, i?: number, n?: boolean, o?: boolean) {
        if (!n && typeof t === 'number' && typeof e === 'number' && Number.isFinite(t) && Number.isFinite(e)) {
          latestAnchor = {
            rawX: t,
            rawY: e,
            pageLeftAtSet: currentPageLeft(),
            scrollYAtSet: currentScrollY(),
          };
        }
        const result = origSetLeftTop.call(this, t, e, i, n, o);
        if (latestAnchor) onAnchor();
        return result;
      };
    }

    const ctrlProto = ascWin.Common?.Controllers?.ReviewChanges?.prototype;
    const types = ascWin.Asc?.c_oAscRevisionsChangeType;
    const moveTypes = ascWin.Asc?.c_oAscRevisionsMove;
    if (
      ctrlProto &&
      typeof ctrlProto.readSDKChange === 'function' &&
      types &&
      typeof types.TextAdd === 'number' &&
      typeof types.ParaAdd === 'number'
    ) {
      const codes: RevisionTypeCodes = {
        TextAdd: types.TextAdd,
        TextRem: types.TextRem,
        ParaAdd: types.ParaAdd,
        ParaRem: types.ParaRem,
        NoMove: moveTypes?.NoMove ?? 0,
      };
      const origRead = ctrlProto.readSDKChange;
      ctrlProto.readSDKChange = function (changes: unknown[]) {
        const models = origRead.call(this, changes);
        if (!Array.isArray(models) || models.length < 2) return models;
        const { visible, paired } = collapseRedundantParaChanges(models, codes);
        for (const [textData, paraData] of paired) pairedParas.set(textData, paraData);
        return visible;
      };

      const resolvePairedPara = (
        changeData: unknown,
      ): {
        paraData: ReviewChangeDataLike;
        paraElem: unknown;
        paraType: number;
        userId: string | null | undefined;
      } | null => {
        if (!changeData || typeof changeData !== 'object') return null;
        const textData = changeData as ReviewChangeDataLike;
        const cached = pairedParas.get(textData);
        if (cached) {
          pairedParas.delete(textData);
          const cachedType = changeTypeOf(cached);
          if (cachedType !== undefined) {
            return {
              paraData: cached,
              paraElem: changeParagraph(cached) ?? changeParagraph(textData),
              paraType: cachedType,
              userId: changeUserIdOf(textData),
            };
          }
        }
        // When opened via `office:revision-show` or Next Change, `SelectedChanges` holds only the `TextAdd`/`TextRem`,
        // so `readSDKChange` never saw its sibling `ParaAdd`/`ParaRem` on the same paragraph. Look it up live instead.
        if (!isPlainMove(textData, codes.NoMove)) return null;
        const type = changeTypeOf(textData);
        const wantedParaType =
          type === codes.TextAdd ? codes.ParaAdd : type === codes.TextRem ? codes.ParaRem : undefined;
        if (wantedParaType === undefined) return null;
        const paraElem = changeParagraph(textData);
        if (!paraElem) return null;
        const userId = changeUserIdOf(textData);
        const live = findLiveParaChange(ascWin, undefined, paraElem, wantedParaType, userId);
        if (!live || !isPlainMove(live, codes.NoMove)) return null;
        return { paraData: live, paraElem, paraType: wantedParaType, userId };
      };

      const hasRemainingTextChanges = (paraElem: unknown): boolean =>
        liveChangesOf(ascWin).some((item) => {
          if (typeof item.IsValid === 'function' && !item.IsValid()) return false;
          if (changeParagraph(item) !== paraElem) return false;
          const t = changeTypeOf(item);
          return t === codes.TextAdd || t === codes.TextRem;
        });

      const settlePaired = (
        origAccept: ((c: unknown) => void) | undefined,
        origReject: ((c: unknown) => void) | undefined,
        editorSelf: unknown,
        mode: 'accept' | 'reject',
        paraData: ReviewChangeDataLike,
        paraElem: unknown,
        paraType: number,
        userId: string | null | undefined,
      ) => {
        if (mode === 'reject' && paraType === codes.ParaAdd && paraElem) {
          const logic = ascWin.Asc?.editor?.WordControl?.m_oLogicDocument;
          const content = logic?.Content;
          const paraObj = paraElem as ParagraphLike;
          // Only remove the inserted paragraph when rejecting the text left it empty.
          if (!paraObj.IsEmpty?.()) return;
          const at = content ? content.indexOf(paraObj) : -1;
          if (
            logic &&
            content &&
            at >= 0 &&
            content.length > 1 &&
            paraObj.IsParagraph?.() &&
            paraObj.GetReviewType?.() === REVIEW_TYPE_ADD
          ) {
            logic.StartAction?.(REJECT_REVISION);
            logic.Internal_Content_Remove?.(at, 1);
            logic.Recalculate?.();
            logic.UpdateInterface?.(true);
            logic.FinalizeAction?.();
            return;
          }
        }
        if (mode === 'accept' && paraType === codes.ParaAdd && hasRemainingTextChanges(paraElem)) return;
        const live = findLiveParaChange(ascWin, paraData, paraElem, paraType, userId);
        if (!live) return;
        if (mode === 'accept') origAccept?.call(editorSelf, live);
        else origReject?.call(editorSelf, live);
      };

      // Backbone pre-binds ReviewChanges controller handlers (`_.bind(this.onAcceptClick, this)`) at boot,
      // so intercept at the live `Asc.editor` API boundary they invoke on every Accept / Reject click.
      const editorApi = ascWin.Asc?.editor;
      const origAcceptApi = editorApi?.asc_AcceptChanges;
      const origRejectApi = editorApi?.asc_RejectChanges;
      if (editorApi && typeof origAcceptApi === 'function') {
        editorApi.asc_AcceptChanges = function (changeData: unknown) {
          const paired = resolvePairedPara(changeData);
          const result = origAcceptApi.call(this, changeData);
          if (paired) {
            try {
              settlePaired(
                origAcceptApi,
                origRejectApi,
                this,
                'accept',
                paired.paraData,
                paired.paraElem,
                paired.paraType,
                paired.userId,
              );
            } catch {
              /* primary accept already succeeded */
            }
          }
          return result;
        };
      }

      if (editorApi && typeof origRejectApi === 'function') {
        editorApi.asc_RejectChanges = function (changeData: unknown) {
          const paired = resolvePairedPara(changeData);
          const result = origRejectApi.call(this, changeData);
          if (paired) {
            try {
              settlePaired(
                origAcceptApi,
                origRejectApi,
                this,
                'reject',
                paired.paraData,
                paired.paraElem,
                paired.paraType,
                paired.userId,
              );
            } catch {
              /* primary reject already succeeded */
            }
          }
          return result;
        };
      }
    }

    if (popoverProto && ctrlProto && ascWin.Asc?.editor) ascWin.__ooReviewPopoverPolished = true;
  };

  patchOnce();

  return {
    liveAnchor() {
      patchOnce();
      const exact = resolveSelectedChangeTextAnchor(ascWin);
      if (exact) return { x: exact.x, y: exact.y, live: true };
      return latestAnchor ? { x: latestAnchor.rawX, y: latestAnchor.rawY, live: false } : null;
    },
    anchor() {
      patchOnce();
      return latestAnchor;
    },
    currentPageLeft,
    currentScrollY,
  };
}
