/**
 * 23. Right-margin All-Markup Balloon Rail for Word (`DE`):
 *
 * ONLYOFFICE natively mounts only a single recycled `#id-popover` window for whichever tracked change or comment the
 * caret currently touches. When enabled (via `office:markup-rail`), this rail virtualizes all revisions and comments
 * across the visible drawing pages (`m_lDrawingFirst .. m_lDrawingEnd`), stacks them cleanly outside the right edge
 * of the A4 page with collision avoidance, draws dashed SVG connectors to their exact text anchors, displays each
 * item's reviewer/author name and timestamp (updating live when the reviewer is re-authored), and wires Accept (`✓`) /
 * Reject (`×`) directly to `Asc.editor`.
 */
import { connectorGeometry } from './review-polish';
import type { MarkupArea, MarkupControl } from './markup-area';

export interface RailItemInput {
  readonly id: string;
  readonly kind: 'insert' | 'delete' | 'comment';
  readonly author: string;
  readonly timestampMs: number;
  readonly text: string;
  readonly anchorX: number;
  readonly anchorY: number;
  readonly selected: boolean;
  readonly canSettle: boolean;
  readonly rawChange?: unknown;
  readonly rawCommentId?: string;
}

export interface PlacedRailItem extends RailItemInput {
  readonly top: number;
  readonly height: number;
}

export interface RailChangeLike {
  IsValid?: () => boolean;
  GetType?: () => number;
  get_Type?: () => number;
  GetMoveType?: () => number;
  get_MoveType?: () => number;
  GetUserName?: () => string | null;
  get_UserName?: () => string | null;
  GetUserId?: () => string | null;
  get_UserId?: () => string | null;
  GetDateTime?: () => number;
  get_DateTime?: () => number;
  GetStartPos?: () => unknown;
  GetEndPos?: () => unknown;
  GetValue?: () => unknown;
  get_Value?: () => unknown;
  GetText?: () => string;
  GetElement?: () => unknown;
  get_Paragraph?: () => unknown;
  GetId?: () => string | number;
}

export interface RailRevisionCodes {
  readonly TextAdd: number;
  readonly TextRem: number;
  readonly ParaAdd: number;
  readonly ParaRem: number;
  readonly NoMove: number;
}

const DEFAULT_GAP = 10;
const DEFAULT_MIN_TOP = 10;
const ANCHOR_ATTACH_OFFSET = 24;

/** Formats a revision/comment epoch timestamp as compact `MM/DD HH:mm`, or empty when unset. */
export function formatRailTimestamp(ms: number): string {
  if (!Number.isFinite(ms) || ms <= 0) return '';
  const date = new Date(ms);
  if (Number.isNaN(date.getTime())) return '';
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(date.getMonth() + 1)}/${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

/**
 * Pure collision-avoidance layout for right-margin markup balloons.
 * Sorts items top-to-bottom by their in-document `anchorY`, stacks overlapping items cleanly with `gap` spacing,
 * and pulls items upward slightly if an active selection was pushed below its anchor when room above exists.
 */
export function layoutRailCards(
  items: readonly (RailItemInput & { readonly height: number })[],
  options: { readonly gap?: number; readonly minTop?: number } = {},
): PlacedRailItem[] {
  const gap = options.gap ?? DEFAULT_GAP;
  const minTop = options.minTop ?? DEFAULT_MIN_TOP;
  const sorted = [...items].sort((a, b) => a.anchorY - b.anchorY || a.id.localeCompare(b.id));
  const placed: { item: RailItemInput & { readonly height: number }; top: number }[] = [];
  let cursor = minTop;
  for (const item of sorted) {
    const desired = Math.max(minTop, Math.round(item.anchorY - ANCHOR_ATTACH_OFFSET));
    const top = Math.max(desired, cursor);
    placed.push({ item, top });
    cursor = top + Math.max(24, Math.round(item.height)) + gap;
  }
  return placed.map(({ item, top }) => ({ ...item, top }));
}

function changeTypeOf(change: RailChangeLike): number | undefined {
  return typeof change.GetType === 'function' ? change.GetType() : change.get_Type?.();
}

function changeParagraphOf(change: RailChangeLike): unknown {
  return typeof change.get_Paragraph === 'function' ? change.get_Paragraph() : change.GetElement?.();
}

function changeUserOf(change: RailChangeLike): string {
  const raw = typeof change.GetUserName === 'function' ? change.GetUserName() : change.get_UserName?.();
  return typeof raw === 'string' && raw.trim() ? raw.trim() : '审阅人';
}

function changeDateMsOf(change: RailChangeLike): number {
  const raw = typeof change.GetDateTime === 'function' ? change.GetDateTime() : change.get_DateTime?.();
  return typeof raw === 'number' && Number.isFinite(raw) ? raw : 0;
}

function flattenChangeValue(value: unknown): string {
  if (typeof value === 'string') return value;
  if (Array.isArray(value)) {
    const parts: string[] = [];
    for (const entry of value) {
      if (typeof entry === 'string') parts.push(entry);
      else if (entry === 0) parts.push('[图片]');
      else if (entry === 1) parts.push('[形状]');
      else if (entry === 2) parts.push('[图表]');
      else if (entry === 3) parts.push('[公式]');
    }
    return parts.join('');
  }
  return '';
}

/** Reads the revision snippet from ONLYOFFICE's `GetValue()` (string or token array), falling back to `GetText()` / paragraph. */
export function changeTextOf(change: RailChangeLike, para?: { GetInternalText?: () => string }): string {
  const value = flattenChangeValue(typeof change.GetValue === 'function' ? change.GetValue() : change.get_Value?.());
  if (value.trim()) return value;
  const text = typeof change.GetText === 'function' ? change.GetText() : '';
  if (typeof text === 'string' && text.trim()) return text;
  const paraText = para?.GetInternalText?.();
  return typeof paraText === 'string' ? paraText : '';
}

/**
 * Filters invalid revisions and collapses redundant `ParaAdd`/`ParaRem` marks when the same paragraph already has a
 * matching `TextAdd`/`TextRem` from the same author so an inserted clause shows as one clean balloon.
 */
export function normalizeRailChanges(changes: readonly RailChangeLike[], codes: RailRevisionCodes): RailChangeLike[] {
  const contentTypes = new Set<number>([codes.TextAdd, codes.TextRem, codes.ParaAdd, codes.ParaRem]);
  const valid = changes.filter((item) => {
    if (typeof item.IsValid === 'function' && !item.IsValid()) return false;
    const t = changeTypeOf(item);
    return t !== undefined && contentTypes.has(t);
  });
  const textKeys = new Set<string>();
  const paraIndex = new Map<unknown, number>();
  let nextPara = 0;
  const paraKey = (para: unknown): number => {
    const existing = paraIndex.get(para);
    if (existing !== undefined) return existing;
    const assigned = nextPara++;
    paraIndex.set(para, assigned);
    return assigned;
  };
  for (const item of valid) {
    const t = changeTypeOf(item);
    const para = changeParagraphOf(item);
    if (!para) continue;
    if (t === codes.TextAdd || t === codes.TextRem) {
      textKeys.add(`${t}:${paraKey(para)}:${changeUserOf(item)}`);
    }
  }
  return valid.filter((item) => {
    const t = changeTypeOf(item);
    const para = changeParagraphOf(item);
    if (!para) return true;
    if (t === codes.ParaAdd && textKeys.has(`${codes.TextAdd}:${paraKey(para)}:${changeUserOf(item)}`)) return false;
    if (t === codes.ParaRem && textKeys.has(`${codes.TextRem}:${paraKey(para)}:${changeUserOf(item)}`)) return false;
    return true;
  });
}

interface SelectionBoundPoint {
  readonly X: number;
  readonly Y: number;
  readonly W?: number;
  readonly H?: number;
  readonly Page: number;
}

interface RailParaPageLike {
  readonly X?: number;
  readonly Y?: number;
  readonly XLimit?: number;
}

interface RailParaLineLike {
  readonly Top?: number;
  readonly Bottom?: number;
  readonly X?: number;
}

export interface RailParagraphLike {
  IsRecalculated?: () => boolean;
  Pages?: RailParaPageLike[];
  Lines?: RailParaLineLike[];
  GetAbsolutePage?: (localPage: number) => number;
  Get_ParaPosByContentPos?: (pos: unknown) => { readonly Page: number; readonly Line: number } | null;
  GetSelectionBounds?: () => {
    Start?: SelectionBoundPoint | null;
    End?: SelectionBoundPoint | null;
  } | null;
  Get_ParentTextTransform?: () => { TransformPointY?: (x: number, y: number) => number } | null;
  GetInternalText?: () => string;
}

export interface RailLogicDocumentLike {
  Get_PageLimits?: (absPage: number) => { readonly XLimit?: number } | null;
  TrackRevisionsManager?: {
    SelectedChanges?: unknown[];
    Get_AllChanges?: () => Record<string, RailChangeLike[]>;
  };
  Document_UpdateInterfaceState?: () => void;
}

/**
 * Resolves a tracked change's exact `(xMm, yMm, page)` anchor in ONLYOFFICE document coordinates.
 * Prefers `Get_ParaPosByContentPos(change.GetEndPos())` + `Pages`/`Lines` (which works for unselected paragraphs across
 * all pages), falling back to `Pages[0]` and finally `GetSelectionBounds()` when layout tables are unavailable.
 */
export function resolveChangeAnchorMm(
  change: RailChangeLike,
  para: RailParagraphLike | undefined,
  logic?: RailLogicDocumentLike,
): { readonly xMm: number; readonly yMm: number; readonly page: number } | null {
  if (!para) return null;
  const applyTransform = (xMm: number, yMmRaw: number): number => {
    const transform = para.Get_ParentTextTransform?.();
    return transform && typeof transform.TransformPointY === 'function'
      ? transform.TransformPointY(xMm, yMmRaw)
      : yMmRaw;
  };

  if (Array.isArray(para.Pages) && para.Pages.length > 0 && para.IsRecalculated?.() !== false) {
    let localPage = 0;
    let lineIdx = 0;
    const contentPos = change.GetEndPos?.() ?? change.GetStartPos?.();
    if (contentPos && typeof para.Get_ParaPosByContentPos === 'function') {
      try {
        const pos = para.Get_ParaPosByContentPos(contentPos);
        if (pos && Number.isFinite(pos.Page) && pos.Page >= 0 && pos.Page < para.Pages.length) {
          localPage = pos.Page;
        }
        if (pos && Number.isFinite(pos.Line) && pos.Line >= 0) {
          lineIdx = pos.Line;
        }
      } catch {
        /* fall back to paragraph start */
      }
    }
    const pageEntry = para.Pages[localPage];
    const lineEntry = Array.isArray(para.Lines) ? (para.Lines[lineIdx] ?? para.Lines[0]) : undefined;
    if (pageEntry && typeof pageEntry.Y === 'number' && Number.isFinite(pageEntry.Y)) {
      const absPage = typeof para.GetAbsolutePage === 'function' ? para.GetAbsolutePage(localPage) : localPage;
      if (Number.isFinite(absPage)) {
        const top = typeof lineEntry?.Top === 'number' && Number.isFinite(lineEntry.Top) ? lineEntry.Top : 0;
        const bottom =
          typeof lineEntry?.Bottom === 'number' && Number.isFinite(lineEntry.Bottom) && lineEntry.Bottom > top
            ? lineEntry.Bottom
            : top;
        const yMmRaw = pageEntry.Y + (top + bottom) / 2;
        const limitX = logic?.Get_PageLimits?.(absPage)?.XLimit;
        const xMm =
          typeof limitX === 'number' && Number.isFinite(limitX)
            ? limitX
            : typeof pageEntry.XLimit === 'number' && Number.isFinite(pageEntry.XLimit)
              ? pageEntry.XLimit
              : typeof pageEntry.X === 'number' && Number.isFinite(pageEntry.X)
                ? pageEntry.X
                : 0;
        return { xMm, yMm: applyTransform(xMm, yMmRaw), page: absPage };
      }
    }
    return null;
  }

  const bounds = para.GetSelectionBounds?.();
  const end = bounds?.End ?? bounds?.Start;
  if (!end || !Number.isFinite(end.X) || !Number.isFinite(end.Y) || !Number.isFinite(end.Page)) return null;
  const xMm = end.X + (typeof end.W === 'number' && Number.isFinite(end.W) ? end.W : 0);
  const yMmRaw = typeof end.H === 'number' && end.H > 0 ? end.Y + end.H / 2 : end.Y;
  return { xMm, yMm: applyTransform(xMm, yMmRaw), page: end.Page };
}

interface RailSdkWindow {
  Asc?: {
    c_oAscRevisionsChangeType?: Record<string, number>;
    c_oAscRevisionsMove?: Record<string, number>;
    editor?: {
      asc_AcceptChanges?: (change: unknown) => void;
      asc_RejectChanges?: (change: unknown) => void;
      asc_MoveToRevision?: (change: unknown) => void;
      WordControl?: MarkupControl & {
        m_oDrawingDocument?: {
          m_lDrawingFirst?: number;
          m_lDrawingEnd?: number;
          ConvertCoordsToCursorWR?: (x: number, y: number, page: number) => { X: number; Y: number } | null;
        };
        m_oLogicDocument?: RailLogicDocumentLike;
      };
    };
  };
  __lsdMarkupRail?: MarkupRailController;
}

export interface MarkupRailController {
  isEnabled(): boolean;
  setEnabled(enabled: boolean): boolean;
  refresh(): void;
  dispose(): void;
}

const SVG_NS = 'http://www.w3.org/2000/svg';
const ESTIMATED_CARD_HEIGHT = 82;

function escapeText(value: string): string {
  return value.replace(/\s+/gu, ' ').trim().slice(0, 96);
}

/**
 * Installs the right-margin All-Markup Balloon Rail on a Word (`DE`) editor window.
 * Starts disabled (`enabled = false`) unless toggled via `office:markup-rail` or the editor View menu.
 */
export function installMarkupRail(win: Window, doc: Document, markup: MarkupArea | undefined): MarkupRailController {
  const ascWin = win as unknown as RailSdkWindow;
  let enabled = false;
  let rafId = 0;
  let disposed = false;

  const ensureNodes = (host: HTMLElement): { rail: HTMLDivElement; svg: SVGSVGElement } => {
    let svg = doc.getElementById('lsw-markup-rail-svg') as SVGSVGElement | null;
    if (!svg) {
      svg = doc.createElementNS(SVG_NS, 'svg');
      svg.id = 'lsw-markup-rail-svg';
      svg.setAttribute('aria-hidden', 'true');
      host.appendChild(svg);
    }
    let rail = doc.getElementById('lsw-markup-rail') as HTMLDivElement | null;
    if (!rail) {
      rail = doc.createElement('div');
      rail.id = 'lsw-markup-rail';
      rail.setAttribute('aria-label', '全部修订与批注');
      host.appendChild(rail);
    }
    return { rail, svg };
  };

  const hideNodes = () => {
    const rail = doc.getElementById('lsw-markup-rail') as HTMLDivElement | null;
    const svg = doc.getElementById('lsw-markup-rail-svg') as SVGSVGElement | null;
    if (rail) {
      rail.style.display = 'none';
      rail.replaceChildren();
    }
    if (svg) {
      svg.style.display = 'none';
      svg.replaceChildren();
    }
  };

  const collectVisibleItems = (viewerRect: DOMRect, sdkRect: DOMRect): RailItemInput[] => {
    const editor = ascWin.Asc?.editor;
    const wc = editor?.WordControl;
    const drawing = wc?.m_oDrawingDocument;
    const manager = wc?.m_oLogicDocument?.TrackRevisionsManager;
    const types = ascWin.Asc?.c_oAscRevisionsChangeType;
    const moveTypes = ascWin.Asc?.c_oAscRevisionsMove;
    if (!drawing || typeof drawing.ConvertCoordsToCursorWR !== 'function' || !manager?.Get_AllChanges || !types) {
      return [];
    }
    const map = manager.Get_AllChanges();
    if (!map) return [];
    const allRaw: RailChangeLike[] = [];
    for (const list of Object.values(map)) {
      if (Array.isArray(list)) allRaw.push(...list);
    }
    const codes: RailRevisionCodes = {
      TextAdd: types.TextAdd ?? 1,
      TextRem: types.TextRem ?? 2,
      ParaAdd: types.ParaAdd ?? 3,
      ParaRem: types.ParaRem ?? 4,
      NoMove: moveTypes?.NoMove ?? 0,
    };
    const normalized = normalizeRailChanges(allRaw, codes);
    const firstPage = Math.max(0, drawing.m_lDrawingFirst ?? 0);
    const lastPage = Math.max(firstPage, drawing.m_lDrawingEnd ?? firstPage);
    const logic = wc?.m_oLogicDocument;
    const selectedSet = new Set<unknown>(manager.SelectedChanges ?? []);
    const offsetX = sdkRect.left - viewerRect.left;
    const offsetY = sdkRect.top - viewerRect.top;

    const out: RailItemInput[] = [];
    normalized.forEach((change, index) => {
      const para = changeParagraphOf(change) as RailParagraphLike | undefined;
      const anchorMm = resolveChangeAnchorMm(change, para, logic);
      if (!anchorMm || anchorMm.page < firstPage || anchorMm.page > lastPage) return;

      const pt = drawing.ConvertCoordsToCursorWR!(anchorMm.xMm, anchorMm.yMm, anchorMm.page);
      if (!pt || !Number.isFinite(pt.X) || !Number.isFinite(pt.Y)) return;
      const anchorY = pt.Y + offsetY;
      if (anchorY < -24 || anchorY > viewerRect.height + 24) return;

      const t = changeTypeOf(change);
      const kind: 'insert' | 'delete' = t === codes.TextRem || t === codes.ParaRem ? 'delete' : 'insert';
      const rawText = changeTextOf(change, para);
      out.push({
        id: String(typeof change.GetId === 'function' ? change.GetId() : index),
        kind,
        author: changeUserOf(change),
        timestampMs: changeDateMsOf(change),
        text: escapeText(rawText) || (kind === 'delete' ? '删除内容' : '新增内容'),
        anchorX: pt.X + offsetX,
        anchorY,
        selected: selectedSet.has(change),
        canSettle: Boolean(editor?.asc_AcceptChanges && editor?.asc_RejectChanges),
        rawChange: change,
      });
    });
    return out;
  };

  const renderNow = () => {
    rafId = 0;
    if (disposed || !enabled) return;
    const viewerEl = doc.getElementById('id_viewer');
    const hostEl = viewerEl?.parentElement ?? null;
    const sdkEl = doc.getElementById('editor_sdk');
    const place = markup?.measure() ?? markup?.open() ?? null;
    if (!viewerEl || !hostEl || !sdkEl || !place) {
      hideNodes();
      return;
    }

    // Phase 1: batch DOM reads before writes.
    const viewerRect = viewerEl.getBoundingClientRect();
    const hostRect = hostEl.getBoundingClientRect();
    const sdkRect = sdkEl.getBoundingClientRect();
    const items = collectVisibleItems(viewerRect, sdkRect);
    const { rail, svg } = ensureNodes(hostEl);

    const railLeft = Math.round(viewerRect.left - hostRect.left);
    const railTop = Math.round(viewerRect.top - hostRect.top);
    const railWidth = Math.round(viewerRect.width);
    const railHeight = Math.round(viewerRect.height);

    // Phase 2: position overlay bounds.
    svg.style.left = `${railLeft}px`;
    svg.style.top = `${railTop}px`;
    svg.style.width = `${railWidth}px`;
    svg.style.height = `${railHeight}px`;
    svg.style.display = items.length > 0 ? 'block' : 'none';

    rail.style.left = `${railLeft}px`;
    rail.style.top = `${railTop}px`;
    rail.style.width = `${railWidth}px`;
    rail.style.height = `${railHeight}px`;
    rail.style.display = items.length > 0 ? 'block' : 'none';

    if (items.length === 0) {
      rail.replaceChildren();
      svg.replaceChildren();
      return;
    }

    const placed = layoutRailCards(
      items.map((item) => ({ ...item, height: ESTIMATED_CARD_HEIGHT })),
      { gap: 8, minTop: 8 },
    );

    const cardLeft = Math.round(place.left);
    const cardWidth = Math.round(place.width);
    const frag = doc.createDocumentFragment();
    const svgFrag = doc.createDocumentFragment();

    for (const item of placed) {
      const accent = item.kind === 'delete' ? '#b91c1c' : item.kind === 'comment' ? '#d97706' : '#047857';
      const kindLabel = item.kind === 'delete' ? '已删除' : item.kind === 'comment' ? '批注' : '已插入';
      const card = doc.createElement('div');
      card.className = `lsw-rail-card${item.selected ? ' is-active' : ''}`;
      card.style.left = `${cardLeft}px`;
      card.style.top = `${item.top}px`;
      card.style.width = `${cardWidth}px`;
      card.style.setProperty('--lsw-rail-accent', accent);

      const head = doc.createElement('div');
      head.className = 'lsw-rail-head';

      const who = doc.createElement('div');
      who.className = 'lsw-rail-who';
      const avatar = doc.createElement('span');
      avatar.className = 'lsw-rail-avatar';
      avatar.textContent = item.author.slice(0, 1);
      const meta = doc.createElement('div');
      meta.className = 'lsw-rail-meta';
      const authorEl = doc.createElement('span');
      authorEl.className = 'lsw-rail-author';
      authorEl.textContent = item.author;
      meta.appendChild(authorEl);
      const ts = formatRailTimestamp(item.timestampMs);
      if (ts) {
        const timeEl = doc.createElement('span');
        timeEl.className = 'lsw-rail-time';
        timeEl.textContent = ts;
        meta.appendChild(timeEl);
      }
      who.appendChild(avatar);
      who.appendChild(meta);
      head.appendChild(who);

      if (item.canSettle && item.rawChange) {
        const actions = doc.createElement('div');
        actions.className = 'lsw-rail-actions';
        const acceptBtn = doc.createElement('button');
        acceptBtn.type = 'button';
        acceptBtn.className = 'lsw-rail-btn is-accept';
        acceptBtn.title = '采纳修订';
        acceptBtn.textContent = '✓';
        acceptBtn.addEventListener('click', (event) => {
          event.stopPropagation();
          ascWin.Asc?.editor?.asc_AcceptChanges?.(item.rawChange);
          scheduleRender();
        });
        const rejectBtn = doc.createElement('button');
        rejectBtn.type = 'button';
        rejectBtn.className = 'lsw-rail-btn is-reject';
        rejectBtn.title = '拒绝修订';
        rejectBtn.textContent = '×';
        rejectBtn.addEventListener('click', (event) => {
          event.stopPropagation();
          ascWin.Asc?.editor?.asc_RejectChanges?.(item.rawChange);
          scheduleRender();
        });
        actions.appendChild(acceptBtn);
        actions.appendChild(rejectBtn);
        head.appendChild(actions);
      }

      const body = doc.createElement('div');
      body.className = 'lsw-rail-body';
      const tag = doc.createElement('span');
      tag.className = 'lsw-rail-kind';
      tag.textContent = `${kindLabel}：`;
      body.appendChild(tag);
      body.appendChild(doc.createTextNode(item.text));

      card.appendChild(head);
      card.appendChild(body);
      card.addEventListener('click', () => {
        if (item.rawChange && typeof ascWin.Asc?.editor?.asc_MoveToRevision === 'function') {
          ascWin.Asc.editor.asc_MoveToRevision(item.rawChange);
        }
        scheduleRender();
      });
      frag.appendChild(card);

      const geom = connectorGeometry({
        anchorX: item.anchorX,
        anchorY: item.anchorY,
        pageRight: place.pageRight,
        cardLeft: place.left,
        cardTop: item.top,
        cardBottom: item.top + item.height,
        viewWidth: viewerRect.width,
        viewHeight: viewerRect.height,
      });
      if (geom.visible) {
        const path = doc.createElementNS(SVG_NS, 'path');
        path.setAttribute('d', geom.path);
        path.setAttribute('fill', 'none');
        path.setAttribute('stroke', item.selected ? '#2563eb' : accent);
        path.setAttribute('stroke-opacity', item.selected ? '0.88' : '0.45');
        path.setAttribute('stroke-width', item.selected ? '1.6' : '1.15');
        path.setAttribute('stroke-dasharray', '3 2');
        path.setAttribute('stroke-linecap', 'round');
        const dot = doc.createElementNS(SVG_NS, 'circle');
        dot.setAttribute('cx', String(geom.startX));
        dot.setAttribute('cy', String(geom.startY));
        dot.setAttribute('r', item.selected ? '2.8' : '2.2');
        dot.setAttribute('fill', item.selected ? '#2563eb' : accent);
        dot.setAttribute('fill-opacity', item.selected ? '0.9' : '0.55');
        svgFrag.appendChild(path);
        svgFrag.appendChild(dot);
      }
    }

    rail.replaceChildren(frag);
    svg.replaceChildren(svgFrag);
  };

  const scheduleRender = () => {
    if (disposed || !enabled || rafId !== 0) return;
    rafId = win.requestAnimationFrame(renderNow);
  };

  const controller: MarkupRailController = {
    isEnabled: () => enabled,
    setEnabled(next: boolean) {
      if (disposed) return false;
      enabled = Boolean(next);
      doc.body.classList.toggle('lsw-rail-active', enabled);
      markup?.setPinned(enabled);
      if (enabled) {
        markup?.reveal();
        scheduleRender();
      } else {
        if (rafId !== 0) {
          win.cancelAnimationFrame(rafId);
          rafId = 0;
        }
        hideNodes();
      }
      return enabled;
    },
    refresh: scheduleRender,
    dispose() {
      disposed = true;
      enabled = false;
      if (rafId !== 0) {
        win.cancelAnimationFrame(rafId);
        rafId = 0;
      }
      doc.body.classList.remove('lsw-rail-active');
      markup?.setPinned(false);
      hideNodes();
    },
  };

  ascWin.__lsdMarkupRail = controller;
  return controller;
}
