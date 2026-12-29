import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  changeTextOf,
  formatRailTimestamp,
  installMarkupRail,
  layoutRailCards,
  normalizeRailChanges,
  resolveChangeAnchorMm,
  type RailChangeLike,
  type RailParagraphLike,
  type RailRevisionCodes,
} from '../../lib/onlyoffice/guards/markup-rail';
import type { MarkupArea } from '../../lib/onlyoffice/guards/markup-area';

const CODES: RailRevisionCodes = {
  TextAdd: 1,
  TextRem: 2,
  ParaAdd: 3,
  ParaRem: 4,
  NoMove: 0,
};

describe('markup rail pure helpers', () => {
  it('formats epoch timestamps into compact MM/DD HH:mm and ignores invalid values', () => {
    const sample = new Date(2026, 11, 29, 9, 5).getTime();
    expect(formatRailTimestamp(sample)).toBe('12/29 09:05');
    expect(formatRailTimestamp(0)).toBe('');
    expect(formatRailTimestamp(Number.NaN)).toBe('');
  });

  it('sorts balloons top-to-bottom by anchorY and resolves vertical collisions cleanly', () => {
    const placed = layoutRailCards(
      [
        {
          id: 'b',
          kind: 'delete',
          author: '张凯律师',
          timestampMs: 0,
          text: '长期',
          anchorX: 400,
          anchorY: 140,
          selected: false,
          canSettle: true,
          height: 80,
        },
        {
          id: 'a',
          kind: 'insert',
          author: '张凯律师',
          timestampMs: 0,
          text: '二十年',
          anchorX: 400,
          anchorY: 120,
          selected: true,
          canSettle: true,
          height: 80,
        },
        {
          id: 'c',
          kind: 'insert',
          author: '王律师',
          timestampMs: 0,
          text: '补充条款',
          anchorX: 400,
          anchorY: 360,
          selected: false,
          canSettle: true,
          height: 80,
        },
      ],
      { gap: 10, minTop: 10 },
    );

    expect(placed.map((p) => p.id)).toEqual(['a', 'b', 'c']);
    expect(placed[0].top).toBe(96);
    expect(placed[1].top).toBe(placed[0].top + 80 + 10);
    expect(placed[2].top).toBe(336);
  });

  it('prefers ONLYOFFICE GetValue() (string or array of tokens) over fallback text accessors', () => {
    expect(changeTextOf({ GetValue: () => ['自合伙企业营业执照签发之日起', '二十年'] })).toBe(
      '自合伙企业营业执照签发之日起二十年',
    );
    expect(changeTextOf({ GetValue: () => ['附件', 0, '说明'] })).toBe('附件[图片]说明');
    expect(changeTextOf({ get_Value: () => '删去自动续期三年' })).toBe('删去自动续期三年');
    expect(changeTextOf({ GetValue: () => null, GetText: () => '旧文本' })).toBe('旧文本');
    expect(changeTextOf({ GetValue: () => [] }, { GetInternalText: () => '段落文本' })).toBe('段落文本');
  });

  it('drops invalid and non-content formatting revisions, and collapses redundant ParaAdd/ParaRem', () => {
    const paraA = { id: 'pA' };
    const paraB = { id: 'pB' };
    const changes: RailChangeLike[] = [
      { IsValid: () => false, GetType: () => 1, GetUserName: () => '张律师', GetElement: () => paraA },
      { IsValid: () => true, GetType: () => 99, GetUserName: () => '张律师', GetElement: () => paraA },
      { IsValid: () => true, GetType: () => CODES.TextAdd, GetUserName: () => '张律师', GetElement: () => paraA },
      { IsValid: () => true, GetType: () => CODES.ParaAdd, GetUserName: () => '张律师', GetElement: () => paraA },
      { IsValid: () => true, GetType: () => CODES.ParaAdd, GetUserName: () => '张律师', GetElement: () => paraB },
    ];
    const normalized = normalizeRailChanges(changes, CODES);
    expect(normalized).toHaveLength(2);
    expect(normalized[0].GetType?.()).toBe(CODES.TextAdd);
    expect(normalized[1].GetElement?.()).toBe(paraB);
  });

  it('resolves exact multi-page line anchor for unselected paragraphs via Get_ParaPosByContentPos', () => {
    const endPos = { id: 'end-pos-line-2' };
    const para: RailParagraphLike = {
      IsRecalculated: () => true,
      Pages: [{ X: 25, Y: 40, XLimit: 185 }],
      Lines: [
        { Top: 0, Bottom: 6 },
        { Top: 8, Bottom: 14 },
        { Top: 16, Bottom: 22 },
      ],
      GetAbsolutePage: (localPage) => localPage + 1, // Page 2 (0-indexed = 1)
      Get_ParaPosByContentPos: (pos) => (pos === endPos ? { Page: 0, Line: 2 } : { Page: 0, Line: 0 }),
      // Unselected paragraph returns stale (0, 0, Page 0) from GetSelectionBounds: must NOT be used!
      GetSelectionBounds: () => ({ End: { X: 0, Y: 0, W: 0, H: 0, Page: 0 } }),
    };
    const anchor = resolveChangeAnchorMm({ GetEndPos: () => endPos }, para, {
      Get_PageLimits: (p) => (p === 1 ? { XLimit: 190 } : { XLimit: 180 }),
    });
    expect(anchor).toEqual({ xMm: 190, yMm: 59, page: 1 });
  });
});

describe('installMarkupRail DOM lifecycle and actions', () => {
  let rafQueue: FrameRequestCallback[];
  let host: HTMLDivElement;

  beforeEach(() => {
    rafQueue = [];
    vi.spyOn(window, 'requestAnimationFrame').mockImplementation((cb) => {
      rafQueue.push(cb);
      return rafQueue.length;
    });
    vi.spyOn(window, 'cancelAnimationFrame').mockImplementation(() => {});

    document.body.innerHTML = '';
    document.body.className = 'lsd-compact';
    host = document.createElement('div');
    const sdk = document.createElement('div');
    sdk.id = 'editor_sdk';
    const viewer = document.createElement('canvas');
    viewer.id = 'id_viewer';
    host.appendChild(sdk);
    host.appendChild(viewer);
    document.body.appendChild(host);

    const rect = (left: number, top: number, width: number, height: number): DOMRect =>
      ({
        left,
        top,
        width,
        height,
        right: left + width,
        bottom: top + height,
        x: left,
        y: top,
        toJSON: () => ({}),
      }) as DOMRect;
    vi.spyOn(host, 'getBoundingClientRect').mockReturnValue(rect(0, 0, 1000, 800));
    vi.spyOn(viewer, 'getBoundingClientRect').mockReturnValue(rect(0, 0, 1000, 800));
    vi.spyOn(sdk, 'getBoundingClientRect').mockReturnValue(rect(0, 0, 1000, 800));
  });

  afterEach(() => {
    delete (window as unknown as { Asc?: unknown }).Asc;
    delete (window as unknown as { __lsdMarkupRail?: unknown }).__lsdMarkupRail;
    vi.restoreAllMocks();
  });

  it('pins the markup area when enabled, renders visible revision cards with author and timestamp, and wires accept/reject', () => {
    const accept = vi.fn();
    const reject = vi.fn();
    const moveTo = vi.fn();
    const para = {
      GetSelectionBounds: () => ({ End: { X: 80, Y: 40, W: 20, H: 6, Page: 0 } }),
      GetInternalText: () => '自合伙企业营业执照签发之日起二十年',
    };
    const change = {
      IsValid: () => true,
      GetId: () => 'rev-1',
      GetType: () => CODES.TextAdd,
      GetUserName: () => '张凯律师',
      GetDateTime: () => new Date(2026, 11, 29, 10, 15).getTime(),
      GetValue: () => ['二十年'],
      GetElement: () => para,
    };
    (window as unknown as { Asc: unknown }).Asc = {
      c_oAscRevisionsChangeType: CODES,
      c_oAscRevisionsMove: { NoMove: 0 },
      editor: {
        asc_AcceptChanges: accept,
        asc_RejectChanges: reject,
        asc_MoveToRevision: moveTo,
        WordControl: {
          m_oDrawingDocument: {
            m_lDrawingFirst: 0,
            m_lDrawingEnd: 1,
            ConvertCoordsToCursorWR: () => ({ X: 420, Y: 180 }),
          },
          m_oLogicDocument: {
            TrackRevisionsManager: {
              SelectedChanges: [change],
              Get_AllChanges: () => ({ main: [change] }),
            },
          },
        },
      },
    };

    const setPinned = vi.fn();
    const reveal = vi.fn();
    const markup: MarkupArea = {
      open: () => ({ left: 680, width: 240, viewWidth: 1000, pageLeft: 60, pageRight: 668 }),
      measure: () => ({ left: 680, width: 240, viewWidth: 1000, pageLeft: 60, pageRight: 668 }),
      setPinned,
      reveal,
      close: vi.fn(),
    };

    const controller = installMarkupRail(window, document, markup);
    expect(controller.isEnabled()).toBe(false);

    expect(controller.setEnabled(true)).toBe(true);
    expect(document.body.classList.contains('lsw-rail-active')).toBe(true);
    expect(setPinned).toHaveBeenCalledWith(true);
    expect(reveal).toHaveBeenCalledTimes(1);

    // Flush scheduled RAF render.
    const cb = rafQueue.shift();
    expect(cb).toBeDefined();
    cb!(16);

    const cards = document.querySelectorAll('#lsw-markup-rail .lsw-rail-card');
    expect(cards).toHaveLength(1);
    expect(cards[0].classList.contains('is-active')).toBe(true);
    expect(cards[0].textContent).toContain('张凯律师');
    expect(cards[0].textContent).toContain('12/29 10:15');
    expect(cards[0].textContent).toContain('已插入：二十年');
    expect(document.querySelectorAll('#lsw-markup-rail-svg path')).toHaveLength(1);

    cards[0].dispatchEvent(new MouseEvent('click', { bubbles: true }));
    expect(moveTo).toHaveBeenCalledWith(change);

    cards[0].querySelector<HTMLButtonElement>('.is-accept')!.click();
    expect(accept).toHaveBeenCalledWith(change);

    cards[0].querySelector<HTMLButtonElement>('.is-reject')!.click();
    expect(reject).toHaveBeenCalledWith(change);

    // Disabling hides overlay and unpins markup area.
    expect(controller.setEnabled(false)).toBe(false);
    expect(document.body.classList.contains('lsw-rail-active')).toBe(false);
    expect(setPinned).toHaveBeenCalledWith(false);
    expect(document.querySelectorAll('#lsw-markup-rail .lsw-rail-card')).toHaveLength(0);
  });
});
