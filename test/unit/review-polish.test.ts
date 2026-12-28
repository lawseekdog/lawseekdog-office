import { describe, expect, it, vi } from 'vitest';
import {
  collapseRedundantParaChanges,
  connectorGeometry,
  installHiddenReviewParaMarksGuard,
  installReviewPopoverPolish,
  type ReviewChangeDataLike,
  type ReviewChangeModelLike,
} from '../../lib/onlyoffice/guards/review-polish';

const TYPES = { TextAdd: 1, TextRem: 2, ParaAdd: 3, ParaRem: 4, NoMove: 0 } as const;

function makeModel(attrs: Record<string, unknown>): ReviewChangeModelLike {
  return { get: (k) => attrs[k] };
}

describe('markup connector geometry', () => {
  it('draws a pure horizontal dashed line when the anchor aligns vertically with the card', () => {
    const geom = connectorGeometry({
      anchorX: 520,
      anchorY: 260,
      pageRight: 760,
      cardLeft: 772,
      cardTop: 220,
      cardBottom: 320,
      viewWidth: 1047,
      viewHeight: 800,
    });
    expect(geom.visible).toBe(true);
    expect(geom.startX).toBe(520);
    expect(geom.startY).toBe(260.5);
    expect(geom.endX).toBe(772);
    expect(geom.endY).toBe(260.5);
    expect(geom.path).toBe('M 520 260.5 L 772 260.5');
  });

  it('bends smoothly across the margin gap when the card is clamped vertically inside the viewport', () => {
    const geom = connectorGeometry({
      anchorX: 480,
      anchorY: 740,
      pageRight: 760,
      cardLeft: 772,
      cardTop: 580,
      cardBottom: 710,
      viewWidth: 1047,
      viewHeight: 800,
    });
    expect(geom.visible).toBe(true);
    expect(geom.startY).toBe(740.5);
    expect(geom.endY).toBe(696.5);
    expect(geom.path).toContain(' C ');
    expect(geom.elbowX).toBeGreaterThanOrEqual(geom.startX);
    expect(geom.elbowX).toBeLessThan(geom.endX);
  });

  it('hides the connector when the card or anchor is outside the visible viewport', () => {
    expect(
      connectorGeometry({
        anchorX: 480,
        anchorY: 260,
        pageRight: 1040,
        cardLeft: 1052,
        cardTop: 220,
        cardBottom: 320,
        viewWidth: 1047,
        viewHeight: 800,
      }).visible,
    ).toBe(false);

    expect(
      connectorGeometry({
        anchorX: 480,
        anchorY: -10,
        pageRight: 760,
        cardLeft: 772,
        cardTop: 20,
        cardBottom: 120,
        viewWidth: 1047,
        viewHeight: 800,
      }).visible,
    ).toBe(false);
  });
});

describe('collapsing redundant paragraph-mark revision cards', () => {
  it('merges ParaAdd into a matching TextAdd from the same author and paragraph', () => {
    const para = { id: 'p1' };
    const textData: ReviewChangeDataLike = {
      get_Type: () => TYPES.TextAdd,
      get_Paragraph: () => para,
      get_MoveType: () => 0,
    };
    const paraData: ReviewChangeDataLike = {
      get_Type: () => TYPES.ParaAdd,
      get_Paragraph: () => para,
      get_MoveType: () => 0,
    };
    const textModel = makeModel({ type: TYPES.TextAdd, userid: 'u1', editable: true, changedata: textData });
    const paraModel = makeModel({ type: TYPES.ParaAdd, userid: 'u1', editable: true, changedata: paraData });

    const { visible, paired } = collapseRedundantParaChanges([textModel, paraModel], TYPES);
    expect(visible).toEqual([textModel]);
    expect(paired.get(textData)).toBe(paraData);
  });

  it('merges ParaRem into a matching TextRem from the same author and paragraph', () => {
    const para = { id: 'p2' };
    const textData: ReviewChangeDataLike = {
      get_Type: () => TYPES.TextRem,
      get_Paragraph: () => para,
      get_MoveType: () => 0,
    };
    const paraData: ReviewChangeDataLike = {
      get_Type: () => TYPES.ParaRem,
      get_Paragraph: () => para,
      get_MoveType: () => 0,
    };
    const textModel = makeModel({ type: TYPES.TextRem, userid: 'u1', editable: true, changedata: textData });
    const paraModel = makeModel({ type: TYPES.ParaRem, userid: 'u1', editable: true, changedata: paraData });

    const { visible, paired } = collapseRedundantParaChanges([textModel, paraModel], TYPES);
    expect(visible).toEqual([textModel]);
    expect(paired.get(textData)).toBe(paraData);
  });

  it('keeps standalone ParaAdd, different-author, and different-paragraph entries untouched', () => {
    const p1 = { id: 'p1' };
    const p2 = { id: 'p2' };
    const soloPara = makeModel({
      type: TYPES.ParaAdd,
      userid: 'u1',
      editable: true,
      changedata: { get_Type: () => TYPES.ParaAdd, get_Paragraph: () => p1, get_MoveType: () => 0 },
    });
    expect(collapseRedundantParaChanges([soloPara], TYPES).visible).toEqual([soloPara]);

    const textOtherAuthor = makeModel({
      type: TYPES.TextAdd,
      userid: 'u2',
      editable: true,
      changedata: { get_Type: () => TYPES.TextAdd, get_Paragraph: () => p1, get_MoveType: () => 0 },
    });
    expect(collapseRedundantParaChanges([textOtherAuthor, soloPara], TYPES).visible).toEqual([
      textOtherAuthor,
      soloPara,
    ]);

    const textOtherPara = makeModel({
      type: TYPES.TextAdd,
      userid: 'u1',
      editable: true,
      changedata: { get_Type: () => TYPES.TextAdd, get_Paragraph: () => p2, get_MoveType: () => 0 },
    });
    expect(collapseRedundantParaChanges([textOtherPara, soloPara], TYPES).visible).toEqual([textOtherPara, soloPara]);
  });
});

describe('hiding tracked paragraph pilcrow marks while ShowParaMarks is off', () => {
  it('skips drawing CRunParagraphMark when ShowParaMarks is false and restores it when turned on', () => {
    const draw = vi.fn();
    const repaint = vi.fn();
    let showMarks = false;
    let loadCallback: (() => void) | undefined;

    const fakeWin: Record<string, unknown> = {
      AscCommon: {
        loadSdk: (_kind: string, onLoad?: () => void) => {
          loadCallback = onLoad;
        },
      },
      Asc: {
        editor: {
          get_ShowParaMarks: () => showMarks,
          WordControl: { OnRePaintAttack: repaint },
        },
      },
    };

    // Before sdk-all.js loads, the guard hooks AscCommon.loadSdk.
    expect(installHiddenReviewParaMarksGuard(fakeWin as unknown as Window)).toBe(false);

    // Simulate sdk-all.js defining AscWord.CRunParagraphMark and invoking loadSdk's callback.
    function CRunParagraphMark() {}
    CRunParagraphMark.prototype.Draw = draw;
    fakeWin.AscWord = { CRunParagraphMark };
    (fakeWin.AscCommon as { loadSdk: (k: string, cb: () => void) => void }).loadSdk('word', () => {});
    loadCallback?.();

    expect(fakeWin.__ooReviewParaMarksPatched).toBe(true);
    expect(repaint).toHaveBeenCalledTimes(1);

    // Normal paragraph mark suppressed when ShowParaMarks is off.
    CRunParagraphMark.prototype.Draw.call({ SectionEnd: null }, 10, 20, {});
    expect(draw).not.toHaveBeenCalled();

    // Section end mark still draws.
    CRunParagraphMark.prototype.Draw.call({ SectionEnd: { String: 'Section' } }, 10, 20, {});
    expect(draw).toHaveBeenCalledTimes(1);

    // Turning ShowParaMarks on restores pilcrow drawing immediately.
    showMarks = true;
    CRunParagraphMark.prototype.Draw.call({ SectionEnd: null }, 10, 20, {});
    expect(draw).toHaveBeenCalledTimes(2);
  });
});

describe('review popover anchor tracking and paired accept/reject', () => {
  it('tracks setLeftTop coordinates and settles paired ParaAdd cleanly on accept and reject', () => {
    const onAnchor = vi.fn();
    const accepted: unknown[] = [];
    const removedIndices: number[] = [];

    const para1 = { IsParagraph: () => true, IsEmpty: () => false, GetReviewType: () => 2 };
    const para2 = { IsParagraph: () => true, IsEmpty: () => true, GetReviewType: () => 2 };
    const textAdd1: ReviewChangeDataLike = {
      get_Type: () => TYPES.TextAdd,
      GetType: () => TYPES.TextAdd,
      get_Paragraph: () => para1,
      get_MoveType: () => 0,
      IsValid: () => true,
    };
    const paraAdd1: ReviewChangeDataLike = {
      get_Type: () => TYPES.ParaAdd,
      GetType: () => TYPES.ParaAdd,
      get_Paragraph: () => para1,
      get_MoveType: () => 0,
      IsValid: () => false, // stale after text accept -> resolved via Get_AllChanges
    };
    const liveParaAdd1: ReviewChangeDataLike = {
      get_Type: () => TYPES.ParaAdd,
      GetType: () => TYPES.ParaAdd,
      get_Paragraph: () => para1,
      get_MoveType: () => 0,
      IsValid: () => true,
    };
    const textAdd2: ReviewChangeDataLike = {
      get_Type: () => TYPES.TextAdd,
      GetType: () => TYPES.TextAdd,
      get_Paragraph: () => para2,
      get_MoveType: () => 0,
      IsValid: () => true,
    };
    const paraAdd2: ReviewChangeDataLike = {
      get_Type: () => TYPES.ParaAdd,
      GetType: () => TYPES.ParaAdd,
      get_Paragraph: () => para2,
      get_MoveType: () => 0,
      IsValid: () => true,
    };

    const content = [{ IsParagraph: () => true, IsEmpty: () => false, GetReviewType: () => 0 }, para2];

    function ReviewPopover() {}
    ReviewPopover.prototype.setLeftTop = vi.fn();
    function ReviewChanges() {}
    ReviewChanges.prototype.readSDKChange = (list: ReviewChangeModelLike[]) => list;

    const editorApi = {
      asc_AcceptChanges: (c: unknown) => {
        accepted.push(c);
      },
      asc_RejectChanges: vi.fn(),
      WordControl: {
        m_dScrollY: 120,
        m_oDrawingDocument: { m_arrPages: [{ drawingPage: { left: 40, right: 840 } }], m_lDrawingFirst: 0 },
        m_oLogicDocument: {
          Content: content,
          StartAction: vi.fn(),
          FinalizeAction: vi.fn(),
          Internal_Content_Remove: (at: number) => removedIndices.push(at),
          Recalculate: vi.fn(),
          UpdateInterface: vi.fn(),
          TrackRevisionsManager: { Get_AllChanges: () => ({ u1: [liveParaAdd1] }) },
        },
      },
    };

    const fakeWin = {
      Asc: { c_oAscRevisionsChangeType: TYPES, c_oAscRevisionsMove: { NoMove: 0 }, editor: editorApi },
      Common: { Views: { ReviewPopover }, Controllers: { ReviewChanges } },
    };

    const polish = installReviewPopoverPolish(fakeWin as unknown as Window, onAnchor);
    ReviewPopover.prototype.setLeftTop(510, 320);
    expect(onAnchor).toHaveBeenCalledTimes(1);
    expect(polish.anchor()).toEqual({ rawX: 510, rawY: 320, pageLeftAtSet: 40, scrollYAtSet: 120 });

    // Read models for paragraph 1 (accept path): ParaAdd hidden, accepting text also accepts live ParaAdd.
    const visible1 = ReviewChanges.prototype.readSDKChange([
      makeModel({ type: TYPES.TextAdd, userid: 'u1', editable: true, changedata: textAdd1 }),
      makeModel({ type: TYPES.ParaAdd, userid: 'u1', editable: true, changedata: paraAdd1 }),
    ]);
    expect(visible1).toHaveLength(1);
    editorApi.asc_AcceptChanges(textAdd1);
    expect(accepted).toEqual([textAdd1, liveParaAdd1]);

    // Read models for paragraph 2 (reject path): rejecting text removes the empty inserted paragraph cleanly.
    const visible2 = ReviewChanges.prototype.readSDKChange([
      makeModel({ type: TYPES.TextAdd, userid: 'u1', editable: true, changedata: textAdd2 }),
      makeModel({ type: TYPES.ParaAdd, userid: 'u1', editable: true, changedata: paraAdd2 }),
    ]);
    expect(visible2).toHaveLength(1);
    editorApi.asc_RejectChanges(textAdd2);
    expect(removedIndices).toEqual([1]);
  });

  it('resolves exact text-end anchor from SelectedChanges and cleans up paired ParaAdd even when navigated via revision-show', () => {
    const removedIndices: number[] = [];
    const para = {
      IsParagraph: () => true,
      IsEmpty: () => true,
      GetReviewType: () => 2,
      GetSelectionBounds: () => ({
        Start: { X: 25, Y: 40, W: 0, H: 5, Page: 0 },
        End: { X: 90, Y: 40, W: 4, H: 5, Page: 0 },
        Direction: 1,
      }),
    };
    const textAdd: ReviewChangeDataLike = {
      get_Type: () => TYPES.TextAdd,
      GetType: () => TYPES.TextAdd,
      get_Paragraph: () => para,
      get_UserId: () => 'u1',
      get_MoveType: () => 0,
      IsValid: () => true,
    };
    const paraAdd: ReviewChangeDataLike = {
      get_Type: () => TYPES.ParaAdd,
      GetType: () => TYPES.ParaAdd,
      get_Paragraph: () => para,
      get_UserId: () => 'u1',
      get_MoveType: () => 0,
      IsValid: () => true,
    };

    function ReviewPopover() {}
    ReviewPopover.prototype.setLeftTop = vi.fn();
    function ReviewChanges() {}
    ReviewChanges.prototype.readSDKChange = (list: ReviewChangeModelLike[]) => list;

    const convert = vi.fn((xMm: number, yMm: number, page: number) => ({
      X: Math.round(xMm * 3),
      Y: Math.round(yMm * 3) + page,
    }));

    const editorApi = {
      asc_AcceptChanges: vi.fn(),
      asc_RejectChanges: vi.fn(),
      WordControl: {
        m_dScrollY: 0,
        m_oDrawingDocument: {
          m_arrPages: [{ drawingPage: { left: 20, right: 820 } }],
          m_lDrawingFirst: 0,
          ConvertCoordsToCursorWR: convert,
        },
        m_oLogicDocument: {
          Content: [{ IsParagraph: () => true, IsEmpty: () => false, GetReviewType: () => 0 }, para],
          StartAction: vi.fn(),
          FinalizeAction: vi.fn(),
          Internal_Content_Remove: (at: number) => removedIndices.push(at),
          Recalculate: vi.fn(),
          UpdateInterface: vi.fn(),
          TrackRevisionsManager: {
            SelectedChanges: [textAdd],
            Get_AllChanges: () => ({ u1: [textAdd, paraAdd] }),
          },
        },
      },
    };

    const fakeWin = {
      Asc: { c_oAscRevisionsChangeType: TYPES, c_oAscRevisionsMove: { NoMove: 0 }, editor: editorApi },
      Common: { Views: { ReviewPopover }, Controllers: { ReviewChanges } },
    };

    const polish = installReviewPopoverPolish(fakeWin as unknown as Window, vi.fn());
    expect(polish.liveAnchor()).toEqual({ x: 282, y: 128, live: true });
    expect(convert).toHaveBeenCalledWith(94, 42.5, 0);

    // Even without `readSDKChange` having received `[textAdd, paraAdd]` together (e.g. `office:revision-show`),
    // rejecting `textAdd` finds the live `ParaAdd` on the same paragraph and removes the empty inserted paragraph.
    editorApi.asc_RejectChanges(textAdd);
    expect(removedIndices).toEqual([1]);
  });
});
