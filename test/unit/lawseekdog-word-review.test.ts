import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

/** The Word review session against a fake editor: whose name changes carry, taking changes back, and the size of the sheet. */

interface Block {
  text: { value: string; by?: string; removed?: boolean }[];
  /** Who inserted the paragraph itself. */
  insertedBy?: string;
}

const editor = vi.hoisted(() => ({ api: null as unknown, doc: null as unknown }));
vi.mock('../../lib/agent-plugin/editor-bridge', () => ({
  requireEditorContext: () => ({
    api: editor.api,
    Asc: { c_oAscRevisionsChangeType: { TextAdd: 1, TextRem: 2, ParaAdd: 3, ParaRem: 4 } },
    AscCommon: { History: { Index: 0 } },
  }),
}));

import { rejectRevisions } from '../../lib/lawseekdog/ai-edits';
import { handleOfficeMessage, setOfficePoster } from '../../lib/lawseekdog/host';
import { configureWordReview, currentReviewer } from '../../lib/lawseekdog/word-review';

function openDocument(blocks: Block[]) {
  const doc = {
    Content: [] as unknown[],
    TrackRevisionsManager: {
      Get_AllChanges: () => ({
        all: blocks.flatMap((block, at) => [
          ...block.text.flatMap((run, start) => (run.by ? [change(block, at, run, start)] : [])),
          // The mark of an inserted paragraph is a change too.
          ...(block.insertedBy ? [change(block, at, { value: '', by: block.insertedBy }, 99, 3)] : []),
        ]),
      }),
    },
    RejectRevisionChange: ({ run, block }: ReturnType<typeof change>) => {
      if (run.removed) {
        delete run.by;
        run.removed = false;
      } else block.text.splice(block.text.indexOf(run), 1);
    },
    Internal_Content_Remove: (at: number) => {
      blocks.splice(at, 1);
      sync();
    },
    StartAction: vi.fn(),
    FinalizeAction: vi.fn(),
    Recalculate: vi.fn(),
    UpdateInterface: vi.fn(),
  };
  function change(block: Block, at: number, run: Block['text'][number], start: number, type = run.removed ? 2 : 1) {
    return {
      run,
      block,
      IsValid: () => true,
      GetType: () => type,
      GetUserName: () => run.by,
      SetUserName: (next: string) => {
        run.by = next;
      },
      GetElement: () => ({ GetDocumentPositionFromObject: () => [{ Class: doc, Position: at }] }),
      get_StartPos: () => start,
    };
  }
  const sync = () => {
    doc.Content = blocks.map((block) => ({
      IsParagraph: () => true,
      IsEmpty: () => block.text.length === 0,
      GetReviewType: () => (block.insertedBy ? 2 : 0),
      GetReviewInfo: () => ({
        GetUserName: () => block.insertedBy ?? '',
        SetUserName: (next: string) => {
          block.insertedBy = next;
        },
      }),
    }));
  };
  sync();
  return doc;
}

const user = { id: 'account', name: '王律师' };
const info = {
  get_Id: () => user.id,
  get_FullName: () => user.name,
  put_Id: (id: string) => void (user.id = id),
  put_FullName: (name: string) => void (user.name = name),
};

let zoom = { m_nZoomValue: 100, m_nZoomType: 0, room: 100 };
let frame: EventTarget;
let session: AbortController;

function startEditor(blocks: Block[] = []) {
  Object.assign(user, { id: 'account', name: '王律师' });
  zoom = { m_nZoomValue: 100, m_nZoomType: 0, room: 100 };
  const control = Object.defineProperties(
    { m_oLogicDocument: openDocument(blocks), calculate_zoom_FitToWidth: () => zoom.room },
    {
      m_nZoomValue: { get: () => zoom.m_nZoomValue },
      m_nZoomType: { get: () => zoom.m_nZoomType },
    },
  );
  const api = {
    WordControl: control,
    DocInfo: { get_UserInfo: () => info, UserInfo: info },
    asc_SetLocalTrackRevisions: vi.fn(),
    asc_SetDisplayModeInReview: vi.fn(),
    asc_IsTrackRevisions: () => true,
    zoomFitToWidth: vi.fn(() => Object.assign(zoom, { m_nZoomValue: zoom.room, m_nZoomType: 1 })),
    zoom: vi.fn((percent: number) => Object.assign(zoom, { m_nZoomValue: percent, m_nZoomType: 0 })),
  };
  editor.api = api;
  frame = Object.assign(new EventTarget(), {
    Asc: { editor: api, c_oAscDisplayModeInReview: { Edit: 0 } },
    AscWord: {
      Run: class {
        GetReviewColor() {}
      },
    },
    AscCommonWord: { CDocumentColor: class {} },
  });
  vi.spyOn(document, 'querySelector').mockReturnValue({ contentWindow: frame } as unknown as Element);
  session = new AbortController();
  return api;
}

const resize = (room: number) => {
  zoom.room = room;
  // Following the page width, the editor sizes the sheet itself before anyone else hears of the resize.
  if (zoom.m_nZoomType === 1) zoom.m_nZoomValue = room;
  frame.dispatchEvent(new Event('resize'));
  vi.advanceTimersByTime(200);
};

beforeEach(() => {
  vi.useFakeTimers();
});
afterEach(() => {
  session.abort();
  vi.useRealTimers();
  vi.restoreAllMocks();
});

describe('whose name a change carries', () => {
  it('is the reviewer the document was set up with, and only after that', () => {
    startEditor();
    expect(() => currentReviewer()).toThrow(expect.objectContaining({ code: 'NOT_READY' }));
    configureWordReview(undefined, session.signal, 'xiaojian');
    expect(currentReviewer()).toEqual({ id: 'account', name: '王律师' });
    configureWordReview('陈律师', session.signal, 'xiaojian');
    expect(currentReviewer().name).toBe('陈律师');
    // Another id, so Word does not join the next change to one signed before.
    expect(currentReviewer().id).not.toBe('account');
    session.abort();
    expect(() => currentReviewer()).toThrow(expect.objectContaining({ code: 'NOT_READY' }));
  });

  it('re-authors matching pending revisions and refreshes the markup rail without touching other parties', () => {
    const blocks: Block[] = [
      {
        text: [
          { value: '三日', by: '对方', removed: true },
          { value: '五日', by: '王律师' },
        ],
      },
      { text: [{ value: '补充条款', by: '小简' }], insertedBy: '小简' },
    ];
    startEditor(blocks);
    const refresh = vi.fn();
    (frame as unknown as { __lsdMarkupRail?: { refresh: () => void } }).__lsdMarkupRail = { refresh };

    configureWordReview(undefined, session.signal, 'xiaojian');
    const result = configureWordReview('张凯律师', session.signal, 'xiaojian', ['王律师', '小简']);
    expect(result).toMatchObject({ reviewerName: '张凯律师', reauthored: 3 });
    expect(blocks[0].text[0].by).toBe('对方');
    expect(blocks[0].text[1].by).toBe('张凯律师');
    expect(blocks[1].text[0].by).toBe('张凯律师');
    expect(blocks[1].insertedBy).toBe('张凯律师');
    expect(refresh).toHaveBeenCalledOnce();
  });
});

describe('office:revisions-reject', () => {
  const contract = (): Block[] => [
    { text: [{ value: '第一条 ' }, { value: '三日', by: '对方', removed: true }, { value: '五日', by: '对方' }] },
    { text: [{ value: '违约金 ' }, { value: '50%', by: '王律师', removed: true }, { value: '20%', by: '王律师' }] },
    { text: [{ value: '通知应以书面形式送达。', by: '王律师' }], insertedBy: '王律师' },
    { text: [{ value: '第三条 ' }, { value: '补充', by: '王律师' }] },
  ];
  const shown = (blocks: Block[]) =>
    blocks.map(({ text }) => text.map((run) => (run.removed ? `[${run.value}]` : run.value)).join(''));

  it('takes back what the named authors did in the given elements, inserted paragraphs whole, and nothing else', async () => {
    const blocks = contract();
    startEditor(blocks);
    const post = vi.fn();
    setOfficePoster(post);
    await handleOfficeMessage('office:revisions-reject', { from: 2, to: 3, authors: ['王律师'] }, 'a');
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, rejected: 2 }, 'a');
    expect(post).toHaveBeenCalledWith('office:ai-edits-changed', { edits: [] });
    expect(shown(blocks)).toEqual(['第一条 [三日]五日', '违约金 [50%]20%', '第三条 补充']);
    // The other side's changes stay, whatever the range.
    expect(rejectRevisions(0, 2, ['王律师', '小简'])).toEqual({ rejected: 2 });
    expect(shown(blocks)).toEqual(['第一条 [三日]五日', '违约金 50%', '第三条 补充']);
    expect(rejectRevisions(0, 2, ['王律师'])).toEqual({ rejected: 0 });
  });

  it('refuses a range or a list of names that says nothing', () => {
    startEditor(contract());
    for (const [from, to, authors] of [
      [1, 1, ['王律师']],
      [-1, 2, ['王律师']],
      [0.5, 2, ['王律师']],
      [0, '2', ['王律师']],
      [0, 2, []],
      [0, 2, '王律师'],
      [0, 2, [null]],
    ])
      expect(() => rejectRevisions(from, to, authors)).toThrow(expect.objectContaining({ code: 'BAD_ARGUMENT' }));
  });
});

describe('the size of the sheet', () => {
  it('fits narrow viewports to width, caps wide viewports at 100%, and resyncs stale fit-to-width zoom', () => {
    const api = startEditor();
    configureWordReview(undefined, session.signal, 'xiaojian');
    expect(api.zoomFitToWidth).not.toHaveBeenCalled();
    resize(72);
    expect(zoom).toMatchObject({ m_nZoomValue: 72, m_nZoomType: 1 });
    resize(85);
    expect(zoom.m_nZoomValue).toBe(85);
    resize(140);
    expect(zoom).toMatchObject({ m_nZoomValue: 100, m_nZoomType: 0 });
  });

  it('corrects an initially wide fit-to-width sheet down to 100% and a stale narrow sheet to actual width', () => {
    // Wide container opened with vendor zoom: -2 (147%, zoomType 1) caps at 100%.
    const wideApi = startEditor();
    Object.assign(zoom, { m_nZoomValue: 147, m_nZoomType: 1, room: 147 });
    configureWordReview(undefined, session.signal, 'xiaojian');
    expect(wideApi.zoom).toHaveBeenCalledWith(100);
    expect(zoom).toMatchObject({ m_nZoomValue: 100, m_nZoomType: 0 });
    session.abort();

    // Narrow container whose iframe booted off-screen at 1200px (stale m_nZoomValue 144, m_nZoomType 1) re-fits to 72%.
    const narrowApi = startEditor();
    Object.assign(zoom, { m_nZoomValue: 144, m_nZoomType: 1, room: 72 });
    configureWordReview(undefined, session.signal, 'xiaojian');
    expect(narrowApi.zoomFitToWidth).toHaveBeenCalledOnce();
    expect(zoom).toMatchObject({ m_nZoomValue: 72, m_nZoomType: 1 });
  });

  it('stays as the lawyer set it', () => {
    startEditor();
    configureWordReview(undefined, session.signal, 'xiaojian');
    resize(80);
    Object.assign(zoom, { m_nZoomValue: 125, m_nZoomType: 0 });
    resize(60);
    resize(150);
    expect(zoom.m_nZoomValue).toBe(125);
  });
});

describe('office:scroll-top', () => {
  it('moves the caret to document start, updates interface state, and scrolls vertically to 0', async () => {
    const api = startEditor();
    const moveStart = vi.fn();
    const updateUi = vi.fn();
    const scrollToY = vi.fn();
    const onScroll = vi.fn();
    Object.assign(api.WordControl.m_oLogicDocument, {
      MoveCursorToStartPos: moveStart,
      Document_UpdateInterfaceState: updateUi,
    });
    Object.assign(api.WordControl, {
      m_oScrollVerApi: { scrollToY },
      OnScroll: onScroll,
    });
    const post = vi.fn();
    setOfficePoster(post);
    await handleOfficeMessage('office:scroll-top', {}, 'top-1');
    expect(moveStart).toHaveBeenCalledWith(false);
    expect(updateUi).toHaveBeenCalledOnce();
    expect(scrollToY).toHaveBeenCalledWith(0, false);
    expect(onScroll).toHaveBeenCalledOnce();
    expect(post).toHaveBeenCalledWith('office:result', { ok: true }, 'top-1');
  });
});

describe('office:markup-rail', () => {
  it('toggles and reports the editor markup rail state', async () => {
    startEditor();
    let active = false;
    const setEnabled = vi.fn((next: boolean) => {
      active = next;
      return active;
    });
    (
      frame as unknown as { __lsdMarkupRail?: { isEnabled: () => boolean; setEnabled: (v: boolean) => boolean } }
    ).__lsdMarkupRail = {
      isEnabled: () => active,
      setEnabled,
    };
    const post = vi.fn();
    setOfficePoster(post);

    await handleOfficeMessage('office:markup-rail', { enabled: true }, 'rail-1');
    expect(setEnabled).toHaveBeenCalledWith(true);
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, enabled: true }, 'rail-1');

    await handleOfficeMessage('office:markup-rail', {}, 'rail-2');
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, enabled: true }, 'rail-2');
  });
});
