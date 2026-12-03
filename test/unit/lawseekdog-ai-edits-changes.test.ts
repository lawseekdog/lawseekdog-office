import { beforeEach, describe, expect, it, vi } from 'vitest';

/** An assistant edit lists what each of its open revisions changed, in document order, against a fake logic document. */

interface FakeChange {
  user: string;
  time: number;
  type: number;
  value: unknown;
  path: number[];
  start: number;
}

const state = vi.hoisted(() => ({ changes: [] as FakeChange[] }));
const TYPES = { TextAdd: 1, TextRem: 2, ParaAdd: 3, ParaRem: 4, TextPr: 5 };

vi.mock('../../lib/agent-plugin/editor-bridge', () => {
  const wrap = (c: FakeChange) => ({
    IsValid: () => true,
    GetType: () => c.type,
    GetDateTime: () => c.time,
    GetValue: () => c.value,
    GetUserId: () => c.user,
    GetElement: () => ({ GetDocumentPositionFromObject: () => c.path.map((Position) => ({ Position })) }),
    get_StartPos: () => ({ Compare: (o: { n: number }) => c.start - o.n, n: c.start }),
  });
  const doc = { TrackRevisionsManager: { Get_AllChanges: () => ({ p: state.changes.map(wrap) }) } };
  const api = {
    WordControl: { m_oLogicDocument: doc },
    DocInfo: { UserInfo: { get_Id: () => 'me', get_FullName: () => 'Me', put_Id() {}, put_FullName() {} } },
  };
  return {
    requireEditorContext: () => ({
      api,
      Asc: { c_oAscRevisionsChangeType: TYPES },
      AscCommon: { History: { Index: 0 } },
    }),
  };
});

import { asAssistant, listAiEdits, resetAiEdits } from '../../lib/lawseekdog/ai-edits';

beforeEach(() => {
  state.changes = [];
  resetAiEdits();
});

describe('an assistant edit read back', () => {
  it('lists each open revision with its kind and text, in document order', async () => {
    await asAssistant('doc', 'doc_replace_text', 's', { id: 'ai', name: 'AI' }, true, async () => {
      state.changes.push({ user: 'ai', time: 2, type: TYPES.TextAdd, value: ['二十四个'], path: [5], start: 9 });
      state.changes.push({ user: 'ai', time: 1, type: TYPES.TextRem, value: ['十二', 4, '个'], path: [5], start: 4 });
    });
    const [edit] = listAiEdits();
    expect(edit).toMatchObject({ status: 'pending', revisions: 2 });
    expect(edit.diff).toEqual([
      { kind: 'deleted', text: '十二个' },
      { kind: 'inserted', text: '二十四个' },
    ]);
  });

  it('names paragraph and formatting revisions, and bounds a long text', async () => {
    await asAssistant('doc', 'doc_insert_paragraphs', 's', { id: 'ai', name: 'AI' }, true, async () => {
      state.changes.push({ user: 'ai', time: 1, type: TYPES.ParaAdd, value: '', path: [7], start: 0 });
      state.changes.push({ user: 'ai', time: 2, type: TYPES.TextPr, value: '', path: [8], start: 0 });
      state.changes.push({ user: 'ai', time: 3, type: TYPES.TextAdd, value: '条'.repeat(500), path: [9], start: 0 });
    });
    const [edit] = listAiEdits();
    expect(edit.diff?.map((c) => c.kind)).toEqual(['paragraph_inserted', 'formatting', 'inserted']);
    expect(edit.diff?.[2]?.text.length).toBe(400);
  });
});
