import { beforeEach, describe, expect, it, vi } from 'vitest';

/**
 * office:ai-edits-show: the editor's own "go to change" for an assistant edit, against a fake logic document.
 */

interface FakeChange {
  user: string;
  time: number;
  /** Path from the document root (what GetDocumentPositionFromObject returns) and the start inside the paragraph. */
  path: number[];
  start: number;
  valid: boolean;
}

const state = vi.hoisted(() => ({ changes: [] as FakeChange[], calls: [] as string[], current: null as unknown }));

function wrap(c: FakeChange) {
  return {
    IsValid: () => c.valid,
    GetType: () => 1,
    GetDateTime: () => c.time,
    GetValue: () => `v${c.time}`,
    GetUserId: () => c.user,
    GetElement: () => ({ GetDocumentPositionFromObject: () => c.path.map((Position) => ({ Position })) }),
    get_StartPos: () => ({ Compare: (o: { n: number }) => c.start - o.n, n: c.start }),
    raw: c,
  };
}

vi.mock('../../lib/agent-plugin/editor-bridge', () => {
  const doc = {
    TrackRevisionsManager: {
      // Not in document order on purpose.
      Get_AllChanges: () => ({ p: state.changes.map(wrap) }),
      SetCurrentChange: (c: unknown) => {
        state.current = c;
        state.calls.push('SetCurrentChange');
      },
    },
    ContinueTrackRevisions: () => state.calls.push('ContinueTrackRevisions'),
    RemoveSelection: () => state.calls.push('RemoveSelection'),
    private_SelectRevisionChange: (c: { raw: FakeChange }) => state.calls.push(`select:${c.raw.time}`),
    UpdateSelection: (scroll: boolean) => state.calls.push(`UpdateSelection:${scroll}`),
    UpdateInterface: (force: boolean) => state.calls.push(`UpdateInterface:${force}`),
    HideCurrentComment: () => state.calls.push('HideCurrentComment'),
  };
  const api = {
    WordControl: { m_oLogicDocument: doc },
    DocInfo: { UserInfo: { get_Id: () => 'me', get_FullName: () => 'Me', put_Id() {}, put_FullName() {} } },
  };
  return {
    requireEditorContext: () => ({
      api,
      Asc: { c_oAscRevisionsChangeType: { TextAdd: 1, TextRem: 2, ParaAdd: 3, ParaRem: 4 } },
      AscCommon: { History: { Index: 0 } },
    }),
  };
});

import { asAssistant, resetAiEdits, showAiEdit } from '../../lib/lawseekdog/ai-edits';
import { handleOfficeMessage, setOfficePoster } from '../../lib/lawseekdog/host';

const assistant = { id: 'ai', name: 'AI' };
const add = (c: Partial<FakeChange>) =>
  state.changes.push({ user: 'ai', time: 0, path: [0], start: 0, valid: true, ...c });

/** An assistant write that creates the given changes. */
async function write(category: 'doc' | 'sheet', created: Partial<FakeChange>[]) {
  const { edit } = await asAssistant(category, 'doc_replace_text', 's', assistant, true, async () => {
    for (const c of created) add({ user: 'ai', ...c });
  });
  return edit.id;
}

beforeEach(() => {
  state.changes = [];
  state.calls = [];
  state.current = null;
  resetAiEdits();
});

describe('showAiEdit', () => {
  it('goes to the first change of the edit in document order, the way the editor goes to the next change', async () => {
    add({ user: 'lawyer', time: 1, path: [0] });
    const id = await write('doc', [
      { time: 20, path: [5, 2], start: 3 },
      { time: 21, path: [5, 2], start: 1 },
      { time: 22, path: [4], start: 9 },
    ]);
    expect(showAiEdit(id)).toEqual({ edit: id });
    expect(state.calls).toEqual([
      'ContinueTrackRevisions',
      'SetCurrentChange',
      'RemoveSelection',
      'select:22',
      'UpdateSelection:false',
      'UpdateInterface:true',
      'HideCurrentComment',
    ]);
  });

  it('orders changes inside one paragraph by their start', async () => {
    const id = await write('doc', [
      { time: 30, path: [2], start: 8 },
      { time: 31, path: [2], start: 2 },
    ]);
    showAiEdit(id);
    expect(state.calls).toContain('select:31');
  });

  it('without an id picks the newest edit that still has open revisions', async () => {
    const first = await write('doc', [{ time: 40, path: [1] }]);
    const second = await write('doc', [{ time: 41, path: [2] }]);
    expect(showAiEdit()).toEqual({ edit: second });
    state.changes.find((c) => c.time === 41)!.valid = false;
    state.calls = [];
    expect(showAiEdit()).toEqual({ edit: first });
    expect(state.calls).toContain('select:40');
  });

  it('refuses unknown edits, spreadsheet edits and edits without open revisions', async () => {
    const sheet = await write('sheet', []);
    const closed = await write('doc', [{ time: 50 }]);
    state.changes.find((c) => c.time === 50)!.valid = false;
    expect(() => showAiEdit('e99')).toThrow(expect.objectContaining({ code: 'NO_SUCH_EDIT' }));
    expect(() => showAiEdit(sheet)).toThrow(expect.objectContaining({ code: 'NOT_TRACKED' }));
    expect(() => showAiEdit(closed)).toThrow(expect.objectContaining({ code: 'NOT_TRACKED' }));
    expect(() => showAiEdit()).toThrow(expect.objectContaining({ code: 'NOT_TRACKED' }));
    expect(state.calls).toEqual([]);
  });
});

describe('office:ai-edits-show', () => {
  it('answers shown for the edit and a code when there is nothing to show', async () => {
    const post = vi.fn();
    setOfficePoster(post);
    const id = await write('doc', [{ time: 60 }]);
    await handleOfficeMessage('office:ai-edits-show', { edit: id }, 'a');
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, edit: id, shown: true }, 'a');
    await handleOfficeMessage('office:ai-edits-show', { edit: 'e99' }, 'b');
    expect(post).toHaveBeenCalledWith(
      'office:result',
      expect.objectContaining({ ok: false, code: 'NO_SUCH_EDIT' }),
      'b',
    );
    resetAiEdits();
    await handleOfficeMessage('office:ai-edits-show', {}, 'c');
    expect(post).toHaveBeenCalledWith(
      'office:result',
      expect.objectContaining({ ok: false, code: 'NOT_TRACKED' }),
      'c',
    );
  });
});
