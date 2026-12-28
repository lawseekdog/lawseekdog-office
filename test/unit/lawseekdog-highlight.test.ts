import { afterEach, describe, expect, it, vi } from 'vitest';
import { highlightText, searchable } from '../../lib/lawseekdog/highlight';

const frames = window.frames;
afterEach(() => {
  Object.defineProperty(window, 'frames', { value: frames, configurable: true });
});

/** An editor frame whose search finds `matches` places and, as the real one does, selects the first. */
function openEditor(matches: number) {
  const state = { selection: 'the caret of the lawyer', searched: '' };
  const logic = {
    GetSelectionState: () => state.selection,
    SetSelectionState: vi.fn((before: unknown) => {
      state.selection = before as string;
    }),
    UpdateSelection: vi.fn(),
    UpdateInterface: vi.fn(),
  };
  const editor = {
    asc_findText: (settings: { text: string }) => {
      state.searched = settings.text;
      if (matches > 0) state.selection = 'the match';
      return matches;
    },
    asc_selectSearchingResults: vi.fn(),
    asc_endFindText: vi.fn(),
    WordControl: { m_oLogicDocument: logic },
  };
  class CSearchSettings {
    text = '';
    put_Text(text: string) {
      this.text = text;
    }
    put_MatchCase() {}
  }
  Object.defineProperty(window, 'frames', {
    value: [{ Asc: { editor }, AscCommon: { CSearchSettings } }],
    configurable: true,
  });
  return { state, logic, editor };
}

describe('marking a passage', () => {
  it('leaves the search highlight as the only mark: the caret or selection is back where it was', () => {
    const { state, logic, editor } = openEditor(1);
    expect(highlightText('乙方应当交还场地。')).toBe(1);
    expect(state.selection).toBe('the caret of the lawyer');
    expect(logic.UpdateInterface).toHaveBeenCalled();
    expect(editor.asc_selectSearchingResults).toHaveBeenLastCalledWith(true);
  });

  it('shows nothing when the passage is not in the document', () => {
    const { state, editor } = openEditor(0);
    expect(highlightText('没有这句话。')).toBe(0);
    expect(state.selection).toBe('the caret of the lawyer');
    expect(editor.asc_selectSearchingResults).toHaveBeenLastCalledWith(false);
  });

  it('asks for the text as the editor reads it: every space is a plain one, a caret is no search code', () => {
    const { state } = openEditor(1);
    highlightText(' 第十一条\u3000未尽事宜 ');
    expect(state.searched).toBe('第十一条 未尽事宜');
    expect(searchable('A^2\u2003B')).toBe('A^^2 B');
  });
});
