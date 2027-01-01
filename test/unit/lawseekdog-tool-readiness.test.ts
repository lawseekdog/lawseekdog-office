import { setDocmentObj } from '@ranuts/shared/store';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { markDocumentContentReady, markDocumentOpenFailed, resetOpenState } from '../../lib/onlyoffice/open-state';
import { callTool } from '../../lib/lawseekdog/tools/index';

const editor = vi.hoisted(() => ({
  api: { isDocumentLoadComplete: true, isLoadFullApi: true },
  evaluate: vi.fn(() => JSON.stringify({ ok: true, value: 'done' })),
}));
vi.mock('../../lib/agent-plugin/editor-bridge', () => ({
  getEditorContext: () => ({ api: editor.api }),
  requireEditorContext: () => ({ api: editor.api, AscCommon: { safePluginEval: editor.evaluate } }),
}));

const options = { assistant: { id: 'test', name: 'Assistant' }, review: true };
const write = () => callTool('doc_replace_text', { find: 'North', replace: 'South' }, options);

beforeEach(() => {
  vi.useFakeTimers();
  resetOpenState();
  setDocmentObj({ fileName: 'test.docx' });
  editor.api.isLoadFullApi = true;
  editor.evaluate.mockClear();
});

afterEach(() => {
  resetOpenState();
  vi.useRealTimers();
});

describe('tool calls during document open', () => {
  it.each([
    ['test.docx', 'doc_read'],
    ['test.xlsx', 'sheet_get_info'],
    ['test.pptx', 'slide_get_info'],
  ])('waits for %s content before the first read, then runs once', async (fileName, name) => {
    setDocmentObj({ fileName });
    const read = callTool(name, {}, options);
    expect(editor.evaluate).not.toHaveBeenCalled();
    markDocumentContentReady();
    await expect(read).resolves.toEqual({ result: 'done' });
    expect(editor.evaluate).toHaveBeenCalledTimes(1);
    expect(vi.getTimerCount()).toBe(0);
  });

  it('allows the full API to arrive after onDocumentReady', async () => {
    editor.api.isLoadFullApi = false;
    markDocumentContentReady();
    const read = callTool('doc_read', {}, options);
    await vi.advanceTimersByTimeAsync(500);
    expect(editor.evaluate).not.toHaveBeenCalled();
    editor.api.isLoadFullApi = true;
    await vi.advanceTimersByTimeAsync(500);
    await expect(read).resolves.toEqual({ result: 'done' });
    expect(editor.evaluate).toHaveBeenCalledTimes(1);
  });

  it('checks invalid input immediately, before readiness', async () => {
    await expect(callTool('doc_find', {}, options)).rejects.toMatchObject({ code: 'BAD_ARGUMENT' });
    expect(vi.getTimerCount()).toBe(0);
  });

  it('never sends a queued write to a replacement of the same kind', async () => {
    const pending = write();
    resetOpenState();
    markDocumentContentReady();
    await expect(pending).rejects.toMatchObject({ code: 'CHANGED_SINCE' });
    expect(editor.evaluate).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('preserves a conversion failure and refuses later calls immediately', async () => {
    const pending = write();
    markDocumentOpenFailed('conversion failed');
    const failure = { code: 'DOCUMENT_OPEN_FAILED', message: 'conversion failed' };
    await expect(pending).rejects.toMatchObject(failure);
    await expect(write()).rejects.toMatchObject(failure);
    expect(editor.evaluate).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('expires the pending call without replaying a write on late readiness', async () => {
    const timeout = expect(write()).rejects.toMatchObject({ code: 'ENGINE_NOT_READY' });
    await vi.advanceTimersByTimeAsync(15000);
    await timeout;
    markDocumentContentReady();
    expect(editor.evaluate).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
  });
});
