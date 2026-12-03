import { afterEach, describe, expect, it, vi } from 'vitest';

// The editor realm is the engine's: here a context hands runBuilder an evaluator and a document whose recalculation is counted.
const editor = vi.hoisted(() => ({ recalculations: 0, commands: [] as string[] }));
vi.mock('../../lib/agent-plugin/editor-bridge', () => ({
  requireEditorContext: () => ({
    api: {
      _beforeEvalCommand: () => {
        editor.commands.push('before');
      },
      _afterEvalCommand: (done: () => void) => {
        editor.commands.push('after');
        done();
      },
      WordControl: {
        m_oLogicDocument: {
          Recalculate: () => {
            editor.recalculations += 1;
            editor.commands.push('recalculate');
          },
        },
      },
    },
    AscCommon: { safePluginEval: () => JSON.stringify({ ok: true, value: { replaced: 1 } }) },
  }),
}));

const { runBuilder } = await import('../../lib/lawseekdog/builder');

afterEach(() => {
  editor.recalculations = 0;
  editor.commands = [];
});

describe('an assistant write in a Word document', () => {
  it('is laid out again after its history point closes, so the tracked change is on screen when the call answers', async () => {
    expect(await runBuilder(() => ({ replaced: 1 }), {}, true)).toEqual({ replaced: 1 });
    expect(editor.commands).toEqual(['before', 'after', 'recalculate']);
  });

  it('leaves a read alone: no history point and no layout', async () => {
    await runBuilder(() => ({ replaced: 1 }), {}, false);
    expect(editor.recalculations).toBe(0);
    expect(editor.commands).toEqual([]);
  });
});
