import { afterEach, describe, expect, it, vi } from 'vitest';
import { handleOfficeMessage, setOfficePoster } from '../../lib/lawseekdog/host';
import { embedUser, resetHostEmbedUserForTests } from '../../lib/onlyoffice-editor';

afterEach(() => {
  resetHostEmbedUserForTests();
  window.history.replaceState(null, '', '/');
});

describe('office:user', () => {
  it('sets the embedded author via postMessage without reading it from the URL', async () => {
    const post = vi.fn();
    setOfficePoster(post);
    window.history.replaceState(null, '', '/editor?embed=1');
    expect(embedUser()).toEqual({ id: 'local-user', name: 'Guest' });

    await handleOfficeMessage('office:user', { name: '  验收律师  ' }, 'u1');
    expect(post).toHaveBeenCalledWith('office:result', { ok: true, user: { id: 'lawyer', name: '验收律师' } }, 'u1');
    expect(embedUser()).toEqual({ id: 'lawyer', name: '验收律师' });
  });

  it('overrides a legacy ?userName= query param and clears back to Guest when given null or empty', async () => {
    const post = vi.fn();
    setOfficePoster(post);
    window.history.replaceState(null, '', '/editor?embed=1&userName=%E6%97%A7%E5%BE%8B%E5%B8%88');
    expect(embedUser()).toEqual({ id: 'lawyer', name: '旧律师' });

    await handleOfficeMessage('office:user', { name: '新律师' }, 'u2');
    expect(embedUser()).toEqual({ id: 'lawyer', name: '新律师' });

    await handleOfficeMessage('office:user', { name: null }, 'u3');
    expect(post).toHaveBeenLastCalledWith(
      'office:result',
      { ok: true, user: { id: 'local-user', name: 'Guest' } },
      'u3',
    );
    expect(embedUser()).toEqual({ id: 'local-user', name: 'Guest' });
  });

  it('truncates long names to 64 chars and rejects non-string arguments', async () => {
    const post = vi.fn();
    setOfficePoster(post);
    window.history.replaceState(null, '', '/editor?embed=1');

    const longName = '律'.repeat(80);
    await handleOfficeMessage('office:user', { name: longName }, 'u4');
    expect(embedUser()).toEqual({ id: 'lawyer', name: '律'.repeat(64) });

    await handleOfficeMessage('office:user', { name: 123 }, 'u5');
    expect(post).toHaveBeenLastCalledWith(
      'office:result',
      expect.objectContaining({ ok: false, code: 'BAD_ARGUMENT' }),
      'u5',
    );
  });
});
